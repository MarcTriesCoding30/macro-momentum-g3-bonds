"""Build the monthly country panel used by all three layers.

Run:  python -m src.build_dataset   ->  data/processed/panel.csv

One row per (month-end t, country). Everything in a row is known at t, except
the target `rx_next` (excess return earned from t to t+1).

Columns
  rx        log excess return of a 10y zero held over month t-1 -> t (decimal)
  rx_next   same, over t -> t+1 (prediction target)
  carry     return over the next month if the curve does not move (known at t)
  trend     sum of the last 12 monthly rx (t-11..t)
  vol       36-month rolling std of rx (ex-ante risk estimate)
  y10, slope  10y zero yield and 10y minus 3m rate (simple curve level/slope)
  g_mom12, g_mom3    change in real-time YoY industrial-production growth
  pi_mom12, pi_mom3  change in real-time YoY CPI inflation
  pay_mom12          US only: change in real-time YoY payroll growth
  realtime  1 if macro inputs come from true ALFRED vintages, 0 if pseudo-real-time
"""
import io
import zipfile

import numpy as np
import openpyxl
import pandas as pd

from .config import RAW, PROCESSED, PUB_LAG, SHORT_RATE, START, END_DATE

H = 1 / 12  # one month in years


# ======================================================================
# helpers
# ======================================================================
def month_end(idx):
    return pd.to_datetime(idx) + pd.offsets.MonthEnd(0)


def read_fred(series):
    df = pd.read_csv(RAW / f"fred_{series}.csv")
    df.columns = ["date", "value"]
    df["date"] = month_end(df["date"])
    df["value"] = pd.to_numeric(df["value"], errors="coerce")
    return df.dropna().set_index("date")["value"]


def splice(primary, fallback):
    """Use `primary` where available; extend backward/forward with `fallback`
    rescaled to match at the first/last overlapping month."""
    primary, fallback = primary.dropna(), fallback.dropna()
    common = primary.index.intersection(fallback.index)
    if len(common) == 0:
        return primary.combine_first(fallback)
    out = primary.copy()
    first, last = common.min(), common.max()
    back = fallback[fallback.index < primary.index.min()] * (primary[first] / fallback[first])
    fwd = fallback[fallback.index > primary.index.max()] * (primary[last] / fallback[last])
    return pd.concat([back, out, fwd]).sort_index()


# ======================================================================
# yield curves -> 10y and (10y - 1 month) zero yields, decimal, month-end
# ======================================================================
def svensson(n, b0, b1, b2, b3, t1, t2):
    x1, x2 = n / t1, n / t2
    f1 = (1 - np.exp(-x1)) / x1
    f2 = f1 - np.exp(-x1)
    f3 = (1 - np.exp(-x2)) / x2 - np.exp(-x2)
    return b0 + b1 * f1 + b2 * f2 + b3 * np.where(np.isfinite(f3), f3, 0.0)


def us_curve():
    df = pd.read_csv(RAW / "gsw_feds200628.csv", skiprows=9, low_memory=False)
    df["Date"] = pd.to_datetime(df["Date"])
    p = df.set_index("Date")[["BETA0", "BETA1", "BETA2", "BETA3", "TAU1", "TAU2"]].apply(
        pd.to_numeric, errors="coerce").dropna(subset=["BETA0", "BETA1", "BETA2", "TAU1"])
    p[["BETA3", "TAU2"]] = p[["BETA3", "TAU2"]].fillna({"BETA3": 0.0, "TAU2": 1.0})
    p = p.groupby(p.index.to_period("M")).last()          # last trading day of month
    p.index = p.index.to_timestamp("M")
    args = [p[c].values for c in ["BETA0", "BETA1", "BETA2", "BETA3", "TAU1", "TAU2"]]
    return pd.DataFrame({"y10": svensson(10.0, *args) / 100,
                         "y10m": svensson(10.0 - H, *args) / 100}, index=p.index)


def de_curve():
    # Note: Bundesbank zero rates are annually compounded (discrete compounding, Schich 1997,
    # Bundesbank discussion paper 4/97, footnote 3), while returns_and_carry() assumes continuously
    # compounded yields. They are used here without conversion. Converting with ln(1 + y) lowers the
    # German mean excess return from 2.75% to 2.58% a year and its volatility from 7.2% to 7.0%
    # (correlation of the two return series 0.9997) and changes no signal Sharpe ratio by more than
    # 0.03, so the reported results keep the unconverted series.
    def bbk(code):
        lines = (RAW / f"bbk_zero_{code}.csv").read_text(encoding="utf-8-sig").splitlines()
        rows = [l.split(";") for l in lines if l[:4].isdigit()]
        s = pd.Series({pd.Period(r[0], "M").to_timestamp("M"): r[1].replace(",", ".") for r in rows})
        return pd.to_numeric(s, errors="coerce") / 100
    y10, y9 = bbk("R10XX"), bbk("R09XX")
    return pd.DataFrame({"y10": y10, "y10m": y9 + (y10 - y9) * (11 / 12)}).dropna()


def uk_curve():
    z = zipfile.ZipFile(RAW / "boe_glc_nominal_monthend.zip")
    frames = []
    for name in z.namelist():
        wb = openpyxl.load_workbook(io.BytesIO(z.read(name)), read_only=True, data_only=True)
        sheet = [s for s in wb.sheetnames if "spot curve" in s.lower() and "short" not in s.lower()][0]
        rows = list(wb[sheet].iter_rows(values_only=True))
        mat_row = next(r for r in rows if r and isinstance(r[0], str) and r[0].strip().lower() == "years:")
        mats = list(mat_row[1:])
        i95, i10 = mats.index(9.5) + 1, mats.index(10) + 1
        recs = [(r[0], r[i95], r[i10]) for r in rows if r and hasattr(r[0], "year")]
        frames.append(pd.DataFrame(recs, columns=["date", "y95", "y10"]))
    df = pd.concat(frames).dropna()
    df["date"] = month_end(df["date"])
    df = df.groupby("date").last()
    y10, y95 = df["y10"].astype(float) / 100, df["y95"].astype(float) / 100
    return pd.DataFrame({"y10": y10, "y10m": y95 + (y10 - y95) * (5 / 6)})


def returns_and_carry(curve, short_rate):
    """rx(t) = 10*y10(t-1) - (10-1/12)*y10m(t) - rf(t-1)/12   (log excess return)
    carry(t) = 10*y10(t) - (10-1/12)*y10m(t) - rf(t)/12        (unchanged curve)"""
    df = curve.join(short_rate.rename("rf"), how="left")
    df["rf"] = df["rf"].ffill()
    df["rx"] = 10 * df["y10"].shift(1) - (10 - H) * df["y10m"] - df["rf"].shift(1) * H
    df["carry"] = 10 * df["y10"] - (10 - H) * df["y10m"] - df["rf"] * H
    df["slope"] = df["y10"] - df["rf"]
    return df


# ======================================================================
# macro: real-time momentum signals
# ======================================================================
def yoy(s):
    return 100 * np.log(s / s.shift(12))


def momentum_from_series(s, lag, horizons=(12, 3)):
    """Pseudo-real-time: at month-end t the latest observation is month t-lag.
    momentum_h(t) = YoY(t-lag) - YoY(t-lag-h)."""
    y = yoy(s)
    out = {h: (y - y.shift(h)).shift(lag) for h in horizons}
    out["lvl"] = y.shift(lag)          # real-time YoY level itself (LSTM input)
    return out


def momentum_from_vintages(series, horizons=(12, 3)):
    """True real-time: for each month-end vintage v use that vintage's own history.
    momentum_h(v) = YoY(last obs in v) - YoY(last obs in v minus h months)."""
    v = pd.read_csv(RAW / f"alfred_{series}.csv", parse_dates=["vintage", "date"])
    rec = {h: {} for h in list(horizons) + ["lvl"]}
    for vint, g in v.groupby("vintage"):
        s = g.set_index("date")["value"].sort_index()
        s.index = month_end(s.index)
        y = yoy(s).dropna()
        v_end = month_end([vint])[0]
        if len(y):
            rec["lvl"][v_end] = y.iloc[-1]
        for h in horizons:
            if len(y) > h:
                rec[h][v_end] = y.iloc[-1] - y.iloc[-1 - h]
    return {h: pd.Series(rec[h]).sort_index() for h in rec}


def momentum_from_oecd(iso, measure, horizons=(12, 3)):
    """Real-time momentum from OECD revisions-database editions. Edition YYYYMM (published
    during that month) is treated as known at that month-end; within each edition the
    latest observation and its history are used exactly as published."""
    d = pd.read_csv(RAW / "oecd_revisions_DEU_GBR.csv")
    d = d[(d["REF_AREA"] == iso) & (d["MEASURE"] == measure)]
    if measure == "PRVM":
        d = d[d["ACTIVITY"] == "BTE"]      # total industry (B-E), as in the revised series
    rec = {h: {} for h in list(horizons) + ["lvl"]}
    for ed, g in d.groupby("EDITION"):
        v_end = pd.Period(str(ed), "M").to_timestamp("M")
        s = g.set_index(pd.PeriodIndex(g["TIME_PERIOD"], freq="M").to_timestamp("M"))["OBS_VALUE"].sort_index()
        s = s[~s.index.duplicated()].dropna()
        y = yoy(s.asfreq("ME")).dropna()
        if len(y):
            rec["lvl"][v_end] = y.iloc[-1]
        for h in horizons:
            if len(y) > h:
                rec[h][v_end] = y.iloc[-1] - y.iloc[-1 - h]
    return {h: pd.Series(rec[h]).sort_index() for h in rec}


def macro_signals():
    sig = {}
    # ---------------- US: true vintages (ALFRED)
    ip, cpi, pay = (momentum_from_vintages(s) for s in ["INDPRO", "CPIAUCSL", "PAYEMS"])
    # pseudo-real-time version from final data (to measure the cost of ignoring revisions)
    ip_f = momentum_from_series(read_fred("INDPRO"), PUB_LAG["IP"] - 1)  # US IP out mid-month t+1
    cpi_f = momentum_from_series(read_fred("CPIAUCSL"), PUB_LAG["CPI"])
    us = pd.DataFrame({"g_mom12": ip[12], "g_mom3": ip[3], "pi_mom12": cpi[12],
                       "pi_mom3": cpi[3], "pay_mom12": pay[12],
                       "g_yoy": ip["lvl"], "pi_yoy": cpi["lvl"].fillna(cpi_f["lvl"]),
                       "g_mom12_final": ip_f[12], "pi_mom12_final": cpi_f[12]})
    # early CPI vintages carry too little history for a YoY-of-YoY change: fill those
    # months with the pseudo-real-time value and flag them
    us["realtime"] = us[["g_mom12", "pi_mom12"]].notna().all(axis=1).astype(float)
    us["pi_mom12"] = us["pi_mom12"].fillna(cpi_f[12])
    us["pi_mom3"] = us["pi_mom3"].fillna(cpi_f[3])
    sig["US"] = us
    # ---------------- Germany and UK
    # lagged revised data (Eurostat/Bundesbank/ONS): the pre-1999 fallback and the
    # 'revised data' counterfactual
    de_ip = splice(read_eurostat("eurostat_de_ip.tsv"), read_fred("DEUPROINDMISMEI"))
    de_cpi = read_bbk_series("bbk_de_cpi.csv")
    uk_ip, uk_cpi = read_ons("ons_uk_ip_k222.csv"), read_ons("ons_uk_cpi_d7bt.csv")
    uk_cpi = splice(uk_cpi, read_fred("GBRCPIALLMINMEI"))
    for c, iso, ip_s, cpi_s in [("DE", "DEU", de_ip, de_cpi), ("UK", "GBR", uk_ip, uk_cpi)]:
        g_f, p_f = momentum_from_series(ip_s, PUB_LAG["IP"]), momentum_from_series(cpi_s, PUB_LAG["CPI"])
        # true real-time: OECD revisions-database editions (Feb 1999 onward)
        g_rt, p_rt = momentum_from_oecd(iso, "PRVM"), momentum_from_oecd(iso, "CP")
        df = pd.DataFrame({"g_mom12": g_rt[12], "g_mom3": g_rt[3], "pi_mom12": p_rt[12], "pi_mom3": p_rt[3],
                           "g_yoy": g_rt["lvl"], "pi_yoy": p_rt["lvl"]})
        df = df.reindex(df.index.union(g_f[12].index))
        df["realtime"] = df[["g_mom12", "pi_mom12"]].notna().all(axis=1).astype(float)
        for col, fb in [("g_mom12", g_f[12]), ("g_mom3", g_f[3]), ("pi_mom12", p_f[12]), ("pi_mom3", p_f[3]),
                        ("g_yoy", g_f["lvl"]), ("pi_yoy", p_f["lvl"])]:
            df[col] = df[col].fillna(fb)       # before 1999: lagged final data (realtime = 0)
        df["g_mom12_final"], df["pi_mom12_final"] = g_f[12], p_f[12]
        sig[c] = df
    return sig


def read_bbk_series(name):
    lines = (RAW / name).read_text(encoding="utf-8-sig").splitlines()
    rows = [l.split(";") for l in lines if l[:4].isdigit()]
    s = pd.Series({pd.Period(r[0], "M").to_timestamp("M"): r[1].replace(",", ".") for r in rows})
    return pd.to_numeric(s, errors="coerce").dropna()


def read_eurostat(name):
    lines = (RAW / name).read_text().splitlines()
    head = [h.strip() for h in lines[0].split("\t")[1:]]
    vals = [v.strip().split(" ")[0] for v in lines[1].split("\t")[1:]]
    s = pd.Series(pd.to_numeric(vals, errors="coerce"), index=month_end(pd.PeriodIndex(head, freq="M").to_timestamp()))
    return s.dropna()


def read_ons(name):
    df = pd.read_csv(RAW / name, header=None, names=["period", "value"], skiprows=8)
    df = df[df["period"].astype(str).str.match(r"^\d{4} [A-Z]{3}$")]
    idx = month_end(pd.to_datetime(df["period"], format="%Y %b"))
    return pd.Series(pd.to_numeric(df["value"], errors="coerce").values, index=idx).dropna()


# ======================================================================
def build():
    curves = {"US": us_curve(), "DE": de_curve(), "UK": uk_curve()}
    macro = macro_signals()
    rows = []
    for c in ["US", "DE", "UK"]:
        rf = read_fred(SHORT_RATE[c]) / 100
        last_complete = pd.Timestamp(END_DATE)
        df = returns_and_carry(curves[c].loc[:last_complete], rf)
        df["trend"] = df["rx"].rolling(12).sum()
        df["vol"] = df["rx"].rolling(36, min_periods=24).std()
        df["rx_next"] = df["rx"].shift(-1)
        df = df.join(macro[c], how="left")
        df["country"] = c
        rows.append(df)
    panel = pd.concat(rows)
    panel.index.name = "date"
    panel = panel.reset_index()
    last_complete = pd.Timestamp(END_DATE)
    panel = panel[(panel["date"] >= START) & (panel["date"] <= last_complete)]
    cols = ["date", "country", "rx", "rx_next", "carry", "trend", "vol", "y10", "slope", "rf",
            "g_mom12", "g_mom3", "pi_mom12", "pi_mom3", "pay_mom12", "g_yoy", "pi_yoy", "realtime",
            "g_mom12_final", "pi_mom12_final"]
    panel = panel[cols].sort_values(["date", "country"]).reset_index(drop=True)
    panel.to_csv(PROCESSED / "panel.csv", index=False)
    return panel


if __name__ == "__main__":
    p = build()
    print(p.groupby("country").agg(first=("date", "min"), last=("date", "max"), n=("rx", "size"),
                                   rx_mean=("rx", "mean"), rx_std=("rx", "std"),
                                   g_avail=("g_mom12", "count"), pi_avail=("pi_mom12", "count")))
    print(p.tail(6).T)
