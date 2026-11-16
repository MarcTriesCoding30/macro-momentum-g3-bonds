"""Check the synthetic 10-year zero-coupon returns against independent return series.

Run:  python -m src.futures_check     ->  results/ext_futures_check.csv

Part A (always runs, free data): approximate 10-year par-bond excess returns from
independently published 10-year yields and compare them with our synthetic returns.
  US  : FRED DGS10 (Treasury constant-maturity par yield), daily -> month-end (independent of GSW)
  DE  : FRED IRLTLT01DEM156N, UK: FRED IRLTLT01GBM156N (OECD long-term rates, monthly averages)
  UK  : Bank of England IUDMNPY daily 10y par yield -> month-end (from 1993)
  Return approximation for a 10y par bond (modified duration D, convexity C at yield y):
      r(t) ~ y(t-1)/12 - D * dy + 0.5 * C * dy^2 - rf(t-1)/12

Part B (runs if you provide the file): real bond-futures returns.
  Put a CSV at data/external/futures_monthly.csv with columns
      date, US, DE, UK
  holding month-end prices of ROLL-ADJUSTED continuous front-month contracts:
      US = TY1 Comdty (10y T-note), DE = RX1 Comdty (Euro-Bund), UK = G 1 Comdty (Long Gilt).
  Bloomberg (Excel add-in), ratio-adjusted generic series, monthly:
      =BDH("TY1 Comdty","PX_LAST","1/1/1990","","Per=M","CshAdjNormal=N","Fill=P")
      (set the generic roll to ratio-adjusted in GFUT, or use the "TY1 R:00_0_R Comdty"
       style roll-adjusted ticker); repeat for RX1 Comdty and G 1 Comdty.
  Refinitiv Datastream continuous futures series work as well.
  Futures returns are already excess returns (no funding), so they compare directly with rx.
"""
import numpy as np
import pandas as pd

from .config import RAW, ROOT, RESULTS, PROCESSED, TEST_START
from .data_download import fred
from .build_dataset import read_fred, month_end


def par_bond_return(y, rf, n=10.0):
    """Monthly excess return of a constant-maturity n-year par bond from yields (decimal)."""
    y_prev, dy = y.shift(1), y.diff()
    # modified duration and convexity of a par bond with annual coupons at yield y_prev
    D = (1 - (1 + y_prev) ** (-n)) / y_prev
    C = (2 / y_prev ** 2) * (1 - (1 + y_prev) ** (-n)) - (2 * n / (y_prev * (1 + y_prev) ** (n + 1)))
    return y_prev / 12 - D * dy + 0.5 * C * dy ** 2 - rf.shift(1) / 12


def us_dgs10_monthend():
    fred("DGS10")
    df = pd.read_csv(RAW / "fred_DGS10.csv")
    df.columns = ["date", "value"]
    df["date"] = pd.to_datetime(df["date"])
    df["value"] = pd.to_numeric(df["value"], errors="coerce")
    s = df.dropna().set_index("date")["value"]
    s = s.groupby(s.index.to_period("M")).last()
    s.index = s.index.to_timestamp("M")
    return s / 100


def uk_boe_monthend():
    """Bank of England daily 10-year nominal par yield (IUDMNPY) -> month-end."""
    from .data_download import _cached, _get
    url = ("https://www.bankofengland.co.uk/boeapps/database/_iadb-fromshowcolumns.asp?csv.x=yes"
           "&Datefrom=01/Jan/1990&Dateto=now&SeriesCodes=IUDMNPY&CSVF=TN&UsingCodes=Y&VPD=Y&VFD=N")
    path = _cached("boe_IUDMNPY.csv", lambda: _get(url))
    df = pd.read_csv(path)
    df["DATE"] = pd.to_datetime(df["DATE"], format="%d %b %Y")
    s = pd.to_numeric(df.set_index("DATE")["IUDMNPY"], errors="coerce").dropna()
    s = s.groupby(s.index.to_period("M")).last()
    s.index = s.index.to_timestamp("M")
    return s / 100


def compare(ours, other, label, source):
    d = pd.concat({"ours": ours, "other": other}, axis=1).dropna()
    rows = []
    for per, m in [("full", slice(None)), ("test 2015+", d.index >= TEST_START)]:
        x = d.loc[m]
        beta = np.polyfit(x["other"], x["ours"], 1)[0]
        rows.append({"country": label, "comparison": source, "period": per, "months": len(x),
                     "correlation": x["ours"].corr(x["other"]), "beta_ours_on_other": beta,
                     "ann_mean_ours_%": 1200 * x["ours"].mean(), "ann_mean_other_%": 1200 * x["other"].mean(),
                     "tracking_error_ann_%": 100 * np.sqrt(12) * (x["ours"] - x["other"]).std(),
                     "sign_agreement": (np.sign(x["ours"]) == np.sign(x["other"])).mean()})
    return rows


def main():
    panel = pd.read_csv(PROCESSED / "panel.csv", parse_dates=["date"])
    rows = []
    rates = {"US": read_fred("TB3MS") / 100, "DE": read_fred("IR3TIB01DEM156N") / 100,
             "UK": read_fred("IR3TIB01GBM156N") / 100}
    yields = {"US": (us_dgs10_monthend(), "par-yield return, FRED DGS10 (month-end)")}
    for c, s in [("DE", "IRLTLT01DEM156N"), ("UK", "IRLTLT01GBM156N")]:
        fred(s)
        yields[c] = (read_fred(s) / 100, f"par-yield return, FRED {s} (monthly average)")
    yields["UK (BoE)"] = (uk_boe_monthend(), "par-yield return, BoE IUDMNPY (month-end)")
    for c, (y, src) in yields.items():
        c_key = c.split(" ")[0]
        ours = panel[panel["country"] == c_key].set_index("date")["rx"]
        rf = rates[c_key].reindex(y.index).ffill()
        rows += compare(ours, par_bond_return(y, rf), c_key, src)

    fut_path = ROOT / "data" / "external" / "futures_monthly.csv"
    if fut_path.exists():
        fut = pd.read_csv(fut_path, parse_dates=["date"])
        fut["date"] = month_end(fut["date"])
        fut = fut.set_index("date").sort_index()
        for c in ["US", "DE", "UK"]:
            if c in fut:
                r = np.log(fut[c] / fut[c].shift(1))
                ours = panel[panel["country"] == c].set_index("date")["rx"]
                rows += compare(ours, r, c, "bond futures (roll-adjusted front month)")
    else:
        print(f"no futures file at {fut_path} - Part B skipped (see module docstring)")

    out = pd.DataFrame(rows)
    out.to_csv(RESULTS / "ext_futures_check.csv", index=False)
    pd.set_option("display.width", 200)
    print(out.round(3).to_string(index=False))
    return out


if __name__ == "__main__":
    main()
