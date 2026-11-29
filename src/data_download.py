"""Download all raw data from free public sources into data/raw/.

Run:  python -m src.data_download          (from the Project/ folder)

Every file is cached; delete it from data/raw/ to force a fresh download.
Sources
  - FRED / ALFRED (St. Louis Fed): US macro + vintages, OECD MEI series, 3m rates
  - Federal Reserve: Gurkaynak-Sack-Wright (GSW) zero curve (feds200628.csv)
  - Deutsche Bundesbank: Svensson zero-coupon yields, 9y and 10y (BBSIS)
  - Bank of England: nominal government liability curve, month-end
  - Eurostat: German industrial production; Bundesbank: German CPI
  - ONS: UK CPI index (D7BT) and industrial production (K222)
"""
import io
import subprocess
import time

import pandas as pd

from .config import RAW, US_VINTAGE_SERIES, SHORT_RATE, VINTAGE_START, END_DATE



def _get(url, retries=3, timeout=180):
    """Fetch a URL with curl (Python's urllib times out on some of these hosts)."""
    for k in range(retries):
        r = subprocess.run(["curl", "-s", "-L", "--fail", "--max-time", str(timeout), url],
                           capture_output=True)
        if r.returncode == 0 and r.stdout:
            return r.stdout
        if k == retries - 1:
            raise RuntimeError(f"download failed ({r.returncode}): {url}")
        print(f"  retry {k + 1} for {url[:80]}...")
        time.sleep(3 * (k + 1))


def _cached(name, fetch):
    path = RAW / name
    if path.exists():
        return path
    print(f"downloading {name}")
    data = fetch()
    path.write_bytes(data)
    return path


# ---------------------------------------------------------------- FRED
def fred(series):
    return _cached(f"fred_{series}.csv",
                   lambda: _get(f"https://fred.stlouisfed.org/graph/fredgraph.csv?id={series}"))


# ---------------------------------------------------------------- ALFRED vintages
def alfred_vintages(series, start=VINTAGE_START, end=None, batch=12):
    """Real-time vintages as of each month-end. Saves a long table:
    vintage (month-end), date (observation month), value."""
    path = RAW / f"alfred_{series}.csv"
    if path.exists():
        return path
    end = end or pd.Timestamp(END_DATE)
    month_ends = pd.date_range(start, end, freq="ME")
    frames = []
    for i in range(0, len(month_ends), batch):
        chunk = month_ends[i:i + batch]
        ids = ",".join([series] * len(chunk))
        vds = ",".join(d.strftime("%Y-%m-%d") for d in chunk)
        url = f"https://alfred.stlouisfed.org/graph/alfredgraph.csv?id={ids}&vintage_date={vds}"
        df = pd.read_csv(io.BytesIO(_get(url)))
        df = df.rename(columns={df.columns[0]: "date"})
        long = df.melt(id_vars="date", var_name="col", value_name="value").dropna()
        long["vintage"] = pd.to_datetime(long["col"].str.split("_").str[-1], format="%Y%m%d")
        long["value"] = pd.to_numeric(long["value"], errors="coerce")
        frames.append(long[["vintage", "date", "value"]].dropna())
        print(f"  {series}: vintages up to {chunk[-1].date()}")
        time.sleep(0.5)
    out = pd.concat(frames, ignore_index=True)
    out.to_csv(path, index=False)
    return path


# ---------------------------------------------------------------- yield curves
def gsw():
    return _cached("gsw_feds200628.csv",
                   lambda: _get("https://www.federalreserve.gov/data/yield-curve-tables/feds200628.csv"))


def bundesbank_zero(maturity_code):
    """maturity_code like 'R10XX' (10 years) or 'R09XX' (9 years)."""
    key = f"M.I.ZST.ZI.EUR.S1311.B.A604.{maturity_code}.R.A.A._Z._Z.A"
    return _cached(f"bbk_zero_{maturity_code}.csv",
                   lambda: _get(f"https://api.statistiken.bundesbank.de/rest/data/BBSIS/{key}?format=csv"))


def bundesbank_series(key, name):
    return _cached(name, lambda: _get(f"https://api.statistiken.bundesbank.de/rest/data/{key}?format=csv"))


def boe_curves():
    return _cached("boe_glc_nominal_monthend.zip",
                   lambda: _get("https://www.bankofengland.co.uk/-/media/boe/files/statistics/"
                                "yield-curves/glcnominalmonthedata.zip"))


# ---------------------------------------------------------------- DE / UK macro
def eurostat(dataset, key, name):
    url = (f"https://ec.europa.eu/eurostat/api/dissemination/sdmx/2.1/data/{dataset}/{key}"
           "?format=TSV&compressed=false")
    return _cached(name, lambda: _get(url))


def ons(uri, name):
    return _cached(name, lambda: _get(f"https://www.ons.gov.uk/generator?format=csv&uri={uri}"))


def oecd_revisions(countries=("DEU", "GBR"), measures=("PRVM", "CP"), start_year=1999):
    """OECD 'Short-term economic statistics revisions' (successor of the MEI Original Release
    Data and Revisions Database): every monthly edition since Feb 1999, each with the full
    history as published in that month. Saved long: EDITION, REF_AREA, MEASURE, ACTIVITY,
    TIME_PERIOD, OBS_VALUE."""
    path = RAW / "oecd_revisions_DEU_GBR.csv"
    if path.exists():
        return path
    frames = []
    this_year = pd.Timestamp(END_DATE).year
    for y in range(start_year, this_year + 1):
        eds = "+".join(f"{y}{m:02d}" for m in range(1, 13))
        key = f"{'+'.join(countries)}.M.{'+'.join(measures)}...{eds}"
        url = ("https://sdmx.oecd.org/public/rest/data/OECD.SDD.STES,DSD_STES_REVISIONS@DF_STES_REVISIONS,/"
               f"{key}?format=csvfile")
        try:
            raw = _get(url, timeout=600)
        except RuntimeError as e:
            print("  no data for", y, e)
            continue
        df = pd.read_csv(io.BytesIO(raw))
        frames.append(df[["EDITION", "REF_AREA", "MEASURE", "ACTIVITY", "TIME_PERIOD", "OBS_VALUE"]])
        print(f"  OECD revisions {y}: {len(df)} rows")
        time.sleep(2)
    out = pd.concat(frames, ignore_index=True)
    out.to_csv(path, index=False)
    return path


def download_all():
    # US macro: final data + vintages
    for s in list(US_VINTAGE_SERIES.values()) + ["CPILFESL"]:
        fred(s)
    for s in US_VINTAGE_SERIES.values():
        alfred_vintages(s)
    # True real-time German/UK data since 1999 (OECD revisions database editions)
    oecd_revisions()
    # OECD MEI vintages for Germany/UK exist on ALFRED only from ~2013: used to check the
    # pseudo-real-time construction in the overlap (robustness, see extensions.py)
    for s in ["DEUPROINDMISMEI", "GBRPROINDMISMEI", "DEUCPIALLMINMEI", "GBRCPIALLMINMEI"]:
        alfred_vintages(s, start="2012-12-31", end="2025-06-30")
    # OECD MEI (long history for Germany, stops 2024/25 on FRED)
    for s in ["DEUPROINDMISMEI", "DEUCPIALLMINMEI", "GBRPROINDMISMEI", "GBRCPIALLMINMEI"]:
        fred(s)
    # Recent German data from Eurostat
    eurostat("sts_inpr_m", "M.PRD.B-D.SCA.I21.DE", "eurostat_de_ip.tsv")
    # German national CPI (not seasonally adjusted, 2020=100, long history) from the Bundesbank
    bundesbank_series("BBDP1/M.DE.N.VPI.C.A00000.I20.L", "bbk_de_cpi.csv")
    # UK from ONS
    ons("/economy/inflationandpriceindices/timeseries/d7bt/mm23", "ons_uk_cpi_d7bt.csv")
    ons("/economy/economicoutputandproductivity/output/timeseries/k222/diop", "ons_uk_ip_k222.csv")
    # Short rates
    for s in SHORT_RATE.values():
        fred(s)
    # Curves
    gsw()
    for k in range(1, 11):              # 1y..10y zero yields (10y and 9y used for returns)
        bundesbank_zero(f"R{k:02d}XX")
    boe_curves()
    print("all raw data in", RAW)


if __name__ == "__main__":
    download_all()
