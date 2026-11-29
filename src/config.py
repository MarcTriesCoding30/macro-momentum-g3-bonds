"""Project-wide settings. All paths are relative to the Project/ folder."""
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
RAW = ROOT / "data" / "raw"
PROCESSED = ROOT / "data" / "processed"
RESULTS = ROOT / "results"
for p in (RAW, PROCESSED, RESULTS):
    p.mkdir(parents=True, exist_ok=True)

COUNTRIES = ["US", "DE", "UK"]

# Sample
START = "1990-01-31"          # first month-end used for signals/returns
VINTAGE_START = "1987-12-31"  # vintages needed 24m before START for YoY-of-YoY changes
END_DATE = "2026-10-31"       # last month-end in the panel; fixed so that a re-run reproduces the reported numbers

# Evaluation splits (see proposal Section 7)
TRAIN_END = "2014-12-31"      # training + walk-forward validation up to here
TEST_START = "2015-01-31"     # untouched test set from here
REGIME_START, REGIME_END = "2021-01-31", "2024-12-31"

# Publication lags (months) used for pseudo-real-time series without vintages
PUB_LAG = {"IP": 2, "CPI": 1, "PAY": 1}

# Trading costs, in return units per unit of turnover (2 bp base case)
COST_BP = 2.0

# US ALFRED vintage series
US_VINTAGE_SERIES = {"IP": "INDPRO", "PAY": "PAYEMS", "CPI": "CPIAUCSL"}

# Funding (3-month) rates from FRED, percent p.a., monthly averages
SHORT_RATE = {"US": "TB3MS", "DE": "IR3TIB01DEM156N", "UK": "IR3TIB01GBM156N"}
