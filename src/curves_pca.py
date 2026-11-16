"""Yield-curve PCA factors (Lecture 14), computed without look-ahead.

Run:  python -m src.curves_pca     ->  data/processed/curve_pcs.csv

For PCA, dates index observations and maturities index variables (Lecture 14, p775).
For each country and each month-end t, the PCA is fitted on the zero curves (1-10y) of all
months up to and including t (expanding window), and the scores of month t are stored.
Signs are normalised so that PC1 = level (all loadings positive), PC2 = slope
(long minus short positive) and PC3 = curvature (belly positive).
Yields share one unit, so they are centred but not standardised (scaling choice, p753-755).
"""
import io
import zipfile

import numpy as np
import openpyxl
import pandas as pd

from .config import RAW, PROCESSED, START
from .build_dataset import svensson, month_end

MATS = np.arange(1, 11, dtype=float)


def us_full():
    df = pd.read_csv(RAW / "gsw_feds200628.csv", skiprows=9, low_memory=False)
    df["Date"] = pd.to_datetime(df["Date"])
    p = df.set_index("Date")[["BETA0", "BETA1", "BETA2", "BETA3", "TAU1", "TAU2"]].apply(
        pd.to_numeric, errors="coerce").dropna(subset=["BETA0", "BETA1", "BETA2", "TAU1"])
    p[["BETA3", "TAU2"]] = p[["BETA3", "TAU2"]].fillna({"BETA3": 0.0, "TAU2": 1.0})
    p = p.groupby(p.index.to_period("M")).last()
    p.index = p.index.to_timestamp("M")
    args = [p[c].values for c in ["BETA0", "BETA1", "BETA2", "BETA3", "TAU1", "TAU2"]]
    return pd.DataFrame({m: svensson(m, *args) for m in MATS}, index=p.index)


def de_full():
    cols = {}
    for k in range(1, 11):
        lines = (RAW / f"bbk_zero_R{k:02d}XX.csv").read_text(encoding="utf-8-sig").splitlines()
        rows = [l.split(";") for l in lines if l[:4].isdigit()]
        s = pd.Series({pd.Period(r[0], "M").to_timestamp("M"): r[1].replace(",", ".") for r in rows})
        cols[float(k)] = pd.to_numeric(s, errors="coerce")
    return pd.DataFrame(cols).dropna()


def uk_full():
    z = zipfile.ZipFile(RAW / "boe_glc_nominal_monthend.zip")
    frames = []
    for name in z.namelist():
        wb = openpyxl.load_workbook(io.BytesIO(z.read(name)), read_only=True, data_only=True)
        sheet = [s for s in wb.sheetnames if "spot curve" in s.lower() and "short" not in s.lower()][0]
        rows = list(wb[sheet].iter_rows(values_only=True))
        mat_row = next(r for r in rows if r and isinstance(r[0], str) and r[0].strip().lower() == "years:")
        mats = list(mat_row[1:])
        idx = [mats.index(m) + 1 for m in MATS]
        recs = [[r[0]] + [r[i] for i in idx] for r in rows if r and hasattr(r[0], "year")]
        frames.append(pd.DataFrame(recs, columns=["date"] + list(MATS)))
    df = pd.concat(frames)
    df["date"] = month_end(df["date"])
    return df.groupby("date").last().astype(float).dropna()


def expanding_pca(curve, min_obs=60):
    curve = curve.sort_index()
    out = []
    X_all = curve.values
    for j in range(min_obs, len(curve)):
        X = X_all[:j + 1]
        mu = X.mean(axis=0)
        C = np.cov((X - mu).T)
        w, V = np.linalg.eigh(C)
        order = np.argsort(w)[::-1]
        w, V = w[order], V[:, order]
        # sign normalisation: level, slope, curvature
        if V[:, 0].sum() < 0:
            V[:, 0] *= -1
        if V[-1, 1] - V[0, 1] < 0:
            V[:, 1] *= -1
        if V[4, 2] - (V[0, 2] + V[-1, 2]) / 2 < 0:
            V[:, 2] *= -1
        sc = (X_all[j] - mu) @ V[:, :3]
        out.append({"date": curve.index[j], "pc1": sc[0], "pc2": sc[1], "pc3": sc[2],
                    "pve1": w[0] / w.sum(), "pve2": w[1] / w.sum(), "pve3": w[2] / w.sum()})
    return pd.DataFrame(out)


def build():
    frames = []
    for c, fn in [("US", us_full), ("DE", de_full), ("UK", uk_full)]:
        curve = fn()
        curve = curve[curve.index >= "1980-01-31"]
        pcs = expanding_pca(curve)
        pcs["country"] = c
        frames.append(pcs)
    out = pd.concat(frames)
    out = out[out["date"] >= START]
    out.to_csv(PROCESSED / "curve_pcs.csv", index=False)
    return out


if __name__ == "__main__":
    o = build()
    print(o.groupby("country")[["pve1", "pve2", "pve3"]].last().round(3))
    print(o.groupby("country").size())
