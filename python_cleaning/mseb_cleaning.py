"""
MSEB / MSEDCL division data: cleaning and KPI rebuild in Pandas.

This script replaces the manual Excel cleaning behind the MSEB dashboard.
It reads the raw "Data" sheet straight out of the workbook in this repo,
cleans it, checks every derived % column against its formula, reconciles
the divisions against the MSEDCL total row, and writes tidy CSVs that the
dashboard (Excel, Power BI or Tableau) can read.

Run from the repo root or from this folder:
    pip install -r requirements.txt
    python mseb_cleaning.py
"""
from __future__ import annotations

import re
import zipfile
from pathlib import Path

import numpy as np
import pandas as pd

HERE = Path(__file__).resolve().parent
ZIP_PATH = HERE.parent / "Mseb excel dashboard.zip"
SHEET = "Data"
OUT = HERE / "outputs"

TEXT_COLS = ["Maharashtra_Region", "District", "Region", "Zone", "Circle", "Division"]
ID_COLS = ["Sr_No", "Division_Code"]

issues: list[dict] = []


def log(step: str, detail: str, rows: int) -> None:
    issues.append({"step": step, "detail": detail, "rows_affected": int(rows)})


# --------------------------------------------------------------------------
# 1. Load
# --------------------------------------------------------------------------
def load_raw() -> pd.DataFrame:
    with zipfile.ZipFile(ZIP_PATH) as zf:
        xlsx = next(n for n in zf.namelist() if n.lower().endswith(".xlsx"))
        with zf.open(xlsx) as fh:
            raw = pd.read_excel(fh, sheet_name=SHEET)
    log("load", f"read sheet '{SHEET}' from {ZIP_PATH.name}", len(raw))
    return raw


# --------------------------------------------------------------------------
# 2. Clean
# --------------------------------------------------------------------------
def clean_text(s: pd.Series) -> pd.Series:
    """Trim, collapse repeated spaces, and fix '(R )' style typos."""
    s = s.astype("string").str.strip().str.replace(r"\s+", " ", regex=True)
    s = s.str.replace(r"\(\s*", "(", regex=True).str.replace(r"\s*\)", ")", regex=True)
    s = s.str.replace(r"\s*-\s*", "-", regex=True)  # 'Jalana - II' -> 'Jalana-II'
    return s


def split_rows(raw: pd.DataFrame) -> tuple[pd.DataFrame, pd.Series]:
    df = raw.copy()

    # Blank rows and stray notes ('OLD', 'FY 19-20 (Q1)') under the table
    numeric_part = df.drop(columns=TEXT_COLS + ID_COLS)
    numeric_ok = numeric_part.apply(pd.to_numeric, errors="coerce").notna().any(axis=1)
    junk = df["Division"].isna() & ~numeric_ok
    log("drop_junk_rows", "blank rows and stray text notes below the table", junk.sum())
    df = df[~junk]

    # The MSEDCL state total row sits inside the data. Keep it aside for
    # reconciliation; leaving it in doubles every SUM and skews every AVERAGE.
    is_total = df["Division"].astype("string").str.strip().str.upper().eq("MSEDCL")
    log("split_total_row", "MSEDCL state total row moved out of the division table", is_total.sum())
    total = df[is_total].iloc[0]
    df = df[~is_total]
    return df, total


def clean(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()

    # Text: trim and normalise
    for c in TEXT_COLS:
        before = df[c].astype("string")
        df[c] = clean_text(df[c])
        changed = (before != df[c]).fillna(False).sum()
        log("clean_text", f"{c}: trimmed spaces / fixed bracket and dash spacing", changed)

    # Numbers: anything that is not a number becomes NaN (and is logged)
    num_cols = [c for c in df.columns if c not in TEXT_COLS]
    for c in num_cols:
        coerced = pd.to_numeric(df[c], errors="coerce")
        bad = coerced.isna() & df[c].notna()
        if bad.any():
            log("to_numeric", f"{c}: non-numeric values set to NaN", bad.sum())
        df[c] = coerced
    df["Sr_No"] = df["Sr_No"].astype("Int64")
    df["Division_Code"] = df["Division_Code"].astype("Int64")

    # Duplicate IDs: flag, don't delete (the divisions themselves are distinct)
    dup_sr = df["Sr_No"].duplicated(keep=False)
    log("flag_duplicates", "Sr_No repeated (12 used twice); re-numbered as row_id", dup_sr.sum())
    dup_code = df["Division_Code"].duplicated(keep=False)
    log("flag_duplicates", "Division_Code shared by several divisions (673 x3)", dup_code.sum())
    df["dup_division_code"] = dup_code
    df.insert(0, "row_id", range(1, len(df) + 1))

    dup_div = df["Division"].duplicated(keep=False)
    log("check_duplicates", "duplicate division names after cleaning", dup_div.sum())

    # Divisions with zero input energy have no loss/efficiency figures
    inactive = df["Input_MUs"].fillna(0).eq(0)
    df["is_active"] = ~inactive
    log("flag_inactive", "divisions with 0 input MUs (no loss metrics)", inactive.sum())

    # One row is a whole circle (Bhiwandi-I + II, franchisee area), not a division
    df["is_circle_aggregate"] = df["Division"].str.contains("Circle", case=False, na=False)
    log("flag_aggregate", "row that aggregates a whole circle (Bhiwandi)", df["is_circle_aggregate"].sum())
    return df


# --------------------------------------------------------------------------
# 3. Validate the % columns against their formulas
# --------------------------------------------------------------------------
def recompute(df: pd.DataFrame) -> pd.DataFrame:
    out = pd.DataFrame(index=df.index)
    out["pct_Collection_Efficiency"] = df["Collection_Rs_Crores"] / df["Demand_Rs_Crores"] * 100
    out["pct_Billing_Efficiency"] = df["Total_sale_Mus"] / df["Input_MUs"] * 100
    out["pct_Dist_Loss"] = 100 - out["pct_Billing_Efficiency"]
    out["pct_LT_Loss"] = (1 - (df["LT_Non_AG_Sale_MUs"] + df["Total_Ag_sale_MUs"]) / df["LT_Input"]) * 100
    # AT&C uses collection efficiency capped at 100% (arrears collected
    # above current demand do not reduce the loss)
    ce_capped = out["pct_Collection_Efficiency"].clip(upper=100)
    out["pct_AT_C_Loss"] = (1 - out["pct_Billing_Efficiency"] / 100 * ce_capped / 100) * 100
    return out.replace([np.inf, -np.inf], np.nan)


def validate(df: pd.DataFrame) -> pd.DataFrame:
    calc = recompute(df)
    rows = []
    for c in calc.columns:
        diff = (calc[c] - df[c]).abs()
        rows.append({
            "metric": c,
            "rows_checked": int(diff.notna().sum()),
            "max_abs_diff": float(diff.max()),
            "rows_off_by_0.01pp": int((diff > 0.01).sum()),
        })
    checks = pd.DataFrame(rows)
    agri = (df["Metered_AG_Sale_MUs"] + df["Unmetered_AG_Sale_MUs"] - df["Total_Ag_sale_MUs"]).abs()
    checks.loc[len(checks)] = ["Total_Ag_sale = Metered + Unmetered", int(agri.notna().sum()),
                               float(agri.max()), int((agri > 0.01).sum())]
    return checks


def reconcile(df: pd.DataFrame, total: pd.Series) -> pd.DataFrame:
    cols = ["Input_MUs", "HT_Sale_MUs", "EHV_Input", "LT_Input", "Total_sale_Mus",
            "Demand_Rs_Crores", "Collection_Rs_Crores"]
    rec = pd.DataFrame({
        "metric": cols,
        "sum_of_divisions": [df[c].sum() for c in cols],
        "msedcl_total_row": [pd.to_numeric(total[c]) for c in cols],
    })
    rec["difference"] = rec["sum_of_divisions"] - rec["msedcl_total_row"]
    rec["pct_difference"] = rec["difference"] / rec["msedcl_total_row"] * 100
    return rec


# --------------------------------------------------------------------------
# 4. KPIs and roll-ups (ratios rebuilt from sums, not averaged %)
# --------------------------------------------------------------------------
def ratios(g: pd.DataFrame) -> pd.Series:
    inp, sale = g["Input_MUs"].sum(), g["Total_sale_Mus"].sum()
    dem, col = g["Demand_Rs_Crores"].sum(), g["Collection_Rs_Crores"].sum()
    lt_in = g["LT_Input"].sum()
    lt_sale = g["LT_Non_AG_Sale_MUs"].sum() + g["Total_Ag_sale_MUs"].sum()
    be = sale / inp * 100 if inp else np.nan
    ce = col / dem * 100 if dem else np.nan
    return pd.Series({
        "divisions": int(g["is_active"].sum()),
        "Input_MUs": inp,
        "Total_sale_Mus": sale,
        "Demand_Rs_Crores": dem,
        "Collection_Rs_Crores": col,
        "pct_Billing_Efficiency": be,
        "pct_Collection_Efficiency": ce,
        "pct_Dist_Loss": 100 - be,
        "pct_LT_Loss": (1 - lt_sale / lt_in) * 100 if lt_in else np.nan,
        "pct_AT_C_Loss": (1 - be / 100 * min(ce, 100) / 100) * 100,
    })


def rollup(df: pd.DataFrame, by: list[str]) -> pd.DataFrame:
    return (df.groupby(by, observed=True)[df.columns.tolist()]
              .apply(ratios).reset_index()
              .sort_values("pct_AT_C_Loss", ascending=False))


def excel_comparison(df: pd.DataFrame, raw_data_rows: pd.DataFrame, total: pd.Series) -> pd.DataFrame:
    """What the Excel KPI cards showed vs. what the cleaned data gives."""
    act = df[df["is_active"]]
    state = ratios(df)
    return pd.DataFrame([
        ["Avg AT&C loss %", raw_data_rows["pct_AT_C_Loss"].mean(), act["pct_AT_C_Loss"].mean(),
         state["pct_AT_C_Loss"], "Excel average included the MSEDCL total row"],
        ["Avg billing efficiency %", raw_data_rows["pct_Billing_Efficiency"].mean(),
         act["pct_Billing_Efficiency"].mean(), state["pct_Billing_Efficiency"], ""],
        ["Avg LT loss %", raw_data_rows["pct_LT_Loss"].mean(), act["pct_LT_Loss"].mean(),
         state["pct_LT_Loss"], ""],
        ["Total collection Rs Cr", raw_data_rows["Collection_Rs_Crores"].sum(), np.nan,
         state["Collection_Rs_Crores"], "Excel SUM counted the total row too (x2)"],
        ["Total input MUs", raw_data_rows["Input_MUs"].sum(), np.nan,
         state["Input_MUs"], "Excel SUM counted the total row too (x2)"],
    ] + [
        [f"{c} circle collection eff %",
         act.loc[act["Circle"] == c, "pct_Collection_Efficiency"].mean(), np.nan,
         ratios(act[act["Circle"] == c])["pct_Collection_Efficiency"],
         "Excel pivot averaged division %; Pandas uses circle collection / demand"]
        for c in ["Ahmednagar", "Akola"]
    ], columns=["kpi", "excel_dashboard", "pandas_simple_avg_of_divisions",
                "pandas_state_level_from_totals", "note"])


def main() -> None:
    OUT.mkdir(exist_ok=True)
    raw = load_raw()
    body, total = split_rows(raw)
    # Rows the Excel KPI cards were built on: divisions + the total row
    excel_rows = raw[raw["Division"].notna()].apply(
        lambda s: pd.to_numeric(s, errors="coerce") if s.name not in TEXT_COLS else s)

    df = clean(body)
    checks = validate(df)
    rec = reconcile(df, total)

    active = df[df["is_active"]]
    circles = rollup(active, ["Region", "Zone", "Circle"])
    regions = rollup(active, ["Region"])
    ms_regions = rollup(active, ["Maharashtra_Region"])
    compare = excel_comparison(df, excel_rows, total)

    # Headline findings used on the resume
    worst = active.loc[active["pct_AT_C_Loss"].idxmax()]
    top10 = active.nlargest(10, "pct_AT_C_Loss")[["Division", "Circle", "Region", "pct_AT_C_Loss"]]
    ce = circles.set_index("Circle")["pct_Collection_Efficiency"]

    df.to_csv(OUT / "mseb_divisions_clean.csv", index=False)
    circles.to_csv(OUT / "circle_summary.csv", index=False)
    regions.to_csv(OUT / "region_summary.csv", index=False)
    ms_regions.to_csv(OUT / "maharashtra_region_summary.csv", index=False)
    top10.to_csv(OUT / "top10_atc_loss_divisions.csv", index=False)
    checks.to_csv(OUT / "formula_checks.csv", index=False)
    rec.to_csv(OUT / "reconciliation_vs_msedcl_total.csv", index=False)
    compare.to_csv(OUT / "excel_vs_pandas_kpis.csv", index=False)
    pd.DataFrame(issues).to_csv(OUT / "cleaning_log.csv", index=False)

    pd.set_option("display.width", 160)
    print(f"\nClean table: {len(df)} division rows ({int(df['is_active'].sum())} active), "
          f"{df['Circle'].nunique()} circles, {df['Zone'].nunique()} zones, {df['Region'].nunique()} regions")
    print("\nFormula checks (max abs difference, percentage points):")
    print(checks.to_string(index=False))
    print("\nReconciliation vs MSEDCL total row:")
    print(rec.round(3).to_string(index=False))
    print("\nExcel KPI cards vs cleaned data:")
    print(compare.round(2).to_string(index=False))
    print(f"\nWorst division: {worst['Division']} ({worst['Circle']}) at {worst['pct_AT_C_Loss']:.1f}% AT&C loss")
    print(f"Collection efficiency: Ahmednagar circle {ce['Ahmednagar']:.1f}% vs Akola circle {ce['Akola']:.1f}% "
          f"(gap {ce['Akola'] - ce['Ahmednagar']:.1f} pts)")
    print(f"\nOutputs written to {OUT}")


if __name__ == "__main__":
    main()
