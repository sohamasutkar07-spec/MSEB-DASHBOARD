# MSEB data cleaning in Pandas

The original dashboard was cleaned by hand in Excel. `mseb_cleaning.py` redoes that cleaning in Python so it is repeatable, logged and checked.

## Run it

```bash
cd python_cleaning
pip install -r requirements.txt
python mseb_cleaning.py
```

The script reads the raw `Data` sheet straight from `../Mseb excel dashboard.zip` (MSEDCL division-wise performance, FY 2019-20 Q1) and writes everything to `outputs/`.

## What the script does

| Step | What it fixes | Rows |
|---|---|---|
| Drop junk rows | Blank rows and stray notes ("OLD", "FY 19-20 (Q1)") under the table | 6 |
| Split total row | The MSEDCL state total row sat inside the data; it is moved aside and used only for reconciliation | 1 |
| Clean text | Trailing/double spaces, `(R )` → `(R)`, `Jalana   - II` → `Jalana-II` | 112 divisions, 24 circles |
| Coerce numbers | Every metric column forced to numeric | all |
| Flag IDs | `Sr_No` 12 used twice, `Division_Code` 673 shared by 3 divisions; a clean `row_id` is added | 5 |
| Flag special rows | 1 division with 0 input energy (no loss figures); 1 row that is a whole circle (Bhiwandi franchisee) | 2 |
| Check formulas | Collection, billing, distribution, LT and AT&C loss % recomputed from the raw MUs and ₹ crores | 148 |
| Reconcile | Sum of divisions vs. the MSEDCL total row for input, sales, demand and collection | 7 metrics |
| Roll up | Circle, region and Maharashtra-region summaries, with ratios rebuilt from sums | 45 circles, 4 regions |

Every step is written to `outputs/cleaning_log.csv`.

## Checks

- All 5 derived % columns match their formulas to within 1e-13 for all 148 active divisions. AT&C loss uses collection efficiency capped at 100%, as MSEDCL does.
- The divisions add up exactly to the MSEDCL total row on all 7 volume and money columns.

## What the cleaning changed

| KPI | Excel dashboard | Pandas (cleaned) | Why |
|---|---|---|---|
| Total collection | ₹1,69,396 Cr | ₹84,698 Cr | Excel SUM also counted the MSEDCL total row, so it doubled |
| Total input energy | 2,86,213 MU | 1,43,107 MU | Same double count |
| AT&C loss (state) | 21.5% (average of division %) | 15.5% from totals, 21.6% simple average of divisions | The Excel average included the total row, and an average of % ignores division size |
| Ahmednagar vs Akola collection | 77.8% vs 95.4% (17.6 pts) | 82.1% vs 96.7% (14.6 pts) | Excel averaged division %; Pandas divides circle collection by circle demand |

Unchanged: Karjat (R) is still the weakest division at 57.6% AT&C loss, and the top-10 list matches the Excel `Top10_ATC` sheet.

## Outputs

| File | Contents |
|---|---|
| `mseb_divisions_clean.csv` | 149 cleaned division rows with flags |
| `circle_summary.csv`, `region_summary.csv`, `maharashtra_region_summary.csv` | Roll-ups with ratios from sums |
| `top10_atc_loss_divisions.csv` | Highest AT&C loss divisions |
| `formula_checks.csv` | Recomputed vs. reported % columns |
| `reconciliation_vs_msedcl_total.csv` | Divisions vs. state total |
| `excel_vs_pandas_kpis.csv` | Excel KPI cards vs. cleaned figures |
| `cleaning_log.csv` | Every cleaning step and rows affected |
