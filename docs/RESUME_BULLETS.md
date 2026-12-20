# Resume Bullets — MSEB Power Loss & Collection Performance Dashboard

## Current resume entry (December 2026)

These figures come from the Pandas rebuild in [`python_cleaning/`](../python_cleaning/README.md). They replace the earlier Excel-only bullets, whose KPI cards counted the MSEDCL total row.

**MSEB Power Loss & Collection Performance Dashboard** | *Advanced Excel, Python (Pandas), GenAI*

- Rebuilt the cleaning of MSEDCL division data in Pandas (149 divisions, 45 circles, 4 regions) and caught that the Excel KPI cards counted the state total row, doubling total collection and input energy.
- Flagged the weakest division, Karjat (R), at 57.6% AT&C loss against a 15.5% state level computed from totals.
- Exposed a 14.6-point gap in collection efficiency: Ahmednagar circle collected 82.1% of demand vs 96.7% in Akola.
- Built an interactive Excel dashboard with PivotTables, slicers and KPI cards comparing billing efficiency (85.3%) and LT loss (21.4%), and recommended targeted collection drives.

## What changed from the earlier bullets

| Claim | Earlier (Excel) | Corrected (Pandas) |
|---|---|---|
| Divisions | 150 | 149 (148 with input energy) |
| State AT&C loss | 21.5% average incl. total row | 15.5% from state totals |
| Ahmednagar vs Akola collection | 77.8% vs 95.4% (17.6 pts) | 82.1% vs 96.7% (14.6 pts) |
| Billing efficiency / LT loss | 84% / 20.1% (averages) | 85.3% / 21.4% (from totals) |
| Total collection / input MUs | counted twice | ₹84,698 Cr / 143,107 MUs |

## Interview talking points

**Why do the numbers differ from the Excel dashboard?**
"The data sheet includes an MSEDCL total row. The Excel cards and pivots included it, which doubled the sums and skewed the averages. In Pandas I flagged it and rebuilt every ratio from summed MUs and ₹ crores instead of averaging division percentages."

**Limitations**
One quarter of data (FY19-20 Q1). Ratios are as reported by MSEDCL and recomputed from its raw columns.
