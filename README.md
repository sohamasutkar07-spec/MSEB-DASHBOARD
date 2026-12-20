# MSEB Excel Dashboard

**Portfolio project | Excel dashboard**

## Overview

This repository contains an MSEB-themed Excel dashboard archive and screenshots of the dashboard. The screenshots provide a visual preview; the workbook archive is included for reviewers who want to inspect the underlying dashboard.

> **Scope note:** The dashboard itself is built in Excel. The data cleaning has also been redone in Python (Pandas) in [`python_cleaning/`](python_cleaning/), so it is repeatable and checked rather than Excel-only.

## Files

- [Excel dashboard archive](Mseb%20excel%20dashboard.zip)
- [Dashboard screenshot 1](Screenshot%202026-06-03%20135605.png)
- [Dashboard screenshot 2](Screenshot%202026-06-03%20135802.png)
- [Pandas cleaning script and outputs](python_cleaning/)
- [Resume bullets with corrected figures](docs/RESUME_BULLETS.md)

## Data cleaning in Python

`python_cleaning/mseb_cleaning.py` reads the raw sheet from the workbook, drops blank and note rows, moves the MSEDCL state total row out of the division table, trims and standardises 112 division and 24 circle names, flags duplicate IDs and inactive divisions, recomputes every loss and efficiency % from the raw figures, and reconciles all divisions to the state total. It writes clean division, circle and region tables to `python_cleaning/outputs/`.

What it caught: the Excel KPI cards counted the state total row along with the divisions, so total collection and input energy showed double, and the circle collection figures averaged division percentages instead of dividing collection by demand. See [python_cleaning/README.md](python_cleaning/README.md) for the before and after.

## Dashboard preview

![MSEB dashboard screenshot 1](Screenshot%202026-06-03%20135605.png)

![MSEB dashboard screenshot 2](Screenshot%202026-06-03%20135802.png)

## How to inspect the project

1. Download the ZIP archive from this repository.
2. Extract the archive and open the workbook in a compatible version of Microsoft Excel.
3. Review the dashboard layout, chart choices, and any filters or interactive elements available in the workbook.
4. If the workbook depends on external data connections, verify the source paths before refreshing it.

## Skills demonstrated

This repository provides evidence of dashboard presentation using Excel. Add specific claims about data cleaning, formulas, Power Query, PivotTables, or business KPIs only if those techniques are present in the workbook and you can explain how you used them.

## Limitations

- The screenshots demonstrate the visible report layout, but do not document the full calculations or source data.
- No source data dictionary or refresh instructions are currently included.
- Confirm workbook behavior and all displayed calculations in Excel before presenting the results as validated.

## Author

Soham Asutkar
