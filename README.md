# Management KPI Dashboard — Retail Profitability (Task 03)

> **All data is synthetic** (fictional practice case supplied with the internship). No real customer, student or confidential data is included.

Interactive KPI dashboard with **Month** and **Region** filters, plus a reconciliation of the filtered KPI totals against an independent baseline.

## Deliverables

| What | File |
|---|---|
| Interactive dashboard (open in any browser, works offline) | `dashboard/dashboard.html` |
| Excel dashboard with dropdown filters, formula-driven KPIs, 3 charts + reconciliation sheet | `dashboard/kpi-dashboard-workbook.xlsx` |
| Validation log (template columns: test_id, test_case, expected, observed, pass_fail, evidence) | `validation/validation-results.csv` |
| Original validation template (`dashboard-validation-template.xlsx`) and completed `dashboard-validation.xlsx` (expected vs actual net sales per filter) | `validation/dashboard-validation.xlsx` |
| Evidence (screenshots, hand-calculated subset, 30-combination sweep, empty-input log) | `validation/evidence/` |

## Repository layout
```
data/raw/         retail-sales-raw.csv (original, untouched), data-dictionary.csv
data/processed/   retail-sales-clean.csv, excluded-rows.csv, cleaning-summary.json
scripts/          clean_data.py, kpi_baseline.py, build_workbook.py, build_dashboard.py, validate.py
dashboard/        dashboard.html, kpi-dashboard-workbook.xlsx
validation/       dashboard-validation-template.xlsx, dashboard-validation.xlsx, validation-results.csv, evidence/
run_all.sh        re-creates everything from the raw file
```

## Original-to-output workflow
`raw CSV` → **clean_data.py** (clean CSV + exclusion log) → **kpi_baseline.py** (independent pandas calculation checked against the completed Task 02 KPI totals) → **build_workbook.py** / **build_dashboard.py** (dashboards) → **validate.py** (dashboard values vs baseline → validation files).

## Tools
Python 3.12 (pandas, openpyxl), vanilla JavaScript + inline SVG for the HTML dashboard (no external libraries or network calls), Playwright/Chromium for automated dashboard testing, LibreOffice to recalculate workbook formulas.

## Data cleaning rules (525 raw rows → 483 analysed rows)
| Rule | Issue found in raw file | Rows | Treatment |
|---|---|---|---|
| R1 | Exact duplicate rows | 25 | Removed (first kept) → 500 |
| R2 | Category casing / trailing spaces (`home `, `electronics `…) | 9 (raw) | Trimmed + Title-cased (kept, not excluded) |
| R3 | `date` = `invalid-date` | 10 | Excluded (cannot be assigned to a month) |
| R4 | Missing `unit_price` | 8 | Excluded (revenue cannot be computed; price not inferred) |

After de-duplication 10 + 8 rule hits cover 17 distinct rows (one row breaks both rules); all 17 are listed in `data/processed/excluded-rows.csv` with the reason. Date range of analysed data: **2026-01-01 to 2026-05-30** (based on the valid dates in the supplied raw dataset).

## KPI definitions
- **Net sales** = Σ quantity × unit_price for orders with `returned = 0`
- **Gross profit** = net sales − Σ quantity × unit_cost (non-returned orders)
- **Margin %** = gross profit ÷ net sales
- **Return rate** = returned orders ÷ all orders (order-count basis)

**Headline (all data):** net sales 699,180.00 source units · gross profit 244,662.88 source units · margin 34.99% · return rate 8.07% (483 accepted orders).

## How to use / reproduce
1. **Dashboard:** open `dashboard/dashboard.html`; choose Month/Region; *Reset filters* restores All. The trend chart follows the Region filter and highlights the selected month.
2. **Excel:** open `dashboard/kpi-dashboard-workbook.xlsx` → *Dashboard* sheet → change the yellow dropdown cells (Region, Month). *Reconciliation* sheet shows 30 filters × 3 KPIs, expected vs actual.
3. **Rebuild everything:** `pip install -r requirements.txt && playwright install chromium && ./run_all.sh`
   (open the generated workbook once in Excel/LibreOffice so formulas calculate before reading values).

## Validation summary (all observed by running the files; see `validation/validation-results.csv`)
| ID | Case | Result |
|---|---|---|
| T01 | Normal input, All/All KPI cards vs baseline | PASS |
| T02 | Empty input (header-only CSV) to cleaning script — clean warning, no crash | PASS |
| T03 | Constraint violation (duplicates, invalid dates, missing prices) excluded and logged; 525−25−17 = 483 | PASS |
| T04 | West + 2026-03 vs hand-calculated subset (18 orders, net sales 33,000) | PASS |
| T05 | No-data state: banner shown, KPIs 0 (no NaN/Infinity) | PASS |
| T06 | Reset filters returns to All totals | PASS |
| T07 | All 30 Month × Region combinations in the dashboard vs baseline | PASS |
| T08 | Excel Reconciliation sheet, 90 comparisons | PASS |

## Assumptions
- **Task 02 reconciliation:** the completed Task 02 results are Net Sales = 699,180.00 source units; Gross Profit = 244,662.88 source units; Gross Margin = 34.99%; Return Rate = 8.07%. The independent pandas calculation in `scripts/kpi_baseline.py` is checked against these known Task 02 totals before the dashboard reconciliation is accepted.
- Returned orders are treated as fully refunded and excluded from net sales and cost (returned goods assumed restocked, no refund costs).
- `unit_price` values are not imputed, although only five price points occur in the data.
- Currency is **not specified** in the source; all monetary amounts are therefore labelled **source units**. No currency symbol is used.

## Limitations
- Excel dropdown cells are used instead of native Excel slicers (slicers cannot be generated programmatically here and need a PivotTable).
- Every real Month × Region combination contains data, so the no-data test (T05) forces an unmatched filter value through the page script rather than a dropdown choice; the banner/zero logic is what is verified.
- Only 5 months (Jan–May 2026) and 483 rows; small subsets (e.g. 15 orders in some region-months) make margin % and return rate volatile.
- 17 excluded rows (~3.4% of de-duplicated orders) understate totals; if the missing prices/dates are recovered, results change.
- Dashboard is a static file (data embedded at build time); re-run `build_dashboard.py` after data changes.

## Checklist mapping
Dashboard ✔ · Reconciliation ✔ · month + region filters ✔ · ≥3 validation cases with expected/observed/evidence ✔ (8) · README with tools, steps, assumptions, limitations ✔ · synthetic data labelled ✔ · no credentials/personal data ✔.
