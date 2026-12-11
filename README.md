# KaradMMU

MMU reporting for Karad Division. Streamlit web app, four pages:

| Page | Produces |
|---|---|
| Daily Report | `MMU Hub Daily Report dd.mm.yyyy.xlsx` (all sheets, incl. IDC Report, Raw Data, 2 COD sheets) |
| IDC Report | Standalone workbook with only the IDC Report sheet |
| Comparative Report | Two-month comparison workbook (14 sheets, no IDC) |
| IDC Comparative | Postman-wise IDC comparison, two months (one sheet) |

Page 5 (Cumulative Y2D, April onwards) is not built yet.

## Every run
Nothing is stored on the server. Pick the dates and upload every file each time, including the Office Master.
Dates come only from the pickers, never from file names. Missing data is blank in the output, never 0 %.
Output workbooks hold values only (no formulas).

## Checks (shown before you can generate)
- ❌ error: blocks the report (wrong columns / wrong slot, same file twice, single date larger than period, overlapping DTR parts, missing DTR or Master, aggregated DTR export without `receipt_date`)
- ⚠ warning: shown, does not block (offices not in Master are left out and named, missing non-Sunday dates, missing optional files)
- ℹ note / ✅ passed: collapsed
If an optional file is missing you must tick "Generate anyway?". A validation log can be downloaded as CSV or Excel.
If you change an input after generating, a notice says the report on screen is stale.

## Files
- `app.py` – navigation. `pages/` – the four pages. `kmmu/` – engine (`engine`, `render`, `build`, `compare`), `validate`, `runner`, `ui`.
- `assets/daily_template.xlsx` – the daily layout template; `assets/logo.png`. Replace the template to change the daily layout.
- `tests/` – regression scripts (take your own input folders; no data is shipped).
- `docs/Daily_Report_Spec_v1.md` – metric definitions and rules.

## Run locally
`pip install -r requirements.txt` then `streamlit run app.py`.
See DEPLOY.md for hosting.

## v1.1 changes
- IDC header dates now follow the single date picked (typed-in template dates are replaced).
- Defaulter BO sheets: four extra tables below the original (Parcels, Documents, DSS, BOs failing all three), each with period and single-date columns, worst first; same editable thresholds and colouring.
- Comparative page: DSS, Letter Box and COD are optional (blank columns, "Generate anyway?"); DTR still required.
- DSS: date-wise exports (real `event_date`) are filtered to the picked period and single date; the same file may fill both slots. Aggregated exports behave as before. Letter Box date-wise is not supported until a sample with a date column is available; COD is not date-wise.
- Divisional Summary (daily): COD Digital Transaction Summary blocks (SO&HO, BO, all) below the three tables.

## v1.2 changes
- Defaulter BO sheets: tables 2-5 (Parcels, Documents, DSS, failing all three) sit side by side below table 1, landscape A3 fit-to-width; signature comes after them. The parcels table now shows Parcels On Hold D+0 (received minus delivered/returned/redirected on D+0) instead of "actioned".
- New sheet "Highest Negative Impact": top 25 Only-SO (incl. HO) and top 25 Only-BO offices ranked by parcels on hold for the period, with sub division, parent SPO, office ID, counts, D+0 %, share of division on-hold and cumulative share.

## v1.3
- Defaulter tables show received and not-actioned counts: Parcels and Documents "On Hold D+0", DSS "Articles Not on DSS" (PDM minus DSS).
