# MMU reports – specification v1
## Definitions
- D+0 % = (D0 Delivered + D0 Returned + D0 Redirected) / Received. Parcel = Product Category containing "Parcel"; everything else = Documents.
- DSS % = DSS articles / PDM articles. RTS % = D0 Returned / Received. Redirected % = D0 Redirected / Received.
- Letter Box clearance = cleared / (boxes x days). COD digital % = digital / COD parcels. IDC delivery % = (Invoiced - Deposited) / Invoiced.
- Every group total is sum over sum, never an average of percentages.
## Colour rules (values baked in)
- D+0: green >= 93 %, red < 90 %. DSS: green >= 98 %, red < 95 %. Defaulter sheets use the editable defaulter thresholds. IDC has a 3-colour scale and a yellow data bar.
## Defaulter B.O.
Parcel D+0 < threshold OR Document D+0 < threshold OR DSS < threshold (period). Sorted by Parcel D+0 ascending. Defaults: D+0 93 %, DSS 99 %.
## Comparative
- Consistency: D+0 below 90 % / DSS below 95 % on at least half of days and at least 3 days (editable in code). Minimum 10 parcels for eligibility.
- Movement classes: Became defaulter / Both months / Cleared / No data in one month.
- Green = better, red = worse; for RTS and Redirected lower is better.
## Inputs
Dates: From, To, Single date, Report date (letter), IDC report date. Files: Delivery Transit Analysis Report (2 parts), DSS (period, single date), Letter Box, COD (period, single date), IDC DPR (2 parts), IDC DSS, Office Master.
