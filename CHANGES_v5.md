# KaradMMU v5 – changes since v4

1. **New page: Office DPR** (sidebar, after IDC Report) – postman-wise Delivery Productivity for offices other than IDC.
   - Same layout as the IDC Report sheet; one sheet per office (title = office name + report period).
   - Delivery % = (Invoiced - Deposited) / Invoiced, same as IDC.
   - Several DPR files (one per office) or one file with several offices; offices are told apart by "Office Name".
   - Optional DSS upload (same format as IDC DSS plus "Office Name") fills DSS Usage %.
   - Second sheet per office: "<Office> - Datewise" – per postman, per date: Parcels and Documents received, on hold (Deposited), redirected, returned (as per the DPR export).
   - Files: pages/office_dpr.py, kmmu/office_dpr.py; app.py has the new sidebar entry.
2. **Daily Report, Divisional Summary sheet** – the signature block now sits directly under the three summary tables; the three COD Digital Transaction tables come below it (kmmu/build.py).

Nothing else was changed. Deploy as in DEPLOY.md (app.py at the repo root).
