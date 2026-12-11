import os, tempfile, datetime as dt
import streamlit as st
from kmmu import ui, office_dpr as OD, validate as V
from kmmu.runner import TPL

ui.header("Office DPR Report", "postman-wise Delivery Productivity for offices other than IDC")
st.markdown("##### Step 1 – Report dates")
c = st.columns(4)
d_from = c[0].date_input("Report period – From", value=None, key="o_from", format="DD/MM/YYYY")
d_to = c[1].date_input("Report period – To", value=None, key="o_to", format="DD/MM/YYYY")
day = c[2].date_input("Single date", value=None, key="o_day", format="DD/MM/YYYY")
rd = c[3].date_input("Report date (letter)", value=dt.date.today(), key="o_rd", format="DD/MM/YYYY")
if not (d_from and d_to and day):
    st.info("Pick the report period and the single date to continue."); st.stop()
st.markdown("##### Step 2 – Files")
st.caption("Upload the office DPR file(s) in the same export format as the IDC DPR, with an 'Office Name' column. Select several files together to get one sheet per office. "
           "Layout and Delivery % = (Invoiced − Deposited) ÷ Invoiced are the same as the IDC report. Offices are told apart by the 'Office Name' column, so one file per office or several offices in one file both work.")
tmp = st.session_state.setdefault("_tmp_odpr", tempfile.mkdtemp())
ups = ui.uploader("Office DPR file(s)", "o_dpr", multiple=True)
dss_ups = ui.uploader("DSS file(s) (optional – fills DSS Usage %; same format as the IDC DSS, with an 'Office Name' column)", "o_dss", multiple=True)
paths = [ui.save_upload(f, tmp) for f in (ups or [])]; dss_paths = [ui.save_upload(f, tmp) for f in (dss_ups or [])]
fp = ui.digest([d_from, d_to, day, rd] + list(ups or []) + list(dss_ups or []))
st.markdown("##### Step 3 – Check and generate")
frames, fs = OD.validate(paths, d_from, d_to, day)
dss, f2 = OD.validate_dss(dss_paths, frames, d_from, d_to, day); fs = fs + f2
fs = ui.show_findings(fs); ui.log_buttons(fs, "office_dpr")
if st.button("Generate Office DPR report", type="primary", disabled=V.has_errors(fs)):
    out = os.path.join(tmp, f"Office DPR Report {day:%d.%m.%Y}.xlsx")
    with st.spinner("Building…"): OD.build(frames, d_from, d_to, day, rd, out, TPL, dss)
    st.session_state["odpr_out"] = (out, fp)
if "odpr_out" in st.session_state:
    out, fp0 = st.session_state["odpr_out"]
    if fp0 != fp: st.warning("Inputs have changed since this report was generated. Generate again to update it.")
    st.success(f"Report ready: {os.path.basename(out)}"); ui.delivery(out, os.path.basename(out))
