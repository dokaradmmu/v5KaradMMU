import os, tempfile, datetime as dt
import streamlit as st
from kmmu import ui, runner, validate as V

ui.header("IDC Report", "standalone Invoiced Delivery Compliance workbook")
st.markdown("##### Step 1 – Report dates")
c = st.columns(4)
d_from = c[0].date_input("Report period – From", value=None, key="i_from", format="DD/MM/YYYY")
d_to = c[1].date_input("Report period – To", value=None, key="i_to", format="DD/MM/YYYY")
day = c[2].date_input("Single date", value=None, key="i_day", format="DD/MM/YYYY")
rd = c[3].date_input("IDC report date (letter)", value=dt.date.today(), key="i_rd", format="DD/MM/YYYY")
if not (d_from and d_to and day):
    st.info("Pick the report period and the single date to continue."); st.stop()
st.markdown("##### Step 2 – Files")
top = (d_from, d_to, day); tmp = st.session_state.setdefault("_tmp_idc", tempfile.mkdtemp())
S = dict(p1=ui.slot("IDC DPR – part 1", "i_1", "idc_dpr", "range", top, tmp, required=True),
         p2=ui.slot("IDC DPR – part 2", "i_2", "idc_dpr", "range", top, tmp),
         ds=ui.slot("IDC DSS", "i_s", "idc_dss", "range", top, tmp, required=True))
ui.ready_strip(list(S.values()))
fp = ui.digest([d_from, d_to, day, rd] + [(s["file"], s["d0"], s["d1"]) for s in S.values()])
files = dict(idc_dpr=[S["p1"]["path"], S["p2"]["path"]], idc_dss=S["ds"]["path"])
fs = runner.validate_idc(files, d_from, d_to, day, rd)
for s in S.values(): fs += s["findings"]
st.markdown("##### Step 3 – Check and generate")
fs = ui.show_findings(fs); ui.log_buttons(fs, "idc")
if st.button("Generate IDC report", type="primary", disabled=V.has_errors(fs)):
    out = os.path.join(tmp, f"IDC Report {day:%d.%m.%Y}.xlsx")
    with st.spinner("Building…"): runner.run_idc(files, d_from, d_to, day, rd, None, out)
    st.session_state["idc_out"] = (out, fp)
if "idc_out" in st.session_state:
    out, fp0 = st.session_state["idc_out"]
    if fp0 != fp: st.warning("Inputs have changed since this report was generated. Generate again to update it.")
    st.success(f"Report ready: {os.path.basename(out)}"); ui.delivery(out, os.path.basename(out))
