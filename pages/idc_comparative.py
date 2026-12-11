import os, tempfile, datetime as dt
import streamlit as st
from kmmu import ui, runner, validate as V

ui.header("IDC Comparative Report", "postman-wise IDC comparison, two months")
st.markdown("##### Step 1 – Dates")
rd = st.date_input("Report date (letter)", value=dt.date.today(), key="ic_rd", format="DD/MM/YYYY")
cols = st.columns(2); per = {}
for col, tag, k in zip(cols, ("Month A (earlier)", "Month B (later)"), "AB"):
    with col:
        a, b = st.columns(2)
        per[k] = (a.date_input(f"{tag} – From", value=None, key=f"ic_f{k}", format="DD/MM/YYYY"), b.date_input(f"{tag} – To", value=None, key=f"ic_t{k}", format="DD/MM/YYYY"))
if not all(per["A"]) or not all(per["B"]):
    st.info("Pick the From and To dates for both months to continue."); st.stop()
tmp = st.session_state.setdefault("_tmp_icmp", tempfile.mkdtemp())
st.markdown("##### Step 2 – Files")
SL = {}; fl = {}
for tag, k in (("Month A", "A"), ("Month B", "B")):
    st.markdown(f"**{tag}** · {per[k][0]:%d %b %Y} to {per[k][1]:%d %b %Y}")
    top = (*per[k], per[k][1])
    SL[k] = dict(p1=ui.slot("IDC DPR – part 1", f"ic_1{k}", "idc_dpr", "range", top, tmp, required=True),
                 p2=ui.slot("IDC DPR – part 2", f"ic_2{k}", "idc_dpr", "range", top, tmp),
                 ds=ui.slot("IDC DSS", f"ic_s{k}", "idc_dss", "range", top, tmp, required=True))
    fl[k] = dict(idc_dpr=[SL[k]["p1"]["path"], SL[k]["p2"]["path"]], idc_dss=SL[k]["ds"]["path"])
allslots = [x for k in "AB" for x in SL[k].values()]
ui.ready_strip(allslots)
fp = ui.digest([per, rd] + [(s["file"], s["d0"], s["d1"]) for s in allslots])
fs = runner.validate_idc_comparative(per["A"], per["B"], fl["A"], fl["B"])
for s in allslots: fs += s["findings"]
st.markdown("##### Step 3 – Check and generate")
fs = ui.show_findings(fs); ui.log_buttons(fs, "idc_comparative")
if st.button("Generate IDC comparative report", type="primary", disabled=V.has_errors(fs)):
    a0, a1 = per["A"]; b0, b1 = per["B"]
    out = os.path.join(tmp, f"IDC Comparative Report {a0:%b}-{b1:%b %Y}.xlsx")
    with st.spinner("Building…"): runner.run_idc_comparative(per["A"], per["B"], fl["A"], fl["B"], rd, out)
    st.session_state["icmp_out"] = (out, fp)
if "icmp_out" in st.session_state:
    out, fp0 = st.session_state["icmp_out"]
    if fp0 != fp: st.warning("Inputs have changed since this report was generated. Generate again to update it.")
    st.success(f"Report ready: {os.path.basename(out)}"); ui.delivery(out, os.path.basename(out))
