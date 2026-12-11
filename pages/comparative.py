import os, tempfile, datetime as dt
import streamlit as st
from kmmu import ui, runner, validate as V
from kmmu.render import DEF_RULES

ui.header("Comparative Report", "two-month comparison workbook")
st.markdown("##### Step 1 – Dates")
rd = st.date_input("Report date (letter)", value=dt.date.today(), key="c_rd", format="DD/MM/YYYY")
rules = ui.thresholds("c_", DEF_RULES)
cols = st.columns(2); per = {}
for col, tag, k in zip(cols, ("Month A (earlier)", "Month B (later)"), "AB"):
    with col:
        a, b = st.columns(2)
        per[k] = (a.date_input(f"{tag} – From", value=None, key=f"c_f{k}", format="DD/MM/YYYY"), b.date_input(f"{tag} – To", value=None, key=f"c_t{k}", format="DD/MM/YYYY"))
if not all(per["A"]) or not all(per["B"]):
    st.info("Pick the From and To dates for both months to continue."); st.stop()
tmp = st.session_state.setdefault("_tmp_cmp", tempfile.mkdtemp())
st.markdown("##### Step 2 – Files")
master = ui.slot("Office Master", "c_master", "master", "none", (*per["A"], per["A"][1]), tmp, required=True)
SL = {}; fl = {}
for tag, k in (("Month A", "A"), ("Month B", "B")):
    st.markdown(f"**{tag}** · {per[k][0]:%d %b %Y} to {per[k][1]:%d %b %Y}")
    top = (*per[k], per[k][1]); u = lambda lab, key, kind, mode="range", req=False: ui.slot(lab, f"c_{key}{k}", kind, mode, top, tmp, required=req)
    SL[k] = dict(dtr1=u("Delivery Transit Analysis Report – part 1", "dtr1", "dtr", req=True), dtr2=u("Delivery Transit Analysis Report – part 2", "dtr2", "dtr"),
                 dss=u("DSS", "dss", "dss"), lb=u("Letter Box", "lb", "lb"), cod=u("COD", "cod", "cod"))
    s = SL[k]
    fl[k] = dict(dtr=[s["dtr1"]["path"], s["dtr2"]["path"]], dss=s["dss"]["path"], lb=s["lb"]["path"], cod=s["cod"]["path"], idc_dpr=[], idc_dss=None)
allslots = [master] + [x for k in "AB" for x in SL[k].values()]
ui.ready_strip(allslots)
fp = ui.digest([per, rd, rules] + [(s["file"], s["d0"], s["d1"]) for s in allslots])
fs = runner.validate_comparative(master["path"], per["A"], per["B"], fl["A"], fl["B"], rd)
for s in allslots: fs += s["findings"]
st.markdown("##### Step 3 – Check and generate")
fs = ui.show_findings(fs); ui.log_buttons(fs, "comparative")
blocked = V.has_errors(fs); ok = True
if runner.has_blank_inputs(fs) and not blocked:
    ok = st.checkbox("Some optional files are missing. Generate anyway? Their columns will be blank (not 0 %).", key="c_anyway")
if st.button("Generate comparative report", type="primary", disabled=blocked or not ok):
    a0, a1 = per["A"]; b0, b1 = per["B"]
    out = os.path.join(tmp, f"MMU Comparative Report {a0:%b}-{b1:%b %Y}.xlsx") if a0.month != b0.month else os.path.join(tmp, "MMU Comparative Report.xlsx")
    with st.spinner("Building (about a minute)…"):
        runner.run_comparative(master["path"], per["A"], per["B"], fl["A"], fl["B"], rd, rules, out)
    st.session_state["cmp_out"] = (out, fp)
if "cmp_out" in st.session_state:
    out, fp0 = st.session_state["cmp_out"]
    if fp0 != fp: st.warning("Inputs have changed since this report was generated. Generate again to update it.")
    st.success(f"Report ready: {os.path.basename(out)}"); ui.delivery(out, os.path.basename(out))
