import os, tempfile, datetime as dt
import streamlit as st
from kmmu import ui, runner, validate as V
from kmmu.render import DEF_RULES

ui.header("Daily Report", "MMU Hub Daily Report workbook")
st.markdown("##### Step 1 – Report dates")
c = st.columns(5)
d_from = c[0].date_input("Report period – From", value=None, key="d_from", format="DD/MM/YYYY")
d_to = c[1].date_input("Report period – To", value=None, key="d_to", format="DD/MM/YYYY")
day = c[2].date_input("Single date", value=None, key="d_day", format="DD/MM/YYYY")
rd = c[3].date_input("Report date (letter)", value=dt.date.today(), key="d_rd", format="DD/MM/YYYY")
idc_d = c[4].date_input("IDC report date", value=rd, key="d_idcd", format="DD/MM/YYYY", help="Defaults to the report date.")
rules = ui.thresholds("d_", DEF_RULES)
if not (d_from and d_to and day):
    st.info("Pick the report period and the single date to continue."); st.stop()

st.markdown("##### Step 2 – Files")
st.caption("Each file has its own dates, pre-filled from Step 1 (or from the file itself where it has dates). A green tick means the file's columns and dates look right.")
top = (d_from, d_to, day)
tmp = st.session_state.setdefault("_tmp_daily", tempfile.mkdtemp())
S = {}
S["master"] = ui.slot("Office Master", "d_master", "master", "none", top, tmp, required=True)
S["dtr1"] = ui.slot("Delivery Transit Analysis Report – part 1", "d_dtr1", "dtr", "range", top, tmp, required=True)
S["dtr2"] = ui.slot("Delivery Transit Analysis Report – part 2", "d_dtr2", "dtr", "range", top, tmp)
S["dss_m"] = ui.slot("DSS – period", "d_dssm", "dss", "range", top, tmp)
S["dss_d"] = ui.slot("DSS – single date", "d_dssd", "dss", "day", top, tmp)
S["lb"] = ui.slot("Letter Box", "d_lb", "lb", "range", top, tmp)
S["cod_m"] = ui.slot("COD – period", "d_codm", "cod", "range", top, tmp)
S["cod_d"] = ui.slot("COD – single date", "d_codd", "cod", "day", top, tmp)
S["i1"] = ui.slot("IDC DPR – part 1", "d_idc1", "idc_dpr", "range", top, tmp)
S["i2"] = ui.slot("IDC DPR – part 2", "d_idc2", "idc_dpr", "range", top, tmp)
S["is"] = ui.slot("IDC DSS", "d_idcs", "idc_dss", "range", top, tmp)
ui.ready_strip(list(S.values()))

fp = ui.digest([d_from, d_to, day, rd, idc_d, rules] + [(s["file"], s["d0"], s["d1"]) for s in S.values()])
p = lambda k: S[k]["path"]
files = dict(master=p("master"), dtr=[p("dtr1"), p("dtr2")], dss_mtd=p("dss_m"), dss_day=p("dss_d"), lb=p("lb"),
             cod_mtd=p("cod_m"), cod_day=p("cod_d"), idc_dpr=[p("i1"), p("i2")], idc_dss=p("is"))
fs = runner.validate_daily(files, d_from, d_to, day, rd)
for s in S.values(): fs += s["findings"]
st.markdown("##### Step 3 – Check and generate")
fs = ui.show_findings(fs)
ui.log_buttons(fs, "daily")
blocked = V.has_errors(fs)
ok = True
if runner.has_blank_inputs(fs) and not blocked:
    ok = st.checkbox("Some files are missing. Generate anyway? Their columns will be blank (not 0 %).", key="d_anyway")
if st.button("Generate report", type="primary", disabled=blocked or not ok):
    out = os.path.join(tmp, f"MMU Hub Daily Report {day:%d.%m.%Y}.xlsx")
    with st.spinner("Building the workbook…"):
        runner.run_daily(files, d_from, d_to, day, rd, rules, out, idc_date=idc_d)
    st.session_state["daily_out"] = (out, fp)
if "daily_out" in st.session_state:
    out, fp0 = st.session_state["daily_out"]
    if fp0 != fp: st.warning("Inputs have changed since this report was generated. Generate again to update it.")
    st.success(f"Report ready: {os.path.basename(out)}")
    ui.delivery(out, os.path.basename(out))
