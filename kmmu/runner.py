"""Glue between the pages and the report engines: validate first, then build. No Streamlit imports here, so it is testable."""
import os
import pandas as pd
from . import validate as V
from .render import DEF_RULES
from .build import build_report, build_idc_only
from .compare import build_comparison, build_idc_comparison

TPL = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "assets", "daily_template.xlsx")
OPTIONAL_LABEL = {"dss_mtd": "DSS (period)", "dss_day": "DSS (single date)", "lb": "Letter Box", "cod_mtd": "COD (period)", "cod_day": "COD (single date)"}


def _master(path):
    if not path: return None, [V.F("error", "MST-MISSING", "Office Master is not uploaded", "It is needed on every run.", "Office Master")]
    return V.read_master(path)


def validate_daily(files, d_from, d_to, day, report_date, idc_date=None, with_idc=True):
    """files: master, dtr[list of 2 paths], dss_mtd, dss_day, lb, cod_mtd, cod_day, idc_dpr[list], idc_dss. Missing = None / []."""
    fs = V.check_dates_picked(d_from, d_to, day, report_date)
    M, f_ = _master(files.get("master")); fs += f_
    dtr_paths = [(f"DTR part {i}", p) for i, p in enumerate(files.get("dtr") or [], 1) if p]
    if not dtr_paths: fs.append(V.F("error", "DTR-MISSING", "Delivery Transit Analysis Report is not uploaded", "At least one part is needed.", "DTR"))
    if M is None or V.has_errors(fs): 
        if M is None: return fs
    if dtr_paths and M is not None:
        _, f_ = V.check_dtr(dtr_paths, M, d_from, d_to, day); fs += f_
    if M is not None:
        same = pd.Timestamp(d_from) == pd.Timestamp(d_to)
        _, _, f_ = V.check_dss(files.get("dss_mtd"), files.get("dss_day"), M, same_ok=same); fs += f_
        _, f_ = (V.check_lb(files["lb"], M) if files.get("lb") else (None, [])); fs += f_
        _, _, f_ = V.check_cod(files.get("cod_mtd"), files.get("cod_day"), M, same_ok=same); fs += f_
    for k in ("dss_mtd", "dss_day", "lb", "cod_mtd", "cod_day"):
        if not files.get(k): fs.append(V.F("warning", f"MISS-{k.upper()}", f"{OPTIONAL_LABEL[k]} is not uploaded",
                                           "Its columns will be blank in the report (never 0 %).", OPTIONAL_LABEL[k]))
    if with_idc:
        if files.get("idc_dpr") or files.get("idc_dss"):
            if not (files.get("idc_dpr") and files.get("idc_dss")):
                fs.append(V.F("warning", "IDC-PARTIAL", "Only one of IDC DPR / IDC DSS is uploaded", "The IDC Report sheet is left out.", "IDC"))
            else:
                _, _, f_ = V.check_idc([p for p in files["idc_dpr"] if p], files["idc_dss"], d_from, d_to, day); fs += f_
        else:
            fs.append(V.F("warning", "IDC-MISSING", "IDC files are not uploaded", "The IDC Report sheet is left out of the workbook.", "IDC"))
    return fs


def has_blank_inputs(fs): return any(f.code.startswith("MISS-") or f.code in ("IDC-MISSING", "IDC-PARTIAL") for f in fs)


def run_daily(files, d_from, d_to, day, report_date, rules, out_path, idc_date=None):
    f = {**files}
    for k in ("dss_mtd", "dss_day", "lb", "cod_mtd", "cod_day"): f.setdefault(k, None)
    f["dtr"] = [p for p in f.get("dtr") or [] if p]; f["idc_dpr"] = [p for p in f.get("idc_dpr") or [] if p]
    return build_report(f, d_from, d_to, day, report_date, {**DEF_RULES, **(rules or {})}, TPL, out_path, log=lambda *a, **k: None, idc_date=idc_date or report_date)


def validate_idc(files, d_from, d_to, day, report_date):
    fs = V.check_dates_picked(d_from, d_to, day, report_date)
    if not files.get("idc_dpr"): fs.append(V.F("error", "IDCDPR-MISSING", "IDC DPR is not uploaded", "", "IDC DPR"))
    if not files.get("idc_dss"): fs.append(V.F("error", "IDCDSS-MISSING", "IDC DSS is not uploaded", "", "IDC DSS"))
    if files.get("idc_dpr") and files.get("idc_dss"):
        _, _, f_ = V.check_idc([p for p in files["idc_dpr"] if p], files["idc_dss"], d_from, d_to, day); fs += f_
    return fs


def run_idc(files, d_from, d_to, day, report_date, rules, out_path):
    f = {"idc_dpr": [p for p in files["idc_dpr"] if p], "idc_dss": files["idc_dss"]}
    return build_idc_only(f, d_from, d_to, day, report_date, {**DEF_RULES, **(rules or {})}, TPL, out_path)


def _month(files, d_from, d_to, M, tag):
    fs = V.check_dates_picked(d_from, d_to, label=f"{tag}: ")
    dtr_paths = [(f"{tag} DTR part {i}", p) for i, p in enumerate(files.get("dtr") or [], 1) if p]
    if not dtr_paths: fs.append(V.F("error", "DTR-MISSING", f"{tag}: Delivery Transit Analysis Report is not uploaded", "", tag))
    elif M is not None:
        _, f_ = V.check_dtr(dtr_paths, M, d_from, d_to, d_to)
        # single-date gaps are irrelevant for a month: drop that one finding
        fs += [x for x in f_ if not x.code.endswith("-DAY")]
    for k, lab in (("dss", "DSS"), ("lb", "Letter Box"), ("cod", "COD")):
        if not files.get(k): fs.append(V.F("warning", f"MISS-{k.upper()}", f"{tag}: {lab} is not uploaded", "Its columns will be blank in the comparative (never 0 %).", tag))
    if M is not None:
        if files.get("dss"): _, f_ = V.read_checked("dss", files["dss"], f"{tag} DSS"); fs += f_ + (V.coverage("dss", _, M, f"{tag} DSS") if _ is not None else [])
        if files.get("lb"): d_, f_ = V.check_lb(files["lb"], M, f"{tag} Letter Box"); fs += f_
        if files.get("cod"): d_, f_ = V.read_checked("cod", files["cod"], f"{tag} COD"); fs += f_ + (V.coverage("cod", d_, M, f"{tag} COD") if d_ is not None else [])
    return fs


def validate_comparative(master, a, b, files_a, files_b, report_date=None):
    M, fs = _master(master)
    fs += V.check_comparative_periods(a, b)
    fs += _month(files_a, *a, M, "Month A"); fs += _month(files_b, *b, M, "Month B")
    pa, pb = files_a.get("dss"), files_b.get("dss")
    if pa and pb and V.file_hash(pa) == V.file_hash(pb) and not V.dss_is_datewise(pa):
        fs.append(V.F("error", "CMP-SAMEFILE", "Month A and Month B DSS are the same file", "", "DSS"))
    return fs


def run_comparative(master, a, b, files_a, files_b, report_date, rules, out_path):
    def norm(f): return {**f, "dtr": [p for p in f["dtr"] if p], "idc_dpr": [p for p in f["idc_dpr"] if p]}
    return build_comparison(norm(files_a), norm(files_b), a, b, master, out_path, report_date=report_date, rules={**DEF_RULES, **(rules or {})})


def validate_idc_comparative(a, b, files_a, files_b):
    fs = V.check_comparative_periods(a, b)
    for tag, per, f in (("Month A", a, files_a), ("Month B", b, files_b)):
        fs += V.check_dates_picked(*per, label=f"{tag}: ")
        if not f.get("idc_dpr") or not any(f["idc_dpr"]): fs.append(V.F("error", "IDCDPR-MISSING", f"{tag}: IDC DPR is not uploaded", "", tag))
        if not f.get("idc_dss"): fs.append(V.F("error", "IDCDSS-MISSING", f"{tag}: IDC DSS is not uploaded", "", tag))
        if any(f.get("idc_dpr") or []) and f.get("idc_dss"):
            _, _, f_ = V.check_idc([p for p in f["idc_dpr"] if p], f["idc_dss"], per[0], per[1], per[1])
            fs += [x for x in f_ if not x.code.endswith("-DAY")]
    return fs


def run_idc_comparative(a, b, files_a, files_b, report_date, out_path):
    norm = lambda f: {"idc_dpr": [p for p in f["idc_dpr"] if p], "idc_dss": f["idc_dss"]}
    return build_idc_comparison(norm(files_a), norm(files_b), a, b, out_path, report_date=report_date)
