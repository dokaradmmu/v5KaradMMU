"""Input checks for KaradMMU.

Every check returns a Finding with a severity:
  error   - blocks the report (nothing wrong is ever produced silently)
  warning - shown prominently, does not block
  info    - FYI, collapsed by default
  pass    - the check ran and was fine, collapsed by default
Missing data is always shown as blank in the report, never as 0.
"""
import hashlib
from dataclasses import dataclass
import numpy as np, pandas as pd
from .engine import _csv, load_master, SUBS

ORDER = {"error": 0, "warning": 1, "info": 2, "pass": 3}
LABEL = {"dtr": "Delivery Transit Analysis Report", "dss": "DSS", "lb": "Letter Box", "cod": "COD",
         "idc_dpr": "IDC DPR", "idc_dss": "IDC DSS", "master": "Office Master"}
SCHEMAS = {
    "dtr": ["office_id", "receipt_date", "Product Category", "Received", "D0 Delivered", "D0 Returned", "D0 Redirected"],
    "dss": ["office_id", "total_pdm_art_count", "total_dss_art_count"],
    "lb": ["office-id", "total-letterboxes", "total-cleared"],
    "cod": ["Office ID", "Total COD Count", "COD Digital Count"],
    "idc_dpr": ["Date", "Product", "Postman", "Invoiced", "Returned", "Deposited", "Redirected"],
    "idc_dss": ["Invoiced Date", "Postman Name", "PDMS Invoiced Count", "DSS Invoiced Count"],
}
MASTER_COLS = ["Office ID", "Office Name", "Sub Office Name", "Sub Division Name", "Office Type Code"]
ID_COL = {"dtr": "office_id", "dss": "office_id", "lb": "office-id", "cod": "Office ID"}
SHORT = {"dtr": "DTR", "dss": "DSS", "lb": "LB", "cod": "COD", "idc_dpr": "IDC DPR", "idc_dss": "IDC DSS"}


@dataclass
class Finding:
    level: str
    code: str
    title: str
    detail: str = ""
    slot: str = ""


def F(level, code, title, detail="", slot=""): return Finding(level, code, title, detail, slot)
def sort_findings(fs): return sorted(fs, key=lambda f: (ORDER[f.level], f.code))
def has_errors(fs): return any(f.level == "error" for f in fs)
def to_frame(fs): return pd.DataFrame([f.__dict__ for f in sort_findings(fs)], columns=["level", "code", "title", "detail", "slot"])
def fmt_d(d): return pd.Timestamp(d).strftime("%d-%b-%Y")
def names(xs, n=12): xs = list(xs); return ", ".join(map(str, xs[:n])) + (f" … and {len(xs) - n} more" if len(xs) > n else "")

def file_hash(path):
    h = hashlib.md5()
    with open(path, "rb") as f:
        for ch in iter(lambda: f.read(1 << 20), b""): h.update(ch)
    return h.hexdigest()


# ---------------------------------------------------------------- reading + schema
def guess_kind(cols):
    cols = set(cols)
    return [k for k, req in SCHEMAS.items() if set(req) <= cols]


def read_checked(kind, path, slot):
    """Return (DataFrame | None, [Finding]). None means the file cannot be used."""
    fs = []
    try: d = _csv(path)
    except Exception as e:
        return None, [F("error", f"{kind.upper()}-READ", f"{slot}: file could not be read", f"{type(e).__name__}: {e}", slot)]
    if d.empty:
        return None, [F("error", f"{kind.upper()}-EMPTY", f"{slot}: the file has no rows", "Export it again.", slot)]
    d.columns = [str(c).strip() for c in d.columns]
    missing = [c for c in SCHEMAS[kind] if c not in d.columns]
    if missing:
        hint = guess_kind(d.columns)
        extra = f" This looks like a {LABEL[hint[0]]} file, so it may be in the wrong slot." if hint else ""
        return None, [F("error", f"{kind.upper()}-SCHEMA", f"{slot}: expected columns are missing",
                        f"Missing: {names(missing)}.{extra}", slot)]
    fs.append(F("pass", f"{kind.upper()}-SCHEMA", f"{slot}: columns are as expected", f"{len(d):,} rows.", slot))
    return d, fs


def read_master(path):
    """Return (M | None, [Finding])."""
    fs = []
    try:
        raw = pd.read_excel(path, sheet_name=0)
    except Exception as e:
        return None, [F("error", "MST-READ", "Office Master could not be read", f"{type(e).__name__}: {e}", "Office Master")]
    raw.columns = [str(c).strip() for c in raw.columns]
    miss = [c for c in MASTER_COLS if c not in raw.columns]
    if miss:
        return None, [F("error", "MST-SCHEMA", "Office Master: expected columns are missing", f"Missing: {names(miss)}", "Office Master")]
    M = load_master(path)
    if M.empty: return None, [F("error", "MST-EMPTY", "Office Master has no offices", "", "Office Master")]
    dup = M[M.id.duplicated(keep=False)]
    if len(dup): fs.append(F("error", "MST-DUP", "Office Master has repeated Office IDs", names(sorted(set(dup.id))), "Office Master"))
    bad_t = M[M.Group.isna()]
    if len(bad_t): fs.append(F("warning", "MST-TYPE", "Offices with an unknown Office Type Code are ignored", names(bad_t.name), "Office Master"))
    odd = sorted(set(M.Sub) - set(SUBS))
    if odd: fs.append(F("warning", "MST-SUB", "Sub divisions not in the report's three sub divisions",
                        f"{names(odd)} – offices there appear in the totals but in no sub-division table.", "Office Master"))
    g = M.Group.value_counts()
    fs.append(F("info", "MST-COUNT", f"Office Master: {len(M)} offices",
                f"{int(g.get('BO', 0))} B.Os, {int(g.get('SO', 0))} S.Os / H.O. Sub divisions: " + ", ".join(f"{s} {int((M.Sub == s).sum())}" for s in SUBS), "Office Master"))
    return M, fs


# ---------------------------------------------------------------- per-file content checks
def coverage(kind, d, M, slot):
    fs = []
    col = ID_COL[kind]
    ids = pd.to_numeric(d[col], errors="coerce")
    bad = int(ids.isna().sum())
    if bad: fs.append(F("warning", f"{kind.upper()}-ID", f"{slot}: {bad} rows have no valid Office ID and are ignored", "", slot))
    ids = ids.dropna().astype(int)
    known = set(M.id); zero = int((ids == 0).sum()); ids = ids[ids != 0]
    if zero: fs.append(F("info", f"{kind.upper()}-ZERO", f"{slot}: {zero} row(s) with Office ID 0 are not offices and are ignored", "", slot))
    unk = sorted(set(ids) - known)
    if unk:
        fs.append(F("warning", f"{kind.upper()}-UNK", f"{slot}: {len(unk)} {'office is' if len(unk) == 1 else 'offices are'} not in the Office Master and left out of the report",
                    f"Office IDs: {names(unk)}. If these are new or transferred offices, update the Office Master.", slot))
    present = len(set(ids) & known)
    fs.append(F("info", f"{kind.upper()}-COV", f"{slot}: data for {present} of {len(M)} offices",
                "Offices with no data show blank, not 0 %.", slot))
    return fs


def check_numeric(d, cols, kind, slot):
    fs = []
    for c in cols:
        x = pd.to_numeric(d[c], errors="coerce"); bad = int((x.isna() & d[c].notna()).sum()); neg = int((x < 0).sum())
        if bad: fs.append(F("warning", f"{kind.upper()}-NUM", f"{slot}: {bad} non-numeric values in '{c}'", "Treated as blank.", slot))
        if neg: fs.append(F("warning", f"{kind.upper()}-NEG", f"{slot}: {neg} negative values in '{c}'", "", slot))
    return fs


def dtr_dates(d):
    return pd.to_datetime(d["receipt_date"].astype(str).str[:10], errors="coerce")


def date_coverage(dates, d_from, d_to, day, kind, slot, day_matters=True):
    """Check that the period is covered; separate Sundays (expected) from other missing days."""
    fs = []
    dates = dates.dropna()
    if dates.empty:
        return [F("error", f"{kind.upper()}-DATE", f"{slot}: no readable dates in the file", "", slot)]
    d_from, d_to, day = pd.Timestamp(d_from), pd.Timestamp(d_to), pd.Timestamp(day)
    inside = dates[(dates >= d_from) & (dates <= d_to)]
    out = len(dates) - len(inside)
    if inside.empty:
        return [F("error", f"{kind.upper()}-RANGE", f"{slot}: no rows fall inside {fmt_d(d_from)} to {fmt_d(d_to)}",
                  f"The file covers {fmt_d(dates.min())} to {fmt_d(dates.max())}. Check the dates you picked and the file.", slot)]
    if out:
        fs.append(F("info", f"{kind.upper()}-OUT", f"{slot}: {out:,} rows outside the picked dates are ignored",
                    f"File covers {fmt_d(dates.min())} to {fmt_d(dates.max())}.", slot))
    have = set(inside.dt.normalize())
    all_days = pd.date_range(d_from, d_to)
    miss = [x for x in all_days if x not in have]
    sun = [x for x in miss if x.dayofweek == 6]; oth = [x for x in miss if x.dayofweek != 6]
    if oth: fs.append(F("warning", f"{kind.upper()}-GAP", f"{slot}: no rows for {len(oth)} non-Sunday date(s)",
                        names([x.strftime('%d-%b') for x in oth]) + ". Holiday, or a missing part of the export?", slot))
    if sun: fs.append(F("info", f"{kind.upper()}-SUN", f"{slot}: no rows on {len(sun)} Sunday(s)", names([x.strftime('%d-%b') for x in sun]), slot))
    if day_matters:
        if day not in have:
            fs.append(F("warning", f"{kind.upper()}-DAY", f"{slot}: no rows on the single date {fmt_d(day)}",
                        "The single-date columns for this file will be blank.", slot))
        else:
            fs.append(F("pass", f"{kind.upper()}-DAY", f"{slot}: has rows on the single date {fmt_d(day)}", "", slot))
    if not miss: fs.append(F("pass", f"{kind.upper()}-FULL", f"{slot}: every date in the range has rows", "", slot))
    return fs


def check_dtr(parts, M, d_from, d_to, day):
    fs = []; frames = []
    for i, (slot, p) in enumerate(parts, 1):
        d, f_ = read_checked("dtr", p, slot); fs += f_
        if d is not None: d["_part"] = slot; frames.append(d)
    if not frames: return None, fs
    # parts must have the same layout (one is not a period total)
    cols = [set(c.columns) - {"_part"} for c in frames]
    if len(frames) > 1 and cols[0] != cols[1]:
        diff = sorted((cols[0] ^ cols[1]))
        fs.append(F("error", "DTR-LAYOUT", "The two DTR parts have different columns",
                    f"Differences: {names(diff)}. One part may be a differently-shaped export (for example without a date column).", "DTR"))
        return None, fs
    d = pd.concat(frames, ignore_index=True)
    d["_dt"] = dtr_dates(d)
    bad = int(d["_dt"].isna().sum())
    if bad: fs.append(F("warning", "DTR-BADDATE", f"DTR: {bad} rows have an unreadable date and are ignored", "", "DTR"))
    fs += date_coverage(d["_dt"], d_from, d_to, day, "dtr", "DTR")
    fs += check_numeric(d, ["Received", "D0 Delivered", "D0 Returned", "D0 Redirected"], "dtr", "DTR")
    key = ["office_id", "receipt_date", "Product Code", "Product Category", "Customer ID", "Contract ID"] if "Product Code" in d.columns else ["office_id", "receipt_date", "Product Category"]
    ex = int(d.drop(columns=["_part"]).duplicated().sum())
    if ex: fs.append(F("warning", "DTR-DUPROW", f"DTR: {ex:,} exact repeated rows",
                       "Identical rows are counted as they appear. If a day was exported twice, remove the extra copy.", "DTR"))
    if len(frames) > 1:
        a, b = [set(dtr_dates(x).dropna().dt.normalize()) for x in frames]
        ov = sorted(a & b)
        if ov: fs.append(F("error", "DTR-OVERLAP", "The two DTR parts both contain the same dates",
                           f"{names([x.strftime('%d-%b') for x in ov])}. Those days would be counted twice.", "DTR"))
    act = d["D0 Delivered"].fillna(0) + d["D0 Returned"].fillna(0) + d["D0 Redirected"].fillna(0)
    over = int((act > d["Received"].fillna(0)).sum())
    if over: fs.append(F("warning", "DTR-D0", f"DTR: {over} rows where D0 actioned is more than received", "", "DTR"))
    fs += coverage("dtr", d, M, "DTR")
    return d, fs


def check_dss(path_mtd, path_day, M, label_m="DSS (period)", label_d="DSS (single date)", same_ok=False):
    fs = []; dm = dd = None
    if path_mtd:
        dm, f_ = read_checked("dss", path_mtd, label_m); fs += f_
    if path_day:
        dd, f_ = read_checked("dss", path_day, label_d); fs += f_
    for d, s in ((dm, label_m), (dd, label_d)):
        if d is None: continue
        fs += check_numeric(d, ["total_pdm_art_count", "total_dss_art_count"], "dss", s)
        pdm = pd.to_numeric(d.total_pdm_art_count, errors="coerce"); dss = pd.to_numeric(d.total_dss_art_count, errors="coerce")
        over = int((dss > pdm).sum())
        if over: fs.append(F("warning", "DSS-GT", f"{s}: {over} rows where DSS articles exceed PDM articles", "", s))
        fs += coverage("dss", d, M, s)
    from .engine import dss_event_dates
    dated = dm is not None and dss_event_dates(dm) is not None
    fs += pair_check(dm, dd, "total_dss_art_count", "dss", label_m, label_d, same_ok, dated)
    return dm, dd, fs


def check_cod(path_mtd, path_day, M, label_m="COD (period)", label_d="COD (single date)", same_ok=False):
    fs = []; dm = dd = None
    if path_mtd:
        dm, f_ = read_checked("cod", path_mtd, label_m); fs += f_
    if path_day:
        dd, f_ = read_checked("cod", path_day, label_d); fs += f_
    for d, s in ((dm, label_m), (dd, label_d)):
        if d is None: continue
        fs += check_numeric(d, ["Total COD Count", "COD Digital Count"], "cod", s)
        over = int((pd.to_numeric(d["COD Digital Count"], errors="coerce") > pd.to_numeric(d["Total COD Count"], errors="coerce")).sum())
        if over: fs.append(F("warning", "COD-GT", f"{s}: {over} rows where digital count exceeds total COD count", "", s))
        fs += coverage("cod", d, M, s)
    fs += pair_check(dm, dd, "Total COD Count", "cod", label_m, label_d, same_ok)
    return dm, dd, fs


def pair_check(dm, dd, col, kind, lm, ld, same_ok=False, dated=False):
    """Period file against single-date file: catches the same file in both slots and a day larger than the period."""
    if dm is None or dd is None: return []
    tm = pd.to_numeric(dm[col], errors="coerce").sum(); td = pd.to_numeric(dd[col], errors="coerce").sum()
    if len(dm) == len(dd) and tm == td and dm.reset_index(drop=True).equals(dd.reset_index(drop=True)):
        if dated:
            return [F("pass", f"{kind.upper()}-SAMED", f"{lm} and {ld} are the same date-wise file, as allowed",
                      "The file holds one row per day, so the report takes the period and the single date from it.", kind.upper())]
        if same_ok:
            return [F("pass", f"{kind.upper()}-SAME1", f"{lm} and {ld} are identical, as expected",
                      "The report period is a single day, so both exports cover the same day.", kind.upper())]
        return [F("error", f"{kind.upper()}-SAME", f"{lm} and {ld} are the same file",
                  "Upload the period export in the first slot and the single-date export in the second.", kind.upper())]
    if td > tm and not dated:
        return [F("error", f"{kind.upper()}-DAYGT", f"{ld} is larger than {lm}",
                  f"Single date {td:,.0f} against period {tm:,.0f}. The files are probably in the wrong slots.", kind.upper())]
    return [F("pass", f"{kind.upper()}-PAIR", f"{ld} is within {lm}", f"{td:,.0f} of {tm:,.0f}.", kind.upper())]


def check_lb(path, M, label="Letter Box"):
    fs = []
    d, f_ = read_checked("lb", path, label); fs += f_
    if d is None: return None, fs
    fs += check_numeric(d, ["total-letterboxes", "total-cleared"], "lb", label)
    over = int((pd.to_numeric(d["total-cleared"], errors="coerce") > pd.to_numeric(d["total-letterboxes"], errors="coerce")).sum())
    if over: fs.append(F("warning", "LB-GT", f"{label}: {over} rows where cleared exceeds letter boxes", "", label))
    n = d.groupby("office-id").size()
    if n.nunique() > 1:
        fs.append(F("info", "LB-ROWS", f"{label}: offices have different numbers of rows ({int(n.min())} to {int(n.max())})",
                    "Letter Box clearance is the sum of cleared over the sum of boxes, so offices with fewer days weigh less.", label))
    else:
        fs.append(F("info", "LB-ROWS", f"{label}: {int(n.iloc[0])} days of data per office", "", label))
    fs += coverage("lb", d, M, label)
    return d, fs


def check_idc(dpr_paths, dss_path, d_from, d_to, day):
    fs = []; frames = []
    for i, p in enumerate(dpr_paths, 1):
        slot = f"IDC DPR part {i}"; d, f_ = read_checked("idc_dpr", p, slot); fs += f_
        if d is not None: frames.append(d)
    dpr = pd.concat(frames, ignore_index=True) if frames else None
    if dpr is not None:
        dt_ = pd.to_datetime(dpr.Date, format="%d-%m-%Y", errors="coerce")
        bad = int(dt_.isna().sum())
        if bad: fs.append(F("warning", "IDCDPR-BADDATE", f"IDC DPR: {bad} rows with a date not in dd-mm-yyyy form are ignored", "", "IDC DPR"))
        fs += date_coverage(dt_, d_from, d_to, day, "idcdpr", "IDC DPR")
        fs += check_numeric(dpr, ["Invoiced", "Returned", "Deposited", "Redirected"], "idcdpr", "IDC DPR")
        dep = int((pd.to_numeric(dpr.Deposited, errors="coerce") > pd.to_numeric(dpr.Invoiced, errors="coerce")).sum())
        if dep: fs.append(F("warning", "IDCDPR-DEP", f"IDC DPR: {dep} rows where deposited exceeds invoiced", "", "IDC DPR"))
        if len(frames) > 1:
            a, b = [set(pd.to_datetime(x.Date, format="%d-%m-%Y", errors="coerce").dropna()) for x in frames]
            ov = sorted(a & b)
            if ov: fs.append(F("error", "IDCDPR-OVERLAP", "The two IDC DPR parts contain the same dates",
                               names([x.strftime('%d-%b') for x in ov]) + ". Those days would be counted twice.", "IDC DPR"))
        pe = int(dpr.Postman.isna().sum())
        if pe: fs.append(F("warning", "IDCDPR-POSTMAN", f"IDC DPR: {pe} rows have no postman name", "", "IDC DPR"))
    dss = None
    if dss_path:
        dss, f_ = read_checked("idc_dss", dss_path, "IDC DSS"); fs += f_
        if dss is not None:
            dt_ = pd.to_datetime(dss["Invoiced Date"], format="%d-%m-%Y", errors="coerce")
            fs += date_coverage(dt_, d_from, d_to, day, "idcdss", "IDC DSS")
            fs += check_numeric(dss, ["PDMS Invoiced Count", "DSS Invoiced Count"], "idcdss", "IDC DSS")
            over = int((pd.to_numeric(dss["DSS Invoiced Count"], errors="coerce") > pd.to_numeric(dss["PDMS Invoiced Count"], errors="coerce")).sum())
            if over: fs.append(F("warning", "IDCDSS-GT", f"IDC DSS: {over} rows where DSS exceeds PDMS", "", "IDC DSS"))
    if dpr is not None and dss is not None:
        a = set(dpr.Postman.dropna().astype(str).str.split().str.join(" ").str.title()); b = set(dss["Postman Name"].dropna().astype(str).str.split().str.join(" ").str.title())
        only_d, only_s = sorted(a - b), sorted(b - a)
        if only_d or only_s:
            fs.append(F("info", "IDC-NAMES", "Postman names differ between IDC DPR and IDC DSS",
                        f"Only in DPR: {names(only_d, 6) or '–'}. Only in DSS: {names(only_s, 6) or '–'}. Each shows blank for the missing part.", "IDC"))
    return dpr, dss, fs


# ---------------------------------------------------------------- pickers
def check_dates_picked(d_from, d_to, day=None, report_date=None, label=""):
    fs = []
    d_from, d_to = pd.Timestamp(d_from), pd.Timestamp(d_to)
    if d_to < d_from:
        return [F("error", "DATE-ORDER", f"{label}'To date' is before 'From date'", f"{fmt_d(d_from)} to {fmt_d(d_to)}.", "Dates")]
    if day is not None:
        day = pd.Timestamp(day)
        if day < d_from or day > d_to:
            fs.append(F("error", "DATE-DAY", "The single date is outside the period", f"Single date {fmt_d(day)}, period {fmt_d(d_from)} to {fmt_d(d_to)}.", "Dates"))
        if day != d_to:
            fs.append(F("warning", "DATE-DAY2", "The single date is not the last day of the period",
                        f"Single date {fmt_d(day)}, period ends {fmt_d(d_to)}. Usual practice is that they match.", "Dates"))
    if report_date is not None:
        rd = pd.Timestamp(report_date)
        if rd < d_to: fs.append(F("warning", "DATE-REP", "The report date is before the end of the data period", f"Report date {fmt_d(rd)}, data to {fmt_d(d_to)}.", "Dates"))
        elif (rd - d_to).days > 10: fs.append(F("info", "DATE-REP2", f"The report date is {(rd - d_to).days} days after the data period", "", "Dates"))
    if not fs: fs.append(F("pass", "DATE-OK", f"{label}Dates look consistent", "", "Dates"))
    return fs


def check_comparative_periods(a, b):
    fs = []
    a0, a1, b0, b1 = map(pd.Timestamp, (*a, *b))
    if a0 > a1 or b0 > b1: return [F("error", "CMP-ORDER", "A 'From date' is after its 'To date'", "", "Dates")]
    if a1 >= b0: fs.append(F("error", "CMP-OVERLAP", "The two periods overlap", f"Month A ends {fmt_d(a1)}, Month B starts {fmt_d(b0)}. Month A should be the earlier one.", "Dates"))
    la, lb = (a1 - a0).days + 1, (b1 - b0).days + 1
    if la != lb: fs.append(F("info", "CMP-LEN", f"The periods have different lengths ({la} and {lb} days)",
                             "Percentages compare fairly; counts such as articles received do not.", "Dates"))
    return fs or [F("pass", "CMP-OK", "The two periods look consistent", "", "Dates")]


# ---------------------------------------------------------------- per-file declared dates (the date pickers beside each upload)
DATED = ("dtr", "idc_dpr", "idc_dss", "dss")


def file_range(kind, d):
    """First and last date actually present in a date-bearing file (None for files without dates)."""
    if kind == "dtr": x = dtr_dates(d)
    elif kind == "idc_dpr": x = pd.to_datetime(d["Date"], format="%d-%m-%Y", errors="coerce")
    elif kind == "idc_dss": x = pd.to_datetime(d["Invoiced Date"], format="%d-%m-%Y", errors="coerce")
    elif kind == "dss":
        from .engine import dss_event_dates
        x = dss_event_dates(d)
        if x is None: return None
    else: return None
    x = x.dropna()
    return (x.min().normalize(), x.max().normalize()) if len(x) else None


def check_declared(label, kind, mode, d0, d1, top, rng):
    """Compare the dates picked beside a file with the report period and (for dated files) with what the file holds.
    top = (period_from, period_to, single_date). mode: 'range' | 'day'."""
    tf, tt, td = (pd.Timestamp(x) for x in top)
    d0 = pd.Timestamp(d0); d1 = pd.Timestamp(d1) if d1 is not None else d0
    if mode == "day":
        if d0 != td:
            return [F("error", "DECL-DAY", f"{label}: date picked is {fmt_d(d0)} but the report's single date is {fmt_d(td)}",
                      "Set this file's date to the single date, or change the single date at the top.", label)]
        if kind == "dss" and rng and not (rng[0] <= td <= rng[1]):
            return [F("error", "DECL-DAYFILE", f"{label}: this date-wise file covers {fmt_d(rng[0])} to {fmt_d(rng[1])} and does not contain {fmt_d(td)}",
                      "Upload a DSS file that includes the single date.", label)]
        return []
    if d1 < d0: return [F("error", "DECL-ORDER", f"{label}: 'To' is before 'From'", "", label)]
    if kind in DATED and rng:
        if d0 < rng[0] or d1 > rng[1]:
            return [F("error", "DECL-FILE", f"{label}: you picked {fmt_d(d0)} to {fmt_d(d1)} but the file covers {fmt_d(rng[0])} to {fmt_d(rng[1])}",
                      "Pick dates the file actually contains, or upload the right file.", label)]
        if d1 < tf or d0 > tt:
            return [F("error", "DECL-OUT", f"{label}: picked dates fall outside the report period", f"Report period {fmt_d(tf)} to {fmt_d(tt)}.", label)]
        if d0 < tf or d1 > tt:
            return [F("info", "DECL-PART", f"{label}: part of the picked dates is outside the report period and is ignored", "", label)]
        return []
    if (d0, d1) != (tf, tt):
        return [F("error", "DECL-PERIOD", f"{label}: picked dates {fmt_d(d0)} to {fmt_d(d1)} differ from the report period {fmt_d(tf)} to {fmt_d(tt)}",
                  "This file has no dates inside it, so it must be the export for the whole report period.", label)]
    return []


def dss_is_datewise(path):
    from .engine import dss_event_dates
    d, _ = read_checked("dss", path, "DSS")
    return d is not None and dss_event_dates(d) is not None
