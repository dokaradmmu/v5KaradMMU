"""Postman-wise Delivery Productivity (DPR) report for offices other than IDC.

Same layout and Delivery % rule - (Invoiced - Deposited) / Invoiced - as the IDC Report sheet, one sheet per
office. It reuses the template drawing helpers read-only, so the existing reports are unaffected.
"""
import re
import numpy as np, pandas as pd
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import DataBarRule
from .engine import _csv
from .render import Ctx, init_sheet, clone_rows, put_row, num, _mix
from .validate import F, names, fmt_d

REQ = ["Date", "Office Name", "Product", "Postman", "Invoiced", "Returned", "Deposited", "Redirected"]
NUM = ["Invoiced", "Returned", "Deposited", "Redirected"]
ID_COLS = ["Date", "Office Name", "Product", "Batch", "Beat", "Postman"]


def norm(s): return re.sub(r"[\s.]+", "", str(s)).lower()


def read_dpr(path, slot):
    """(DataFrame | None, [Finding]) with the columns checked and cleaned."""
    try: d = _csv(path)
    except Exception as e: return None, [F("error", "ODPR-READ", f"{slot}: file could not be read", f"{type(e).__name__}: {e}", slot)]
    d.columns = [str(c).strip() for c in d.columns]
    if d.empty: return None, [F("error", "ODPR-EMPTY", f"{slot}: the file has no rows", "Export it again.", slot)]
    miss = [c for c in REQ if c not in d.columns]
    if miss: return None, [F("error", "ODPR-SCHEMA", f"{slot}: expected columns are missing", f"Missing: {names(miss)}", slot)]
    d["_Date"] = pd.to_datetime(d["Date"], format="%d-%m-%Y", errors="coerce")
    for c in NUM: d[c] = pd.to_numeric(d[c], errors="coerce")
    d["_src"] = slot
    return d, [F("pass", "ODPR-SCHEMA", f"{slot}: columns are as expected", f"{len(d):,} rows.", slot)]


def validate(paths, d_from, d_to, day):
    """Returns (frames, [Finding]). Errors block the report."""
    fs, frames = [], []
    if not d_from or not d_to or not day: fs.append(F("error", "ODPR-DATES", "Pick the report period and the single date", "", "Dates"))
    elif pd.Timestamp(d_from) > pd.Timestamp(d_to): fs.append(F("error", "ODPR-RANGE", "'From' is after 'To'", "", "Dates"))
    elif not (pd.Timestamp(d_from) <= pd.Timestamp(day) <= pd.Timestamp(d_to)):
        fs.append(F("warning", "ODPR-DAY", "The single date is outside the report period", "The single-date column will be blank.", "Dates"))
    paths = [p for p in paths if p]
    if not paths: fs.append(F("error", "ODPR-MISSING", "No DPR file is uploaded", "Upload at least one office DPR file.", "DPR"))
    for i, p in enumerate(paths, 1):
        d, f_ = read_dpr(p, f"DPR file {i}"); fs += f_
        if d is not None: frames.append(d)
    if frames and d_from and d_to:
        a = pd.concat(frames, ignore_index=True)
        bad = int(a._Date.isna().sum())
        if bad: fs.append(F("warning", "ODPR-BADDATE", f"{bad} rows with a date not in dd-mm-yyyy form are ignored", "", "DPR"))
        inr = a[(a._Date >= pd.Timestamp(d_from)) & (a._Date <= pd.Timestamp(d_to))]
        if inr.empty:
            fs.append(F("error", "ODPR-NOROWS", "No rows fall inside the report period",
                        f"The files cover {fmt_d(a._Date.min())} to {fmt_d(a._Date.max())}." if a._Date.notna().any() else "", "DPR"))
        else:
            have = set(inr._Date.dropna().unique())
            miss = [x for x in pd.date_range(d_from, d_to) if x not in have]
            if miss: fs.append(F("info", "ODPR-GAP", f"{len(miss)} date(s) in the period have no rows",
                                 names([fmt_d(x) for x in miss]) + ". Sundays and holidays are normal.", "DPR"))
            if pd.Timestamp(day) not in have: fs.append(F("warning", "ODPR-NODAY", f"No rows for the single date {fmt_d(day)}", "Its column will be blank.", "DPR"))
            for c in NUM:
                b = int((inr[c].isna()).sum()); n = int((inr[c] < 0).sum())
                if b: fs.append(F("warning", "ODPR-NUM", f"{b} non-numeric or blank values in '{c}'", "Treated as 0.", "DPR"))
                if n: fs.append(F("warning", "ODPR-NEG", f"{n} negative values in '{c}'", "", "DPR"))
            dep = int((inr.Deposited > inr.Invoiced).sum())
            if dep: fs.append(F("warning", "ODPR-DEP", f"{dep} rows where deposited exceeds invoiced", "", "DPR"))
            if inr["Office Name"].isna().any(): fs.append(F("warning", "ODPR-NONAME", f"{int(inr['Office Name'].isna().sum())} rows have no office name and are ignored", "", "DPR"))
            key = [c for c in ID_COLS if c in inr.columns]
            if len(frames) > 1:
                dup = inr[inr.duplicated(subset=key + NUM, keep=False) & (inr.groupby(key + NUM, dropna=False)["_src"].transform("nunique") > 1)]
                if len(dup):
                    fs.append(F("error", "ODPR-OVERLAP", "The same rows appear in more than one DPR file",
                                f"{len(dup)} rows, e.g. {names(sorted(set(dup['Office Name'].astype(str))), 4)}. They would be counted twice.", "DPR"))
            fs.append(F("info", "ODPR-COUNT", f"{inr['Office Name'].nunique()} offices, {len(inr):,} rows in the period", "", "DPR"))
    if frames:
        a = pd.concat(frames, ignore_index=True); inr = a[(a._Date >= pd.Timestamp(d_from)) & (a._Date <= pd.Timestamp(d_to))] if (d_from and d_to) else a
        pe = int(inr.Postman.isna().sum())
        if pe: fs.append(F("warning", "ODPR-POSTMAN", f"{pe} rows have no postman name and are left out", "", "DPR"))
    return frames, fs


REQ_DSS = ["Office Name", "Invoiced Date", "Postman Name", "PDMS Invoiced Count", "DSS Invoiced Count"]


def validate_dss(dss_paths, frames, d_from, d_to, day):
    """(DSS DataFrame | None, [Finding]). DSS is optional; its columns stay blank when it is not uploaded."""
    fs, parts = [], []
    dss_paths = [p for p in dss_paths if p]
    if not dss_paths:
        return None, [F("info", "ODPR-NODSS", "No DSS file uploaded", "The DSS Usage % columns stay blank.", "DSS")]
    for i, p in enumerate(dss_paths, 1):
        slot = f"DSS file {i}"
        try: d = _csv(p)
        except Exception as e: fs.append(F("error", "ODPRDSS-READ", f"{slot}: file could not be read", f"{type(e).__name__}: {e}", slot)); continue
        d.columns = [str(c).strip() for c in d.columns]
        miss = [c for c in REQ_DSS if c not in d.columns]
        if d.empty: fs.append(F("error", "ODPRDSS-EMPTY", f"{slot}: the file has no rows", "", slot)); continue
        if miss: fs.append(F("error", "ODPRDSS-SCHEMA", f"{slot}: expected columns are missing", f"Missing: {names(miss)}", slot)); continue
        d["_Date"] = pd.to_datetime(d["Invoiced Date"], format="%d-%m-%Y", errors="coerce")
        for c in ("PDMS Invoiced Count", "DSS Invoiced Count"): d[c] = pd.to_numeric(d[c], errors="coerce")
        d["_src"] = slot; parts.append(d)
        fs.append(F("pass", "ODPRDSS-SCHEMA", f"{slot}: columns are as expected", f"{len(d):,} rows.", slot))
    if not parts: return None, fs
    a = pd.concat(parts, ignore_index=True)
    if d_from and d_to:
        inr = a[(a._Date >= pd.Timestamp(d_from)) & (a._Date <= pd.Timestamp(d_to))]
        if inr.empty:
            fs.append(F("warning", "ODPRDSS-NOROWS", "No DSS rows fall inside the report period", "DSS Usage % will be blank.", "DSS"))
        else:
            if day and pd.Timestamp(day) not in set(inr._Date): fs.append(F("warning", "ODPRDSS-NODAY", f"No DSS rows for the single date {fmt_d(day)}", "That column will be blank.", "DSS"))
            over = int((inr["DSS Invoiced Count"] > inr["PDMS Invoiced Count"]).sum())
            if over: fs.append(F("warning", "ODPRDSS-GT", f"{over} DSS rows where DSS exceeds PDMS", "", "DSS"))
            if len(parts) > 1:
                key = [c for c in ("Office Name", "Invoiced Date", "Batch Name", "Beat Name", "Postman Name") if c in inr.columns]
                dup = inr[inr.duplicated(subset=key, keep=False) & (inr.groupby(key, dropna=False)["_src"].transform("nunique") > 1)]
                if len(dup): fs.append(F("error", "ODPRDSS-OVERLAP", "The same DSS rows appear in more than one file", f"{len(dup)} rows would be counted twice.", "DSS"))
            if frames:
                dpr = pd.concat(frames, ignore_index=True)
                o_dpr = {norm(x) for x in dpr["Office Name"].dropna()}; o_dss = {norm(x) for x in inr["Office Name"].dropna()}
                only_dpr = sorted({str(x) for x in dpr["Office Name"].dropna() if norm(x) not in o_dss})
                only_dss = sorted({str(x) for x in inr["Office Name"].dropna() if norm(x) not in o_dpr})
                if only_dpr: fs.append(F("info", "ODPRDSS-NOOFF", "Offices in the DPR with no DSS file", f"{names(only_dpr, 8)}. Their DSS columns stay blank.", "DSS"))
                if only_dss: fs.append(F("info", "ODPRDSS-EXTRA", "Offices in the DSS with no DPR file", f"{names(only_dss, 8)}. They are not in the report.", "DSS"))
                pa = {(norm(o), _pn(p)) for o, p in zip(dpr["Office Name"], dpr["Postman"]) if pd.notna(o) and pd.notna(p)}
                ps = {(norm(o), _pn(p)) for o, p in zip(inr["Office Name"], inr["Postman Name"]) if pd.notna(o) and pd.notna(p)}
                a1 = sorted({p for o, p in pa - ps if o in o_dss}); b1 = sorted({p for o, p in ps - pa if o in o_dpr})
                if a1 or b1: fs.append(F("info", "ODPRDSS-NAMES", "Postman names differ between DPR and DSS",
                                          f"Only in DPR: {names(a1, 6) or '-'}. Only in DSS: {names(b1, 6) or '-'}. Each shows blank for the missing part.", "DSS"))
    return a, fs


def _r(a, b): return (a / b) if b else None
def _pn(s): return " ".join(str(s).split()).title()


def compute(frames, d_from, d_to, day, dss=None):
    """{office label: (postman rows P, total T)} - same measures as load_idc, grouped by office then postman."""
    a = pd.concat(frames, ignore_index=True)
    a = a[a._Date.notna() & a["Office Name"].notna() & (a._Date >= pd.Timestamp(d_from)) & (a._Date <= pd.Timestamp(d_to))].copy()
    for c in NUM: a[c] = a[c].fillna(0)
    a["IsParcel"] = a.Product.astype(str).str.contains("parcel", case=False)
    a["Person"] = a["Postman"].map(_pn) if "Postman" in a.columns else "(no postman)"
    a = a[a.Person.str.lower().ne("nan")]
    day = pd.Timestamp(day); out = {}
    def agg(g):
        gd = g[g._Date == day]; gp = g[g.IsParcel]
        return dict(inv=g.Invoiced.sum(), del_all=_r(g.Invoiced.sum() - g.Deposited.sum(), g.Invoiced.sum()),
                    del_day=_r(gd.Invoiced.sum() - gd.Deposited.sum(), gd.Invoiced.sum()), pinv=gp.Invoiced.sum(),
                    pdel=_r(gp.Invoiced.sum() - gp.Deposited.sum(), gp.Invoiced.sum()), rts=_r(g.Returned.sum(), g.Invoiced.sum()),
                    red=_r(g.Redirected.sum(), g.Invoiced.sum()))
    a["k"] = a["Office Name"].map(norm)
    S = None
    if dss is not None:
        S = dss[dss._Date.notna() & dss["Office Name"].notna() & (dss._Date >= pd.Timestamp(d_from)) & (dss._Date <= pd.Timestamp(d_to))].copy()
        S["k"] = S["Office Name"].map(norm); S["Person"] = S["Postman Name"].map(_pn)
        S["pd"] = S["PDMS Invoiced Count"].fillna(0); S["ds"] = S["DSS Invoiced Count"].fillna(0)
    def dssm(x):
        if x is None or x.empty: return dict(dss=None, dss_day=None)
        xd = x[x._Date == day]
        return dict(dss=_r(x.ds.sum(), x.pd.sum()), dss_day=_r(xd.ds.sum(), xd.pd.sum()))
    for k, g in a.groupby("k", sort=True):
        label = " ".join(str(g["Office Name"].iloc[0]).split()); so = S[S.k == k] if S is not None else None
        P = [dict(Person=p, **agg(x), **dssm(so[so.Person == p] if so is not None else None)) for p, x in g.groupby("Person")]
        P.sort(key=lambda r: (9 if r["del_all"] is None else r["del_all"], -r["inv"]))
        out[label] = (P, dict(**agg(g), **dssm(so)))
    return out


def _fontc(cell, color=None, bold=None):
    f = cell.font
    cell.font = Font(name=f.name, size=f.sz, bold=f.b if bold is None else bold, italic=f.i, underline=f.u,
                     color=color or (f.color.rgb if f.color and isinstance(f.color.rgb, str) else None))


def _sheet_name(label, used):
    base = re.sub(r"[\\/*?:\[\]]", " ", label).strip()[:31] or "Office"; n, i = base, 2
    while n.lower() in used: n = f"{base[:27]} {i}"; i += 1
    used.add(n.lower()); return n


def _office_sheet(cx, label, P, T, sheet_name):
    """The IDC Report sheet, cell for cell, with the office name in place of 'IDC Karad HO'. DSS columns are blank unless a DSS file is given."""
    name = "IDC Report"; t = cx.wb[name]; ws = init_sheet(cx, name); ws.title = sheet_name
    clone_rows(cx, name, 1, 5, ws, 1)
    ws["A1"].value = str(ws["A1"].value).replace("IDC Karad HO", label)
    n = len(P); r = 6
    for i, p in enumerate(P):
        src = 6 if i == 0 else (30 if i == n - 1 else 7)
        put_row(cx, ws, name, src, r, [i + 1, p["Person"], p["del_all"], p["del_day"], p["pinv"], p["pdel"], p["dss"], p["dss_day"], p["rts"], p["red"]], 1); r += 1
    last = r - 1; trow = r
    put_row(cx, ws, name, 31, r, [f"{label} Total", None, T["del_all"], T["del_day"], T["pinv"], T["pdel"], T["dss"], T["dss_day"], T["rts"], T["red"]], 1)
    def sc3(col):
        v = [num(ws.cell(rr, col).value) for rr in range(6, last + 1)]; v = [x for x in v if x is not None]
        if not v: return
        mn, md, mx = min(v), float(np.median(v)), max(v)
        for rr in range(6, last + 1):
            x = num(ws.cell(rr, col).value)
            if x is None: continue
            c = _mix("F8696B", "FFEB84", (x - mn) / (md - mn) if md > mn else 1) if x <= md else _mix("FFEB84", "63BE7B", (x - md) / (mx - md) if mx > md else 1)
            ws.cell(rr, col).fill = PatternFill("solid", fgColor=c, bgColor=c)
    for c in (3, 4, 6): sc3(c)
    ws.conditional_formatting.add(f"E6:E{last}", DataBarRule(start_type="num", start_value=0, end_type="max", color="FFD966", showValue=True))
    for rr in range(6, trow):
        for c in (9, 10):
            x = num(ws.cell(rr, c).value)
            if x is not None and x > 0.05:
                ws.cell(rr, c).fill = PatternFill("solid", fgColor="FFC7CE", bgColor="FFC7CE"); _fontc(ws.cell(rr, c), "9C0006")
    for rr in range(6, trow + 1):
        g_ = num(ws.cell(rr, 7).value); h_ = num(ws.cell(rr, 8).value)
        if g_ is not None and round(g_, 4) < 1: _fontc(ws.cell(rr, 7), "C00000", True)
        if h_ is not None and round(h_, 4) < 1: _fontc(ws.cell(rr, 8), "C00000")
    for c in (3, 4, 6):
        x = num(ws.cell(trow, c).value)
        if x is not None and c != 5: _fontc(ws.cell(trow, c), "C00000" if round(x, 4) < 0.93 else ("B8860B" if round(x, 4) < 0.95 else "00803C"))
    for c in (9, 10):
        x = num(ws.cell(trow, c).value)
        if x is not None: _fontc(ws.cell(trow, c), "C00000" if round(x, 4) >= 0.05 else "00803C")
    sig = [rr for rr in range(32, t.max_row + 1) if any(t.cell(rr, c).value for c in range(1, 11))]
    clone_rows(cx, name, sig[0], sig[-1], ws, trow + (sig[0] - 31))
    return n


# ---------------------------------------------------------------- date-wise sheet (per postman)
def daily_blocks(frames, d_from, d_to):
    """{office label: {postman: DataFrame(date x 8 counts)}}; counts are as per the DPR export (invoice-date rows)."""
    a = pd.concat(frames, ignore_index=True)
    a = a[a._Date.notna() & a["Office Name"].notna() & (a._Date >= pd.Timestamp(d_from)) & (a._Date <= pd.Timestamp(d_to))].copy()
    for c in NUM: a[c] = a[c].fillna(0)
    a["Person"] = a["Postman"].map(_pn); a = a[a.Person.str.lower().ne("nan")]
    a["Kind"] = np.where(a.Product.astype(str).str.contains("parcel", case=False), "P", "D"); a["k"] = a["Office Name"].map(norm)
    out = {}
    for k, g in a.groupby("k", sort=True):
        label = " ".join(str(g["Office Name"].iloc[0]).split()); blocks = {}
        for person, x in g.groupby("Person"):
            t = x.groupby(["_Date", "Kind"])[NUM].sum().unstack("Kind", fill_value=0)
            rows = []
            for dte in sorted({i for i in t.index}):
                r = [dte]
                for kind in ("P", "D"):
                    r += [int(t.loc[dte, (c, kind)]) if (c, kind) in t.columns else 0 for c in ("Invoiced", "Deposited", "Redirected", "Returned")]
                rows.append(r)
            blocks[person] = pd.DataFrame(rows, columns=["Date"] + [f"{k_}{c}" for k_ in ("P", "D") for c in ("rec", "hold", "red", "ret")])
        out[label] = dict(sorted(blocks.items()))
    return out


_THIN = Border(*(Side(style="thin", color="BFBFBF"),) * 4)
_NAVY, _PEACH, _SUB = "1F3864", "FCE4D6", "D9E1F2"


def _cell(ws, r, c, v, bold=False, fill=None, color="000000", fmt=None, al="center", size=11):
    x = ws.cell(r, c, v); x.font = Font(name="Arial", size=size, bold=bold, color=color); x.border = _THIN
    x.alignment = Alignment(horizontal=al, vertical="center", wrap_text=True)
    if fill: x.fill = PatternFill("solid", fgColor=fill, bgColor=fill)
    if fmt: x.number_format = fmt
    return x


def _daily_sheet(cx, label, blocks, sheet_name):
    ws = cx.out.create_sheet(sheet_name); ws.sheet_view.showGridLines = False
    ncol = 9
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)
    ws["A1"] = f"{label} Date-wise Details ({cx.PL.replace('-', '- ', 1) if cx.d_from.month == cx.d_to.month else cx.PL})"
    ws["A1"].font = Font(name="Arial", size=14, bold=True, color="FFFFFF"); ws["A1"].fill = PatternFill("solid", fgColor=_NAVY)
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center"); ws.row_dimensions[1].height = 30
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ncol)
    ws["A2"] = "Counts are as per the DPR export, by invoice date. Received = Invoiced, On hold = Deposited."
    ws["A2"].font = Font(name="Arial", size=10, italic=True); ws["A2"].alignment = Alignment(horizontal="center")
    r = 4
    for person, df in blocks.items():
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ncol)
        _cell(ws, r, 1, person, True, _SUB, al="left", size=12); r += 1
        _cell(ws, r, 1, "Date", True, _NAVY, "FFFFFF"); ws.merge_cells(start_row=r, start_column=1, end_row=r + 1, end_column=1)
        for c0, t in ((2, "Parcels"), (6, "Documents")):
            _cell(ws, r, c0, t, True, _NAVY, "FFFFFF"); ws.merge_cells(start_row=r, start_column=c0, end_row=r, end_column=c0 + 3)
            for k, h in enumerate(("Received", "On hold", "Redirected", "Returned")): _cell(ws, r + 1, c0 + k, h, True, _NAVY, "FFFFFF")
        for rr in (r, r + 1):
            for c in range(1, ncol + 1): ws.cell(rr, c).fill = PatternFill("solid", fgColor=_NAVY, bgColor=_NAVY); ws.cell(rr, c).border = _THIN
        ws.row_dimensions[r + 1].height = 20; r += 2
        for row in df.itertuples(index=False):
            _cell(ws, r, 1, row[0].to_pydatetime(), fmt="DD-MM-YYYY")
            for k, v in enumerate(row[1:]): _cell(ws, r, 2 + k, int(v), fmt="#,##0;-#,##0;\\-")
            r += 1
        _cell(ws, r, 1, "Total", True, _PEACH)
        for k, col in enumerate(df.columns[1:]): _cell(ws, r, 2 + k, int(df[col].sum()), True, _PEACH, fmt="#,##0;-#,##0;\\-")
        r += 2
    for c, w in zip("ABCDEFGHI", (14, 11, 11, 11, 11, 11, 11, 11, 11)): ws.column_dimensions[c].width = w
    ws.page_setup.orientation = "portrait"; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
    from openpyxl.worksheet.properties import PageSetupProperties
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    return ws


def build(frames, d_from, d_to, day, report_date, out_path, template, dss=None):
    cx = Ctx(template, d_from, d_to, day, report_date, None, idc_date=report_date)
    data = compute(frames, d_from, d_to, day, dss); daily = daily_blocks(frames, d_from, d_to); used = set(); info = {}
    for label, (P, T) in data.items():
        info[label] = _office_sheet(cx, label, P, T, _sheet_name(label, used))
        _daily_sheet(cx, label, daily.get(label, {}), _sheet_name(label[:20].strip() + " - Datewise", used))
    cx.out.active = 0; cx.out.save(out_path)
    return info
