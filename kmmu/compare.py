"""MMU Comparative Report: month A vs month B. Values only, no formulas."""
import os, copy, datetime as _dt
import numpy as np, pandas as pd
from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.properties import PageSetupProperties
from .engine import *
from .render import DEF_RULES, NAVY, num, bake, fy_label

HERE = os.path.dirname(os.path.abspath(__file__))
LOGO = os.path.join(HERE, "logo.png")
THIN = Side(style="thin", color="808080"); MED = Side(style="medium", color="000000")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HF = PatternFill("solid", fgColor=NAVY, bgColor=NAVY)
HFONT = Font(name="Arial", size=12, bold=True, color="FFFFFF")
BLK = PatternFill("solid", fgColor="D9E1F2", bgColor="D9E1F2")
GOOD = ("C6EFCE", "006100"); BAD = ("FFC7CE", "9C0006")
F_PP = '"▲ +"0.0" pp";"▼ -"0.0" pp";"– "0.0" pp"'
F_PC = '"▲ +"0.0"%";"▼ -"0.0"%";"– "0.0"%"'
SZ = 12

def AR(sz=SZ, b=False, c="000000"): return Font(name="Arial", size=sz, bold=b, color=c)

# ------------------------------------------------------------------ month computation
def month_metrics(M, files, d_from, d_to):
    dtr = load_dtr(files["dtr"], d_from, d_to)
    dss = load_dss(files["dss"], d_from, d_to); cod = load_cod(files["cod"])
    mt = Metrics(M, dtr, dss, dss, load_lb(files["lb"]), cod, cod, d_to)
    mt.cod_missing = not files.get("cod")
    return mt, None, None

def agg2(m, ids):
    a = m.agg(ids)
    if getattr(m, "cod_missing", False): a["COD_T"] = None
    for k in "PD":
        R_ = a[f"{k}TY_R"]
        a[f"{k}TY_rts"] = (a[f"{k}TY_Ret"] / R_) if R_ else None
        a[f"{k}TY_redr"] = (a[f"{k}TY_Red"] / R_) if R_ else None
    return a

def delta(a, b, kind):
    a, b = num(a), num(b)
    if a is None or b is None: return None
    if kind == "pct": d = (b - a) * 100
    else:
        if not a: return None
        d = (b - a) / a * 100
    return 0.0 if abs(d) < 0.05 else d

# ------------------------------------------------------------------ styling helpers
def style_delta(cell, kind, lower_better=False, neutral=False):
    v = cell.value
    cell.number_format = F_PP if kind == "pct" else F_PC
    if v is None or v == 0 or neutral: return
    good = (v < 0) if lower_better else (v > 0)
    fill, col = GOOD if good else BAD
    cell.fill = PatternFill("solid", fgColor=fill, bgColor=fill); cell.font = AR(SZ, True, col)

def edge(ws, r1, r2, c1, c2, top=False, bottom=False, left=False, right=False):
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            x = ws.cell(r, c); b = x.border
            x.border = Border(left=MED if (left and c == c1) else copy.copy(b.left), right=MED if (right and c == c2) else copy.copy(b.right),
                              top=MED if (top and r == r1) else copy.copy(b.top), bottom=MED if (bottom and r == r2) else copy.copy(b.bottom))

def box(ws, r1, r2, c1, c2): edge(ws, r1, r2, c1, c2, True, True, True, True)

def frame(ws, H1, last, spans):
    """thick box round every column group, plus a thick line under the header"""
    for c1, c2 in spans: box(ws, H1, last, c1, c2)
    edge(ws, H1, H1 + 1, spans[0][0], spans[-1][1], bottom=True)

def header(ws, heads, H1):
    H2 = H1 + 1; c = 1; spans = []
    for lab, subs in heads:
        if subs is None:
            ws.cell(H1, c, lab); ws.merge_cells(start_row=H1, start_column=c, end_row=H2, end_column=c); span = [c]; c += 1
        else:
            ws.cell(H1, c, lab); ws.merge_cells(start_row=H1, start_column=c, end_row=H1, end_column=c + len(subs) - 1)
            for k, s in enumerate(subs): ws.cell(H2, c + k, s)
            span = list(range(c, c + len(subs))); c += len(subs)
        spans.append((span[0], span[-1]))
        for cc in span:
            for rr in (H1, H2):
                x = ws.cell(rr, cc); x.font = HFONT; x.fill = HF; x.border = BOX
                x.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[H1].height = 22; ws.row_dimensions[H2].height = 32
    return H2, spans

def put(ws, r, c, v, fmt=None, bold=False, left=False):
    x = ws.cell(r, c, num(v)); x.font = AR(SZ, bold); x.border = BOX
    x.alignment = Alignment(horizontal="left" if left else "center", vertical="center", wrap_text=left)
    if fmt: x.number_format = fmt
    return x

def shade(ws, r, nc):
    for c in range(1, nc + 1):
        x = ws.cell(r, c)
        if x.fill.fill_type is None: x.fill = BLK

def widths(ws, ws_):
    for k, w in enumerate(ws_, 1): ws.column_dimensions[L(k)].width = w

class Doc:
    """Daily-report style header (logo, title, letter number) and signature block."""
    def __init__(self, ttl, rdate):
        self.ttl = ttl; self.rdate = pd.Timestamp(rdate)
        self.letter = f"No. KRDDN/G/MMU/Reports/{fy_label(self.rdate)} dated {self.rdate:%d.%m.%Y}"

    def head(self, ws, ncols, ttl=None, logo=False):
        ws.sheet_view.showGridLines = False
        start = (4 if ncols >= 8 else 2) if logo else 1
        x = ws.cell(2, start, ttl or self.ttl); x.font = AR(14, True); x.alignment = Alignment(horizontal="center", vertical="center")
        ws.merge_cells(start_row=2, start_column=start, end_row=2, end_column=ncols); ws.row_dimensions[2].height = 22
        y = ws.cell(4, ncols, self.letter); y.font = AR(SZ); y.alignment = Alignment(horizontal="right")
        if logo and os.path.exists(LOGO):
            im = XLImage(LOGO); im.width, im.height = 150, 97; ws.add_image(im, "A1")

    def sign(self, ws, last_row, ncols):
        c = max(1, int(ncols * 0.55))
        for k, t in enumerate(["डाक अधीक्षक, कराड डाक विभाग/", "Superintendent of Posts, Karad Division", "कराड- 415110/ Karad -415110 ", "4J2 6T7M FJP"]):
            x = ws.cell(last_row + 3 + k, c, t); x.font = AR(SZ, True); x.alignment = Alignment(horizontal="left")

def finish(ws, H2, ncols, last, portrait=False):
    ws.page_setup.orientation = "portrait" if portrait else "landscape"; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.print_title_rows = f"{H2 - 1}:{H2}"

# ------------------------------------------------------------------ parameter lists
SUMMARY = [("PTY_R", "Parcels received", "cnt", False), ("PTY_d0", "Parcel D+0 %", "pct", False),
           ("PTY_rts", "Parcel RTS %", "pct", True), ("PTY_redr", "Parcel Redirected %", "pct", True),
           ("DTY_R", "Documents received", "cnt", False), ("DTY_d0", "Document D+0 %", "pct", False),
           ("DTY_rts", "Document RTS %", "pct", True), ("DTY_redr", "Document Redirected %", "pct", True),
           ("DSS_TY", "DSS usage %", "pct", False), ("LB_TY", "Letter Box clearance %", "pct", False),
           ("COD_T", "COD parcels", "cnt", False), ("COD_TY", "COD digital txn %", "pct", False)]
TM = {"HPO": "H.O", "SPO": "S.O", "BPO": "B.O"}
SUBI = {s: k for k, s in enumerate(SUBS)}

def band_rts(ws, r, cols):
    for c in cols:
        x = ws.cell(r, c); v = num(x.value)
        if v is None: continue
        if v > 0.1: x.font = AR(SZ, True, "C00000"); x.font = Font(name="Arial", size=SZ, bold=True, underline="single", color="C00000"); x.fill = PatternFill("solid", fgColor="F8A5A5", bgColor="F8A5A5")
        elif v >= 0.05: x.font = AR(SZ, False, "C00000"); x.fill = PatternFill("solid", fgColor="FCE4E4", bgColor="FCE4E4")

def idc_comparison_sheet(wb, doc, la, lb_, yr, PA, PB, TA, TB, logo=False):
    ws = wb.create_sheet("IDC Comparison"); NC = 4 + 15; H1 = 7 if logo else 6
    doc.head(ws, NC, f"IDC Karad HO – postman-wise comparison – {la} vs {lb_} {yr}", logo=logo)
    ws.cell(H1 - 1, 1, "Delivery % = (invoiced − deposited) ÷ invoiced. RTS % = returned ÷ invoiced; Redirected % = redirected ÷ invoiced (lower is better for both).").font = AR(10, False, "595959")
    mets = [("del_all", "Delivery %", False), ("pdel", "Parcel Delivery %", False), ("dss", "DSS usage %", False), ("rts", "RTS %", True), ("red", "Redirected %", True)]
    heads = [("Sr No", None), ("Postman", None), ("Invoiced", [la, lb_])] + [(lab, [la, lb_, "Change"]) for _, lab, _ in mets]
    H2, spans = header(ws, heads, H1); r = H2 + 1
    Pm = PA.merge(PB, on="Person", how="outer", suffixes=("_a", "_b")); Pm["k"] = Pm.del_all_b.fillna(9); Pm = Pm.sort_values(["k", "Person"], kind="mergesort")
    def idc_row(r, n_, name, g, bold=False):
        put(ws, r, 1, n_ if n_ else None, bold=bold); put(ws, r, 2, name, left=True, bold=True)
        put(ws, r, 3, g("inv", 0), "#,##0", bold); put(ws, r, 4, g("inv", 1), "#,##0", bold)
        for k, (key, lab, lowb) in enumerate(mets):
            c0 = 5 + k * 3; a, b = g(key, 0), g(key, 1)
            put(ws, r, c0, a, "0.0%", bold); put(ws, r, c0 + 1, b, "0.0%", bold)
            d = put(ws, r, c0 + 2, delta(a, b, "pct")); style_delta(d, "pct", lowb)
        ws.row_dimensions[r].height = 18
    for n_, row in enumerate(Pm.itertuples(index=False), 1):
        rd = row._asdict(); idc_row(r, n_, rd["Person"], lambda key, j: num(rd.get(f"{key}_{'ab'[j]}"))); r += 1
    tot = lambda T, P_: dict(inv=P_.inv.sum(), **{k: T[k] for k in ("del_all", "pdel", "dss", "rts", "red")})
    ta, tb = tot(TA, PA), tot(TB, PB)
    idc_row(r, None, "IDC Karad HO Total", lambda key, j: num((ta, tb)[j][key]), True)
    shade(ws, r, NC)
    frame(ws, H1, r, [(1, 1), (2, 2)] + spans[2:]); edge(ws, r, r, 1, NC, top=True)
    widths(ws, [8, 30, 11, 11] + [11, 11, 15] * 5); ws.freeze_panes = f"C{H2 + 1}"
    doc.sign(ws, r, NC); finish(ws, H2, NC, r); return len(Pm)


def build_idc_comparison(files_a, files_b, d_a, d_b, out_path, report_date=None):
    """Standalone IDC comparison workbook (one sheet). files_*: dict(idc_dpr=[paths], idc_dss=path)."""
    rdate = pd.Timestamp(report_date) if report_date else pd.Timestamp(_dt.date.today())
    PA, TA = load_idc(files_a["idc_dpr"], files_a["idc_dss"], d_a[0], d_a[1], d_a[1])
    PB, TB = load_idc(files_b["idc_dpr"], files_b["idc_dss"], d_b[0], d_b[1], d_b[1])
    la, lb_, yr = period_labels(d_a, d_b)
    doc = Doc(f"IDC Comparison – {la} vs {lb_} {yr}", rdate)
    wb = Workbook(); wb.remove(wb.active)
    n = idc_comparison_sheet(wb, doc, la, lb_, yr, PA, PB, TA, TB, logo=True)
    wb.active = 0; wb.save(out_path)
    return dict(out=out_path, labels=(la, lb_), idc_rows=n)

def period_labels(d_a, d_b):
    la, lb_ = f"{pd.Timestamp(d_a[0]):%B}", f"{pd.Timestamp(d_b[0]):%B}"
    full = lambda d: pd.Timestamp(d[0]).day == 1 and pd.Timestamp(d[1]) == pd.Timestamp(d[1]) + pd.offsets.MonthEnd(0)
    if not (full(d_a) and full(d_b)):
        la = f"{pd.Timestamp(d_a[0]):%d}-{pd.Timestamp(d_a[1]):%d %B}"; lb_ = f"{pd.Timestamp(d_b[0]):%d}-{pd.Timestamp(d_b[1]):%d %B}"
    return la, lb_, f"{pd.Timestamp(d_b[1]):%Y}"

def build_comparison(files_a, files_b, d_a, d_b, master_path, out_path, report_date=None, rules=None, min_parcels=10, top_n=15):
    R = {**DEF_RULES, **(rules or {})}
    rdate = pd.Timestamp(report_date) if report_date else pd.Timestamp(_dt.date.today())
    M = load_master(master_path)
    mA, PA, TA = month_metrics(M, files_a, *d_a); mB, PB, TB = month_metrics(M, files_b, *d_b)
    la, lb_ = f"{pd.Timestamp(d_a[0]):%B}", f"{pd.Timestamp(d_b[0]):%B}"
    full = lambda d: pd.Timestamp(d[0]).day == 1 and pd.Timestamp(d[1]) == pd.Timestamp(d[1]) + pd.offsets.MonthEnd(0)
    if not (full(d_a) and full(d_b)):
        la = f"{pd.Timestamp(d_a[0]):%d}-{pd.Timestamp(d_a[1]):%d %B}"; lb_ = f"{pd.Timestamp(d_b[0]):%d}-{pd.Timestamp(d_b[1]):%d %B}"
    yr = f"{pd.Timestamp(d_b[1]):%Y}"
    ttl = f"MMU Comparative Report – {la} vs {lb_} {yr}"
    doc = Doc(ttl, rdate); info = {}
    wb = Workbook(); wb.remove(wb.active)
    aggA = {i: agg2(mA, [i]) for i in M.id}; aggB = {i: agg2(mB, [i]) for i in M.id}
    Mi = mA.Mi

    # ============================================================ 1 Comparison Summary
    ws = wb.create_sheet("Comparison Summary"); NC = 13
    doc.head(ws, NC, ttl, logo=True)
    groups = [("Karad Division", None)] + [(s, s) for s in SUBS]
    spans = [(1, 1)] + [(2 + k * 3, 4 + k * 3) for k in range(4)]
    r = 6
    blocks = [("All offices (SO, HO and BO)", None, True), ("Only SO & HO (excluding B.Os)", "SO", True), ("Only B.Os", "BO", False)]
    for blk, grp, with_lb in blocks:
        top = r
        for cc in range(1, NC + 1): ws.cell(r, cc).fill = BLK; ws.cell(r, cc).border = BOX
        x = ws.cell(r, 1, blk); x.font = AR(SZ + 0, True); x.alignment = Alignment(horizontal="centerContinuous")
        for cc in range(2, NC + 1): ws.cell(r, cc).alignment = Alignment(horizontal="centerContinuous")
        r += 1
        H2, _ = header(ws, [("Parameter", None)] + [(g, [la, lb_, "Change"]) for g, _ in groups], r); H1 = r; r = H2 + 1; first = r
        ag = {}
        for g, s in groups:
            ids = mA.ids(sub=s, group=grp); ag[g] = (agg2(mA, ids), agg2(mB, ids))
        for key, lab, kind, lowb in SUMMARY:
            if key == "LB_TY" and not with_lb: continue
            put(ws, r, 1, lab, left=True, bold=True)
            for gi, (g, s) in enumerate(groups):
                a, b = ag[g]; c0 = 2 + gi * 3; fmt = "0.0%" if kind == "pct" else "#,##0"
                put(ws, r, c0, a[key], fmt); put(ws, r, c0 + 1, b[key], fmt)
                d = put(ws, r, c0 + 2, delta(a[key], b[key], kind)); style_delta(d, kind, lowb, neutral=(kind == "cnt"))
            ws.row_dimensions[r].height = 18; r += 1
        frame(ws, H1, r - 1, spans); box(ws, top, r - 1, 1, NC)
        r += 2
    widths(ws, [28, 13, 13, 15, 13, 13, 15, 13, 13, 15, 13, 13, 15])
    doc.sign(ws, r - 2, NC); finish(ws, 8, NC, r)
    ws.freeze_panes = None

    # ============================================================ 2 SO-wise
    ws = wb.create_sheet("SO-wise Comparison"); NC = 18
    doc.head(ws, NC, f"SO-wise comparison (each SO with its B.Os) – {la} vs {lb_} {yr}", logo=True)
    sp = [("PTY_d0", "Parcel D+0 %"), ("DTY_d0", "Document D+0 %"), ("DSS_TY", "DSS usage %"), ("LB_TY", "Letter Box clearance %"), ("COD_TY", "COD digital txn %")]
    heads = [("Sr No", None), ("Sub Division", None), ("SO (with its B.Os)", None)] + [(lab, [la, lb_, "Change"]) for _, lab in sp]
    H1 = 6; H2, spans = header(ws, heads, H1); r = H2 + 1
    sos = M[M.Group == "SO"].copy(); sos["si"] = sos.Sub.map(SUBI).fillna(9); sos = sos.sort_values(["si", "name"], kind="mergesort")
    for n_, row in enumerate(sos.itertuples(), 1):
        ids = mA.ids(so=row.SO); a, b = agg2(mA, ids), agg2(mB, ids)
        put(ws, r, 1, n_); put(ws, r, 2, row.Sub, left=True); put(ws, r, 3, row.Label, left=True)
        for k, (key, lab) in enumerate(sp):
            c0 = 4 + k * 3; x1 = put(ws, r, c0, a[key], "0.0%"); x2 = put(ws, r, c0 + 1, b[key], "0.0%")
            kk = "d0" if key in ("PTY_d0", "DTY_d0") else ("dss" if key == "DSS_TY" else None)
            if kk:
                for x in (x1, x2): bake(x, x.value, 0.93 if kk == "d0" else 0.98, 0.90 if kk == "d0" else 0.95)
            d = put(ws, r, c0 + 2, delta(a[key], b[key], "pct")); style_delta(d, "pct")
        ws.row_dimensions[r].height = 18; r += 1
    frame(ws, H1, r - 1, spans)
    widths(ws, [8, 20, 32] + [13, 13, 15] * 5); ws.freeze_panes = f"D{H2 + 1}"; ws.auto_filter.ref = f"A{H2}:{L(NC)}{r - 1}"
    doc.sign(ws, r - 1, NC); finish(ws, H2, NC, r); info["so_rows"] = r - H2 - 1

    # ============================================================ 3 BO sheets, one per sub division
    bo_heads = lambda: [("Sr No", None), ("Parent SPO", None), ("Office Name", None), ("Parcels received", [la, lb_]), ("Parcel D+0 %", [la, lb_, "Change"]),
                        ("Documents received", [la, lb_]), ("Document D+0 %", [la, lb_, "Change"]), ("DSS usage %", [la, lb_, "Change"]),
                        ("COD parcels", [la, lb_]), ("COD digital txn %", [la, lb_, "Change"])]
    info["bo"] = {}
    for s in SUBS:
        ws = wb.create_sheet(f"BOs {s} Comparative"); NC = 3 + 2 + 3 + 2 + 3 + 3 + 2 + 3
        doc.head(ws, NC, f"Only BO {s} – office-wise comparison – {la} vs {lb_} {yr}")
        H1 = 6; H2, spans = header(ws, bo_heads(), H1); r = H2 + 1
        B = M[(M.Group == "BO") & (M.Sub == s)].sort_values(["SO", "name"], kind="mergesort")
        prev = None; groups_rows = []
        def bo_row(r, n_, so, name, a, b, bold=False):
            put(ws, r, 1, n_, bold=bold); put(ws, r, 2, so, left=True, bold=bold); put(ws, r, 3, name, left=True, bold=bold)
            col = 4
            def duo(key):
                nonlocal col
                put(ws, r, col, (a[key] or None), "#,##0", bold); put(ws, r, col + 1, (b[key] or None), "#,##0", bold); col += 2
            def trio(key, bk=None):
                nonlocal col
                x1 = put(ws, r, col, a[key], "0.0%", bold); x2 = put(ws, r, col + 1, b[key], "0.0%", bold)
                if bk:
                    for x in (x1, x2): bake(x, x.value, 0.93 if bk == "d0" else 0.98, 0.90 if bk == "d0" else 0.95)
                d = put(ws, r, col + 2, delta(a[key], b[key], "pct")); style_delta(d, "pct"); col += 3
            duo("PTY_R"); trio("PTY_d0", "d0"); duo("DTY_R"); trio("DTY_d0", "d0"); trio("DSS_TY", "dss"); duo("COD_T"); trio("COD_TY")
            ws.row_dimensions[r].height = 18
        for n_, row in enumerate(B.itertuples(), 1):
            if prev is not None and row.SO != prev: groups_rows.append(r)
            prev = row.SO; bo_row(r, n_, row.SO, row.Label, aggA[row.id], aggB[row.id]); r += 1
        last = r - 1
        ids = list(B.id); ta, tb = agg2(mA, ids), agg2(mB, ids)
        bo_row(r, None, None, f"{s} – all B.Os", ta, tb, True)
        shade(ws, r, NC)
        frame(ws, H1, r, spans)
        for gr in groups_rows: edge(ws, gr, gr, 1, NC, top=True)
        edge(ws, r, r, 1, NC, top=True)
        wl = [8, 26, 32]
        for c1, c2 in spans[3:]: wl += [12, 12, 15][: c2 - c1 + 1]
        widths(ws, wl)
        ws.freeze_panes = f"D{H2 + 1}"; ws.auto_filter.ref = f"A{H2}:{L(NC)}{last}"
        doc.sign(ws, r, NC); finish(ws, H2, NC, r); info["bo"][s] = len(B)


    # ============================================================ 3b AO tables (one table per AO), per sub division + RTS sheet
    AO_MAIN = [("cnt", "PTY_R", "Parcels received", None), ("pct", "PTY_d0", "Parcel D+0 %", "d0"), ("pct", "DTY_d0", "Document D+0 %", "d0"),
               ("pct", "DSS_TY", "DSS usage %", "dss"), ("pct", "LB_TY", "Letter Box clearance %", None), ("pct", "COD_TY", "COD digital txn %", None)]
    AO_RTS = [("pct", "PTY_rts", "Parcel RTS %", "rts"), ("pct", "PTY_redr", "Parcel Redirected %", "rts"),
              ("pct", "DTY_rts", "Document RTS %", "rts"), ("pct", "DTY_redr", "Document Redirected %", "rts")]
    def ao_sheet(name, ttl_, subs_, specs):
        ws = wb.create_sheet(name)
        NC = 2 + sum(2 if k == "cnt" else 3 for k, *_ in specs); doc.head(ws, NC, ttl_)
        heads = [("Sr No", None), ("Office Name", None)] + [(lab, [la, lb_] if k == "cnt" else [la, lb_, "Change"]) for k, key, lab, bk in specs]
        r = 6; tables = 0; check = []
        for s_ in subs_:
            so_df = M[(M.Group == "SO") & (M.Sub == s_)]
            blocks = []
            for so in so_df.itertuples():
                ids = mA.ids(so=so.SO); tb = agg2(mB, ids)["PTY_d0"]; blocks.append((9 if tb is None or tb != tb else tb, so.Label, so, ids))
            for _, _, so, ids in sorted(blocks, key=lambda x: (x[0], x[1])):
                bos = M[(M.Group == "BO") & (M.SO == so.SO)].copy()
                bos["k"] = [(lambda v: 9 if v is None or v != v else v)(aggB[i]["PTY_d0"]) for i in bos.id]
                bos = bos.sort_values(["k", "name"], kind="mergesort")
                H1 = r; H2, spans = header(ws, heads, H1); r = H2 + 1; first = r
                def arow(r, n_, nm, a, b, bold=False, fill=False):
                    put(ws, r, 1, n_, bold=bold); put(ws, r, 2, nm, left=True, bold=bold); col = 3
                    for k, key, lab, bk in specs:
                        if k == "cnt":
                            put(ws, r, col, (a[key] or None), "#,##0", bold); put(ws, r, col + 1, (b[key] or None), "#,##0", bold); col += 2
                        else:
                            x1 = put(ws, r, col, a[key], "0.0%", bold); x2 = put(ws, r, col + 1, b[key], "0.0%", bold)
                            if bk in ("d0", "dss"):
                                for x in (x1, x2): bake(x, x.value, 0.93 if bk == "d0" else 0.98, 0.90 if bk == "d0" else 0.95)
                            if bk == "rts": band_rts(ws, r, (col, col + 1))
                            d = put(ws, r, col + 2, delta(a[key], b[key], "pct")); style_delta(d, "pct", bk == "rts"); col += 3
                    if fill: shade(ws, r, NC)
                    ws.row_dimensions[r].height = 18
                arow(r, "AO", so.Label, aggA[so.id], aggB[so.id], True, True); so_row = r; r += 1
                for n_, row in enumerate(bos.itertuples(), 1):
                    arow(r, n_, row.Label, aggA[row.id], aggB[row.id]); r += 1
                ta, tb2 = agg2(mA, ids), agg2(mB, ids)
                for d_ in (ta, tb2): d_["LB_TY"] = None
                arow(r, None, f"AO Total ({len(bos)} B.Os + S.O)", ta, tb2, True, True); tot = r; r += 1
                frame(ws, H1, tot, spans); box(ws, H1, tot, 1, NC); edge(ws, so_row, so_row, 1, NC, bottom=True); edge(ws, tot, tot, 1, NC, top=True)
                check.append((so.Label, len(bos), first, tot)); tables += 1; r += 2
        widths(ws, [8, 34] + sum(([12, 12] if k == "cnt" else [12, 12, 15] for k, *_ in specs), []))
        doc.sign(ws, r - 2, NC)
        ws.page_setup.orientation = "landscape"; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
        return tables
    info["ao"] = {}
    for s in SUBS:
        info["ao"][s] = ao_sheet(f"AO Tables - {s}", f"AO tables – {s} – {la} vs {lb_} {yr}", [s], AO_MAIN)
    info["ao_rts"] = ao_sheet("AO Tables - RTS & Redirected", f"AO tables – D0 RTS & Redirected – {la} vs {lb_} {yr}", SUBS, AO_RTS)

    # ============================================================ 4 RTS & Redirected
    ws = wb.create_sheet("RTS & Redirected Comparison"); NC = 3 + 12
    doc.head(ws, NC, f"D0 RTS & Redirected – SO-wise comparison (each SO with its B.Os) – {la} vs {lb_} {yr}")
    rp = [("PTY_rts", "Parcel RTS %"), ("PTY_redr", "Parcel Redirected %"), ("DTY_rts", "Document RTS %"), ("DTY_redr", "Document Redirected %")]
    heads = [("Sr No", None), ("Sub Division", None), ("SO (with its B.Os)", None)] + [(lab, [la, lb_, "Change"]) for _, lab in rp]
    H1 = 6; H2, spans = header(ws, heads, H1); r = H2 + 1
    def rts_row(r, n_, sub, name, a, b, bold=False):
        put(ws, r, 1, n_, bold=bold); put(ws, r, 2, sub, left=True, bold=bold); put(ws, r, 3, name, left=True, bold=bold)
        for k, (key, lab) in enumerate(rp):
            c0 = 4 + k * 3; put(ws, r, c0, a[key], "0.0%", bold); put(ws, r, c0 + 1, b[key], "0.0%", bold); band_rts(ws, r, (c0, c0 + 1))
            d = put(ws, r, c0 + 2, delta(a[key], b[key], "pct")); style_delta(d, "pct", True)
        ws.row_dimensions[r].height = 18
    allids = list(M.id)
    rts_row(r, None, None, "Karad Division – all offices", agg2(mA, allids), agg2(mB, allids), True)
    shade(ws, r, NC)
    r += 1
    for n_, row in enumerate(sos.itertuples(), 1):
        ids = mA.ids(so=row.SO); rts_row(r, n_, row.Sub, row.Label, agg2(mA, ids), agg2(mB, ids)); r += 1
    frame(ws, H1, r - 1, spans); edge(ws, H2 + 1, H2 + 1, 1, NC, bottom=True)
    widths(ws, [8, 20, 32] + [13, 13, 15] * 4); ws.freeze_panes = f"D{H2 + 1}"; ws.auto_filter.ref = f"A{H2}:{L(NC)}{r - 1}"
    doc.sign(ws, r - 1, NC); finish(ws, H2, NC, r)

    # ============================================================ per-office data used by movers / defaulters
    def dd(m, i, t):
        q = m.PF.loc[i]; R_, A_ = q[f"{t}TY_Rec"], q[f"{t}TY_Act"]; return A_ / R_ if R_ > 0 else None
    def dss(m, i):
        q = m.PF.loc[i]; return q.DSS_TY_DSS / q.DSS_TY_PDM if q.DSS_TY_PDM > 0 else None
    def flag(pv, dv, sv):
        if all(v is None for v in (pv, dv, sv)): return None
        return bool((pv is not None and pv < R["d0_def"]) or (dv is not None and dv < R["d0_def"]) or (sv is not None and sv < R["dss_def"]))
    rows = []
    for row in M.itertuples():
        i = row.id; a = (dd(mA, i, "P"), dd(mA, i, "D"), dss(mA, i)); b = (dd(mB, i, "P"), dd(mB, i, "D"), dss(mB, i))
        rows.append((i, row, a, b, flag(*a), flag(*b)))

    # ============================================================ 5 Defaulter Movement
    nodata = [x for x in rows if x[4] is None or x[5] is None]
    cats = [("Became defaulter in " + lb_, [x for x in rows if x[4] is False and x[5] is True], "FFC7CE"),
            ("Defaulter in both months", [x for x in rows if x[4] is True and x[5] is True], "FFE699"),
            ("Cleared – defaulter in " + la + " only", [x for x in rows if x[4] is True and x[5] is False], "C6EFCE"),
            ("No data in one month (not classified)", nodata, "D9D9D9")]
    ws = wb.create_sheet("Defaulter Movement"); NC = 12
    doc.head(ws, NC, f"Defaulter movement – {la} to {lb_} {yr}")
    note = (f"Defaulter = Parcel D+0 % or Document D+0 % below {R['d0_def']*100:.0f} %, or DSS usage below {R['dss_def']*100:.0f} % (daily-report rule, applied to every office). "
            f"{len(nodata)} offices have no data in one of the two months and are not classified.")
    ws.cell(5, 1, note).font = AR(10, False, "595959")
    heads = [("Movement", None), ("Sr No", None), ("Sub Division", None), ("Parent SPO", None), ("Office Name", None), ("Office Type", None),
             ("Parcel D+0 %", [la, lb_]), ("Document D+0 %", [la, lb_]), ("DSS usage %", [la, lb_])]
    H1 = 6; H2, spans = header(ws, heads, H1); r = H2 + 1; cnt = {}; catrows = []
    for cat, items, fc in cats:
        items = sorted(items, key=lambda x: (x[3][0] if x[3][0] is not None else 9, x[1].name)); r0 = r
        for n_, (i, row, a, b, fa, fb) in enumerate(items, 1):
            vals = [cat, n_, row.Sub, row.SO, row.Label, TM.get(row.OType, row.OType), a[0], b[0], a[1], b[1], a[2], b[2]]
            for k, v in enumerate(vals, 1):
                x = put(ws, r, k, v, "0.0%" if k >= 7 else None, left=k in (1, 3, 4, 5))
                if k == 1: x.fill = PatternFill("solid", fgColor=fc, bgColor=fc)
            for k, kk in ((7, "d0"), (8, "d0"), (9, "d0"), (10, "d0"), (11, "dss"), (12, "dss")):
                x = ws.cell(r, k); bake(x, x.value, 0.93 if kk == "d0" else 0.98, 0.90 if kk == "d0" else 0.95)
            ws.row_dimensions[r].height = 18; r += 1
        if items: catrows.append((r0, r - 1))
        cnt[cat] = len(items)
    frame(ws, H1, r - 1, spans)
    for r0, r1 in catrows: box(ws, r0, r1, 1, NC)
    widths(ws, [34, 8, 20, 26, 32, 10] + [11] * 6); ws.freeze_panes = f"F{H2 + 1}"; ws.auto_filter.ref = f"A{H2}:L{r - 1}"
    doc.sign(ws, r - 1, NC); finish(ws, H2, NC, r); info["movement"] = cnt

    # ============================================================ 6 / 7 Movers (parcel, document)
    def movers(name, t, word):
        ws = wb.create_sheet(name); NC = 9
        ws.sheet_view.showGridLines = False
        doc.head(ws, NC, f"{word} D+0 % – movers and consistent performers – {la} vs {lb_} {yr}")
        ws.cell(5, 1, f"Offices with at least {min_parcels} {word.lower()}s received in both months. Improvers and decliners: top {top_n} by change in percentage points. "
                      f"Consistently good = {R['d0_def']*100:.0f} % or more in both months; consistently poor = below {R['cons_d0']*100:.0f} % in both months (every qualifying office, ranked by the two-month D+0 %).").font = AR(10, False, "595959")
        elig = []
        for i, row, a, b, fa, fb in rows:
            ra, rb = mA.PF.loc[i, f"{t}TY_Rec"], mB.PF.loc[i, f"{t}TY_Rec"]; pa, pb = (a[0], b[0]) if t == "P" else (a[1], b[1])
            if ra >= min_parcels and rb >= min_parcels and pa is not None and pb is not None:
                comb = (mA.PF.loc[i, f"{t}TY_Act"] + mB.PF.loc[i, f"{t}TY_Act"]) / (ra + rb)
                elig.append((i, row, ra, rb, pa, pb, (pb - pa) * 100, comb))
        heads = [("Sr No", None), ("Sub Division", None), ("Parent SPO", None), ("Office Name", None), (f"{word}s received", [la, lb_]),
                 (f"{word} D+0 %", [la, lb_]), ("Change", None)]
        tabs = [(f"Top {top_n} improvers", sorted(elig, key=lambda x: -x[6])[:top_n]),
                (f"Top {top_n} decliners", sorted(elig, key=lambda x: x[6])[:top_n]),
                (f"Consistently good – {R['d0_def']*100:.0f} % or more in both months", sorted([x for x in elig if x[4] >= R["d0_def"] and x[5] >= R["d0_def"]], key=lambda x: (-x[7], -x[3]))),
                (f"Consistently poor – below {R['cons_d0']*100:.0f} % in both months", sorted([x for x in elig if x[4] < R["cons_d0"] and x[5] < R["cons_d0"]], key=lambda x: (x[7], -x[3])))]
        r = 7; cn = []
        for lab, items in tabs:
            c = ws.cell(r, 1, f"{lab} – {len(items)} offices" if lab.startswith("Cons") else lab); c.font = AR(13, True); r += 1
            H1 = r; H2, spans = header(ws, heads, H1); r = H2 + 1; r0 = r
            if not items:
                put(ws, r, 1, None); ws.cell(r, 2, "No office qualifies").font = AR(SZ, False, "595959"); r += 1
            for n_, (i, row, ra, rb, da, db, ch, comb) in enumerate(items, 1):
                put(ws, r, 1, n_); put(ws, r, 2, row.Sub, left=True); put(ws, r, 3, row.SO, left=True); put(ws, r, 4, row.Label, left=True, bold=True)
                put(ws, r, 5, ra, "#,##0"); put(ws, r, 6, rb, "#,##0"); x1 = put(ws, r, 7, da, "0.0%"); x2 = put(ws, r, 8, db, "0.0%")
                for x in (x1, x2): bake(x, x.value, 0.93, 0.90)
                d = put(ws, r, 9, 0.0 if abs(ch) < 0.05 else ch); style_delta(d, "pct"); ws.row_dimensions[r].height = 18; r += 1
            frame(ws, H1, r - 1, spans); cn.append(len(items)); r += 2
        widths(ws, [8, 20, 26, 32, 12, 12, 12, 12, 15]); doc.sign(ws, r - 2, NC)
        ws.page_setup.orientation = "landscape"; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
        return len(elig), cn
    info["parcel_movers"] = movers("Parcel Movers", "P", "Parcel"); info["doc_movers"] = movers("Document Movers", "D", "Document")

    # ============================================================ 9 Raw data (plain, no letter/signature)
    ws = wb.create_sheet("Raw Data - All Offices"); ws.sheet_view.showGridLines = False
    ws["A1"].value = f"MMU Raw Data – all offices – {la} vs {lb_} {yr}"; ws["A1"].font = AR(14, True)
    ws["A2"].value = ("D+0 % = (D0 delivered + D0 returned + D0 redirected) ÷ articles received. DSS Usage % = DSS ÷ PDM articles. COD Digital Txn % = digital COD transactions ÷ COD parcels. "
                      f"Change is in percentage points ({lb_} minus {la}). Blank = no data for that office in that month.")
    ws["A2"].font = AR(10, False, "595959")
    heads = [("Office Type", None), ("Sr No", None), ("Sub Division", None), ("Parent SPO", None), ("Office Name", None),
             ("Parcels Received", [la, lb_]), ("Parcel D+0 %", [la, lb_, "Change"]), ("Parcel RTS %", [la, lb_, "Change"]), ("Parcel Redirected %", [la, lb_, "Change"]),
             ("Documents Received", [la, lb_]), ("Documents D+0 %", [la, lb_, "Change"]), ("Document RTS %", [la, lb_, "Change"]), ("Document Redirected %", [la, lb_, "Change"]),
             ("DSS Usage %", [la, lb_, "Change"]), ("COD Parcels", [la, lb_]), ("COD Digital Txn %", [la, lb_, "Change"]), ("Office ID", None)]
    H1 = 4; H2, spans = header(ws, heads, H1); r = H2 + 1
    M2 = M.copy(); M2["so_first"] = (M2.Group != "SO").astype(int); M2["sub_i"] = M2.Sub.map(SUBI).fillna(9)
    M2 = M2.sort_values(["sub_i", "SO", "so_first", "name"], kind="mergesort"); prev = None; subrows = []
    for n_, row in enumerate(M2.itertuples(), 1):
        i = row.id; a, b = aggA[i], aggB[i]
        if prev is not None and row.Sub != prev: subrows.append(r)
        prev = row.Sub; col = 1
        for v in (TM.get(row.OType, row.OType), n_, row.Sub, row.SO, row.Label):
            put(ws, r, col, v, left=col in (3, 4, 5), bold=(col == 5 and row.Group == "SO")); col += 1
        cc = [col]
        def trio(key, bk=None, low=False):
            c = cc[0]; x1 = put(ws, r, c, a[key], "0.0%"); x2 = put(ws, r, c + 1, b[key], "0.0%")
            if bk:
                for x in (x1, x2): bake(x, x.value, 0.93 if bk == "d0" else 0.98, 0.90 if bk == "d0" else 0.95)
            d = put(ws, r, c + 2, delta(a[key], b[key], "pct")); style_delta(d, "pct", low); cc[0] += 3
        def duo(key):
            c = cc[0]; put(ws, r, c, (a[key] or None), "#,##0"); put(ws, r, c + 1, (b[key] or None), "#,##0"); cc[0] += 2
        duo("PTY_R"); trio("PTY_d0", "d0"); trio("PTY_rts", None, True); trio("PTY_redr", None, True)
        duo("DTY_R"); trio("DTY_d0", "d0"); trio("DTY_rts", None, True); trio("DTY_redr", None, True)
        trio("DSS_TY", "dss"); duo("COD_T"); trio("COD_TY"); put(ws, r, cc[0], int(i)); ws.row_dimensions[r].height = 18; r += 1
    NC = cc[0]; frame(ws, H1, r - 1, spans)
    for sr in subrows: edge(ws, sr, sr, 1, NC, top=True)
    wl = [11, 8, 20, 26, 32]
    for c1, c2 in spans[5:]: wl += [11, 11, 15][: c2 - c1 + 1] if c2 > c1 else [11]
    widths(ws, wl)
    ws.auto_filter.ref = f"A{H2}:{L(NC)}{r - 1}"; ws.freeze_panes = f"F{H2 + 1}"; finish(ws, H2, NC, r); info["raw_rows"] = r - H2 - 1

    order = ["Comparison Summary", "SO-wise Comparison"] + [f"BOs {s} Comparative" for s in SUBS] + [f"AO Tables - {s}" for s in SUBS] + ["RTS & Redirected Comparison", "AO Tables - RTS & Redirected", "Defaulter Movement", "Parcel Movers", "Document Movers", "Raw Data - All Offices"]
    wb._sheets = [wb[n] for n in order]; wb.active = 0
    wb.save(out_path); info["out"] = out_path; info["labels"] = (la, lb_)
    return info, (mA, mB, PA, PB, TA, TB)
