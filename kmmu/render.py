"""Template-driven, values-only renderer for the MMU Hub Daily Report."""
import io, re, copy, datetime as dt
import numpy as np, pandas as pd
import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.drawing.image import Image as XImage
from openpyxl.utils import get_column_letter as L
from .engine import SUBS

DEF_RULES = dict(d0_def=0.93, dss_def=0.99, cons_d0=0.90, cons_dss=0.95, cons_share=0.5, cons_days=3)
NAVY = "1F4E78"

# ------------------------------------------------------------------ helpers
def num(v):
    if v is None: return None
    if isinstance(v, (np.floating, float)):
        return None if (isinstance(v, float) and np.isnan(v)) or (isinstance(v, np.floating) and np.isnan(v)) else float(v)
    if isinstance(v, np.integer): return int(v)
    return v

def dev_digits(n):  # 93 -> ९३
    return str(int(round(n))).translate(str.maketrans("0123456789", "०१२३४५६७८९"))

def fy_label(d):
    y = d.year if d.month >= 4 else d.year - 1
    return f"{y % 100:02d}-{(y + 1) % 100:02d}"

class Ctx:
    def __init__(self, tpl_path, d_from, d_to, day, report_date, rules=None, idc_date=None):
        self.wb = openpyxl.load_workbook(tpl_path); self.wv = openpyxl.load_workbook(tpl_path, data_only=True)
        self.d_from, self.d_to, self.day, self.rd = pd.Timestamp(d_from), pd.Timestamp(d_to), pd.Timestamp(day), pd.Timestamp(report_date)
        self.idc_rd = pd.Timestamp(idc_date) if idc_date is not None else self.rd
        self.rules = {**DEF_RULES, **(rules or {})}
        f, t = self.d_from, self.d_to
        self.PL = f"{f:%d}-{t:%d %B}" if f.month == t.month else f"{f:%d %B}-{t:%d %B}"
        self.out = Workbook(); self.out.remove(self.out.active)
    def retext(self, s):
        if not isinstance(s, str): return s
        s = s.replace("01-26 November", self.PL).replace("01- 26 November", self.PL.replace("-", "- ", 1))
        s = re.sub(r"(No\. KRDDN/G/MMU/Reports/)\d\d-\d\d( dated )\d\d\.\d\d\.\d{4}", lambda m: f"{m.group(1)}{fy_label(self.rd)}{m.group(2)}{self.rd:%d.%m.%Y}", s)
        s = re.sub(r"(KRDDN/G/MMU/IDC/Delivery Performance/)\d\d\.\d\d\.\d{4}", lambda m: m.group(1) + f"{self.idc_rd:%d.%m.%Y}", s)
        return s
    def marathi(self, s):
        if not isinstance(s, str): return s
        r = self.rules
        s = s.replace("९३", dev_digits(r["d0_def"] * 100)).replace("९९", dev_digits(r["dss_def"] * 100))
        return s

def cp_style(a, b):
    if a.has_style:
        b.font = copy.copy(a.font); b.border = copy.copy(a.border); b.fill = copy.copy(a.fill)
        b.number_format = a.number_format; b.alignment = copy.copy(a.alignment); b.protection = copy.copy(a.protection)

def clone_rows(cx, name, src_r1, src_r2, dst, dst_r1, c1=1, c2=20, values=True):
    """copy rows (style, constants, cached text of formulas, merges, heights) from template sheet `name`."""
    ws, wv = cx.wb[name], cx.wv[name]
    for k, r in enumerate(range(src_r1, src_r2 + 1)):
        dr = dst_r1 + k
        h = ws.row_dimensions[r].height
        if h: dst.row_dimensions[dr].height = h
        for c in range(c1, c2 + 1):
            a = ws.cell(r, c); b = dst.cell(dr, c); cp_style(a, b)
            if values and a.value is not None:
                v = a.value
                if isinstance(v, (dt.datetime, dt.date)) and not isinstance(v, str): v = cx.day.to_pydatetime()  # typed-in header dates follow the single date
                if isinstance(v, str) and v.startswith("="):
                    v = wv.cell(r, c).value
                    if isinstance(v, (dt.datetime, dt.date)): v = cx.day.to_pydatetime()
                b.value = cx.marathi(cx.retext(v))
    for m in ws.merged_cells.ranges:
        if m.min_row >= src_r1 and m.max_row <= src_r2 and m.min_col >= c1 and m.max_col <= c2:
            dst.merge_cells(start_row=m.min_row - src_r1 + dst_r1, start_column=m.min_col, end_row=m.max_row - src_r1 + dst_r1, end_column=m.max_col)

def init_sheet(cx, name):
    t = cx.wb[name]; ws = cx.out.create_sheet(name)
    for k, d in t.column_dimensions.items():
        nd = ws.column_dimensions[k]; nd.width = d.width; nd.hidden = d.hidden; nd.min = d.min; nd.max = d.max
    ws.sheet_view.showGridLines = t.sheet_view.showGridLines
    ws.sheet_properties.tabColor = t.sheet_properties.tabColor
    ws.page_setup.orientation = t.page_setup.orientation
    if t.sheet_properties.pageSetUpPr is not None:
        ws.sheet_properties.pageSetUpPr = copy.copy(t.sheet_properties.pageSetUpPr); ws.page_setup.fitToWidth = t.page_setup.fitToWidth; ws.page_setup.fitToHeight = t.page_setup.fitToHeight
    for im in t._images:
        n = XImage(io.BytesIO(im._data())); n.anchor = copy.deepcopy(im.anchor); ws.add_image(n)
    return ws

# ------------------------------------------------------------------ colour baking (replaces conditional formatting)
def _hex(rgb): return tuple(int(rgb[i:i + 2], 16) for i in (0, 2, 4))
def _mix(a, b, t):
    A, B = _hex(a), _hex(b); return "".join(f"{int(round(A[i] + (B[i] - A[i]) * t)):02X}" for i in range(3))
BANDS = ["F8A5A5", "F9B7B7", "FAC9C9", "FCDBDB", "FDEDED"]

def bake(cell, v, top, bot, green=True):
    if not isinstance(v, (int, float)) or isinstance(v, bool): return
    step = (top - bot) / 5
    if v < bot:
        f = cell.font; cell.font = Font(name=f.name, size=f.sz, bold=True, underline="single", color="C00000")
        cell.fill = PatternFill("solid", fgColor="F8A5A5", bgColor="F8A5A5"); return
    if v < top:
        for k in range(5):
            if v < bot + step * (k + 1) - 1e-12:
                cell.fill = PatternFill("solid", fgColor=BANDS[k], bgColor=BANDS[k]); return
    if green and v >= top:
        t = min(1.0, (v - top) / (1 - top)) if top < 1 else 1.0
        c = _mix("FFEB84", "63BE7B", t); cell.fill = PatternFill("solid", fgColor=c, bgColor=c)

def bake_cols(ws, r1, r2, spec, rules):
    """spec: {col: kind}; kinds d0, dss, d0def, dssdef"""
    for r in range(r1, r2 + 1):
        for c, kind in spec.items():
            cell = ws.cell(r, c); v = cell.value
            if kind == "d0": bake(cell, v, 0.93, 0.90)
            elif kind == "dss": bake(cell, v, 0.98, 0.95)
            elif kind == "d0def": bake(cell, v, rules["d0_def"], 0.90, green=False)
            elif kind == "dssdef": bake(cell, v, rules["dss_def"], 0.95, green=False)

# ------------------------------------------------------------------ template table discovery
def find_tables(ws, hdr_text="Sr. No", col=2):
    out = []
    for r in range(1, ws.max_row + 1):
        if ws.cell(r, col).value == hdr_text:
            d = r + 2; e = d
            while ws.cell(e, col).value not in (None, ""): e += 1
            data_end = e - 1
            total = e if (ws.cell(e, col + 1).value not in (None, "") and ws.cell(e, col).value in (None, "")) else None
            out.append(dict(h1=r, d1=d, dn=data_end, total=total, end=total or data_end))
    return out

def proto_rows(tb, ws):
    d1, dn = tb["d1"], tb["dn"]
    first = d1; last = dn; mid = d1 + 1 if dn - d1 >= 2 else (d1 if dn == d1 else d1)
    if dn - d1 >= 2: mid = d1 + 1
    return first, mid, last

def put_row(cx, ws, tpl_name, tpl_r, dst_r, vals, c1, ids=None, id_col=14):
    clone_rows(cx, tpl_name, tpl_r, tpl_r, ws, dst_r, c1=1, c2=20, values=False)
    from openpyxl.cell.cell import MergedCell
    for k, v in enumerate(vals):
        cell = ws.cell(dst_r, c1 + k)
        if not isinstance(cell, MergedCell): cell.value = num(v)
    if ids is not None: ws.cell(dst_r, id_col).value = int(ids)

def render_block(cx, ws, name, tb, top_rows, dst_r, rows, total=None, id_col=14, c1=2, protos=None, bottom_fix=True):
    """Clone the header block above table `tb`, then write `rows` (each: (values list from column c1, id)) with first/mid/last style protos.
    returns (first_data_row, last_data_row, total_row, next_free_row)."""
    t = cx.wb[name]
    top_start = tb["h1"] - top_rows
    clone_rows(cx, name, top_start, tb["d1"] - 1, ws, dst_r)
    r = dst_r + (tb["d1"] - top_start); first_row = r
    pf, pm, pl = protos or proto_rows(tb, t)
    n = len(rows)
    for i, (vals, idv) in enumerate(rows):
        src = pf if i == 0 else (pl if i == n - 1 else pm)
        put_row(cx, ws, name, src, r, vals, c1, idv, id_col)
        if n == 1 and bottom_fix:  # keep last-row bottom border
            for c in range(1, 17):
                a = t.cell(pl, c); ws.cell(r, c).border = Border(left=ws.cell(r, c).border.left, right=ws.cell(r, c).border.right, top=ws.cell(r, c).border.top, bottom=copy.copy(a.border.bottom))
        r += 1
    last_row = r - 1; trow = None
    if total is not None and tb["total"]:
        put_row(cx, ws, name, tb["total"], r, total[0], c1, None, id_col); trow = r; r += 1
    return first_row, last_row, trow, r

def copy_tail(cx, ws, name, tb_last, end_row, tail_from=None):
    """clone signature rows that follow the last table in the template to follow `end_row` in the output with the same gap."""
    t = cx.wb[name]
    rows = [r for r in range(tb_last["end"] + 1, t.max_row + 1) if any(t.cell(r, c).value not in (None, "") for c in range(1, 17))]
    if not rows: return
    gap = rows[0] - tb_last["end"]
    clone_rows(cx, name, rows[0], rows[-1], ws, end_row - 1 + gap)
