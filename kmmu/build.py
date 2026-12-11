import os, sys, math
from openpyxl.worksheet.properties import PageSetupProperties
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, Alignment
from .engine import *
from .render import *
from .render import _mix, _hex

def _fontc(cell, color=None, bold=None):
    f = cell.font; cell.font = Font(name=f.name, size=f.sz, bold=f.b if bold is None else bold, italic=f.i, underline=f.u, color=color or (f.color.rgb if f.color and isinstance(f.color.rgb, str) else None))

def _idc_sheet(cx, files, d_from, d_to, day, info):
    R = cx.rules
    P, T = load_idc(files["idc_dpr"], files["idc_dss"], d_from, d_to, day)
    name = "IDC Report"; t = cx.wb[name]; ws = init_sheet(cx, name)
    P = P.assign(k=P.del_all.fillna(9)).sort_values(["k", "inv"], ascending=[True, False], kind="mergesort").reset_index(drop=True)
    clone_rows(cx, name, 1, 5, ws, 1)
    n = len(P); r = 6
    for i, p in P.iterrows():
        src = 6 if i == 0 else (30 if i == n - 1 else 7)
        put_row(cx, ws, name, src, r, [i + 1, p.Person, p.del_all, p.del_day, p.pinv, p.pdel, p.dss, p.dss_day, p.rts, p.red], 1); r += 1
    last = r - 1; put_row(cx, ws, name, 31, r, ["IDC Karad HO Total", None, T["del_all"], T["del_day"], T["pinv"], T["pdel"], T["dss"], T["dss_day"], T["rts"], T["red"]], 1); trow = r
    def sc3(col):
        v = [num(ws.cell(rr, col).value) for rr in range(6, last + 1)]; v = [x for x in v if x is not None]
        if not v: return
        mn, md, mx = min(v), float(np.median(v)), max(v)
        for rr in range(6, last + 1):
            x = num(ws.cell(rr, col).value)
            if x is None: continue
            if x <= md: c = _mix("F8696B", "FFEB84", (x - mn) / (md - mn) if md > mn else 1)
            else: c = _mix("FFEB84", "63BE7B", (x - md) / (mx - md) if mx > md else 1)
            ws.cell(rr, col).fill = PatternFill("solid", fgColor=c, bgColor=c)
    for c in (3, 4, 6): sc3(c)
    from openpyxl.formatting.rule import DataBarRule
    ws.conditional_formatting.add(f"E6:E{last}", DataBarRule(start_type="num", start_value=0, end_type="max", color="FFD966", showValue=True))
    for rr in range(6, trow + 1):
        g = num(ws.cell(rr, 7).value); h = num(ws.cell(rr, 8).value)
        if g is not None and round(g, 4) < 1: _fontc(ws.cell(rr, 7), "C00000", True)
        if h is not None and round(h, 4) < 1: _fontc(ws.cell(rr, 8), "C00000")
        if rr < trow:
            for c in (9, 10):
                x = num(ws.cell(rr, c).value)
                if x is not None and x > 0.05:
                    ws.cell(rr, c).fill = PatternFill("solid", fgColor="FFC7CE", bgColor="FFC7CE"); _fontc(ws.cell(rr, c), "9C0006")
    for c in (3, 4, 5, 6):
        x = num(ws.cell(trow, c).value)
        if x is not None and c != 5: _fontc(ws.cell(trow, c), "C00000" if round(x, 4) < 0.93 else ("B8860B" if round(x, 4) < 0.95 else "00803C"))
    for c in (9, 10):
        x = num(ws.cell(trow, c).value)
        if x is not None: _fontc(ws.cell(trow, c), "C00000" if round(x, 4) >= 0.05 else "00803C")
    sig = [rr for rr in range(32, t.max_row + 1) if any(t.cell(rr, c).value for c in range(1, 11))]
    clone_rows(cx, name, sig[0], sig[-1], ws, trow + (sig[0] - 31))
    info["idc_persons"] = n

    return info

def build_idc_only(files, d_from, d_to, day, report_date, rules, tpl_path, out_path):
    """Standalone IDC Report workbook: just the IDC Report sheet, same layout as in the daily report."""
    cx = Ctx(tpl_path, d_from, d_to, day, report_date, rules, idc_date=report_date); info = {}
    _idc_sheet(cx, files, d_from, d_to, day, info)
    cx.out.active = 0; cx.out.save(out_path); info["out"] = out_path
    return info

def build_report(files, d_from, d_to, day, report_date, rules, tpl_path, out_path, log=print, idc_date=None):
    cx = Ctx(tpl_path, d_from, d_to, day, report_date, rules, idc_date=idc_date); R = cx.rules
    M = load_master(files["master"])
    dtr = load_dtr(files["dtr"], d_from, d_to)
    mt = Metrics(M, dtr, load_dss(files["dss_mtd"], d_from, d_to), load_dss(files["dss_day"], day, day), load_lb(files["lb"]), load_cod(files["cod_mtd"]), load_cod(files["cod_day"]), day)
    PF, Mi = mt.PF, mt.Mi
    P_, D_ = "PTY", "DTY"
    d0p = (PF.PTY_Act / PF.PTY_Rec.where(PF.PTY_Rec > 0)); d0d = (PF.DTY_Act / PF.DTY_Rec.where(PF.DTY_Rec > 0))
    dssr = (PF.DSS_TY_DSS / PF.DSS_TY_PDM.where(PF.DSS_TY_PDM > 0))
    def order_by_d0(ids):
        f = pd.DataFrame({"k": d0p.loc[ids].fillna(9), "R": PF.loc[ids, "PTY_Rec"]}); return list(f.sort_values(["k", "R"], ascending=[True, False], kind="mergesort").index)
    A = mt.agg
    def vals(a, lb=True):
        return [a["PTY_d0"], a["PY_d0"], a["DTY_d0"], a["DY_d0"], a["DSS_TY"], a["DSS_Y"]] + ([a["LB_T"], a["LB_TY"], a["LB_Y"]] if lb else [None, None, None])
    STD = {4: "d0", 5: "d0", 6: "d0", 7: "d0", 8: "dss", 9: "dss", 11: "dss", 12: "dss"}
    DEF = {4: "d0def", 5: "d0def", 6: "d0def", 7: "d0def", 8: "dssdef", 9: "dssdef"}
    AOS = {6: "d0", 7: "d0", 8: "d0", 9: "d0", 10: "dss", 11: "dss"}
    sosall = mt.ids(group="SO")
    info = {}

    has_idc = bool(files.get("idc_dpr")) and bool(files.get("idc_dss"))
    if has_idc: _idc_sheet(cx, files, d_from, d_to, day, info)

    # ---------------- Divisional Summary
    name = "Divisional Summary"; t = cx.wb[name]; ws = init_sheet(cx, name); tbs = find_tables(t)
    clone_rows(cx, name, 1, tbs[0]["h1"] - 2, ws, 1)
    ws["F2"].value = f"MMU Report - Divisional Summary ({cx.PL})"
    for tb, grp in zip(tbs, ("SO", "BO", None)):
        rows = [([n_, s] + vals(A(mt.ids(sub=s, group=grp)), lb=grp != "BO"), None) for n_, s in enumerate(SUBS, 1)]
        tot = ([None, "Karad Division"] + vals(A(mt.ids(group=grp)), lb=grp != "BO"),)
        f_, l_, tr_, nx = render_block(cx, ws, name, tb, 1, tb["h1"] - 1, rows, tot)
        bake_cols(ws, f_, tr_, STD, R)
    # COD Digital Txn Summary: three blocks (SO&HO / BO / all) below the existing tables
    from openpyxl.styles import Border as _B, PatternFill as _PF, Font as _F, Alignment as _AL
    # signature block goes straight under the three summary tables; the COD tables follow below it
    sum_end = tr_
    copy_tail(cx, ws, name, tbs[-1], sum_end + 1)
    _sig = [r for r in range(tbs[-1]["end"] + 1, t.max_row + 1) if any(t.cell(r, c).value not in (None, "") for c in range(1, 17))]
    nxt = (sum_end + (_sig[0] - tbs[-1]["end"]) + (_sig[-1] - _sig[0]) + 3) if _sig else sum_end + 3
    def cod_vals(ids_):
        a = A(ids_); s_ = PF.loc[ids_].sum()
        v = [a["COD_T"], a["COD_YT"], s_["COD_TY_D"], s_["COD_Y_D"], a["COD_TY"], a["COD_Y"]]
        if not files.get("cod_mtd"): v[0] = v[2] = v[4] = None
        if not files.get("cod_day"): v[1] = v[3] = v[5] = None
        return v
    for ttl, grp in (("COD Digital Transaction Summary - Excluding BO (SO & HO)", "SO"), ("COD Digital Transaction Summary - Only BO", "BO"), ("COD Digital Transaction Summary - Including BO", None)):
        ws.merge_cells(start_row=nxt, start_column=2, end_row=nxt, end_column=12)
        c = ws.cell(nxt, 2); c.value = ttl; c.font = _F(name="Arial", size=12, bold=True); c.alignment = _AL(horizontal="left", vertical="center"); ws.row_dimensions[nxt].height = 21
        h = nxt + 1
        rows = [([n_, s] + cod_vals(mt.ids(sub=s, group=grp)), None) for n_, s in enumerate(SUBS, 1)]
        tot = ([None, "Karad Division"] + cod_vals(mt.ids(group=grp)),)
        f_, l_, tr_, nx = render_block(cx, ws, name, tbs[0], 0, h, rows, tot)
        for rng in [str(m) for m in ws.merged_cells.ranges if m.min_row in (h, h + 1) and m.min_col == 10]: ws.unmerge_cells(rng)
        for rr in range(h, tr_ + 1):
            for cc in (10, 11, 12):
                x = ws.cell(rr, cc); x.value = None; x.border = _B(); x.fill = _PF(fill_type=None)
        for col, txt in zip((4, 6, 8), ("COD Parcels", "COD Digital Txns", "COD Digital Txn %")): ws.cell(h, col).value = txt
        for col in (4, 6, 8): ws.cell(h + 1, col).value = ws.cell(tbs[0]["h1"] + 1, 4).value; ws.cell(h + 1, col + 1).value = ws.cell(tbs[0]["h1"] + 1, 5).value
        for rr in range(f_, tr_ + 1):
            for cc in range(4, 8): ws.cell(rr, cc).number_format = "#,##0"
        nxt = tr_ + 3

    # ---------------- Excluding B.Os
    name = "Excluding B.Os"; t = cx.wb[name]; ws = init_sheet(cx, name); tb = find_tables(t)[0]
    ids = order_by_d0(sosall)
    rows = [([n_, Mi.loc[i, "Label"]] + vals(A([i])), i) for n_, i in enumerate(ids, 1)]
    tot = ([None, "Karad Division"] + vals(A(sosall)),)
    f_, l_, tr_, nx = render_block(cx, ws, name, tb, tb["h1"] - 1, 1, rows, tot)
    ws["B2"].value = f"MMU Report {cx.PL} (Only SO & HO)"
    bake_cols(ws, f_, tr_, STD, R)
    tb2 = dict(tb); tb2["end"] = tb["end"]
    rowsig = [rr for rr in range(tb["end"] + 1, t.max_row + 1) if any(t.cell(rr, c).value for c in range(1, 17))]
    clone_rows(cx, name, rowsig[0], rowsig[-1], ws, tr_ + (rowsig[0] - tb["end"]))
    info["so_rows"] = len(ids)

    # ---------------- Excluding B.Os SDN wise
    name = "Excluding B.Os SDN wise"; t = cx.wb[name]; ws = init_sheet(cx, name); tbs = find_tables(t)
    gap = (tbs[1]["h1"] - 2) - (tbs[0]["end"] + 1); dr = tbs[0]["h1"] - 2
    for tb, s in zip(tbs, SUBS):
        ids = order_by_d0(mt.ids(sub=s, group="SO"))
        rows = [([n_, Mi.loc[i, "Label"]] + vals(A([i])), i) for n_, i in enumerate(ids, 1)]
        tot = ([None, f"{s} Total"] + vals(A(mt.ids(sub=s, group="SO"))),)
        f_, l_, tr_, nx = render_block(cx, ws, name, tb, 2, dr, rows, tot)
        ws.cell(dr, 2).value = f"MMU Report {cx.PL} (Only SO & HO) {s}"
        bake_cols(ws, f_, tr_, STD, R); dr = nx + gap

    # ---------------- Defaulter BO sheets
    for s in SUBS:
        name = f"Defaulter BO {s}"; t = cx.wb[name]; ws = init_sheet(cx, name); tb = find_tables(t)[0]
        ids = mt.ids(sub=s, group="BO")
        flag = ((d0p.loc[ids] < R["d0_def"]) | (d0d.loc[ids] < R["d0_def"]) | (dssr.loc[ids] < R["dss_def"])).fillna(False)
        sel = order_by_d0([i for i in ids if flag.loc[i]])
        rows = [([n_, Mi.loc[i, "Label"]] + vals(A([i]), lb=False)[:6], i) for n_, i in enumerate(sel, 1)]
        f_, l_, tr_, nx = render_block(cx, ws, name, tb, tb["h1"] - 1, 1, rows, None)
        for rr in range(1, tb["h1"]):
            for c in range(1, 17):
                v = ws.cell(rr, c).value
                if isinstance(v, str) and v.startswith("MMU Report"): ws.cell(rr, c).value = f"MMU Report {cx.PL} (Only BO) {s} – Defaulters"
        bake_cols(ws, f_, l_, DEF, R)
        # ---- tables 2-5 side by side below the first: parcels / documents / DSS / failing all three
        for rr in range(f_, l_ + 1): ws.cell(rr, 14).value = None          # helper IDs are not needed once values are written
        def pct(a, b): return (a / b) if b else None
        def cnt(i, k): return float(PF.loc[i, k])
        thr_d, thr_s = f"{R['d0_def']:.0%}", f"{R['dss_def']:.0%}"
        fp = lambda i: bool(d0p.loc[i] < R["d0_def"]) if pd.notna(d0p.loc[i]) else False
        fd = lambda i: bool(d0d.loc[i] < R["d0_def"]) if pd.notna(d0d.loc[i]) else False
        fs = lambda i: bool(dssr.loc[i] < R["dss_def"]) if pd.notna(dssr.loc[i]) else False
        def sort_by(ids_, ser, rec):
            f = pd.DataFrame({"k": ser.loc[ids_].fillna(9), "R": PF.loc[ids_, rec]}); return list(f.sort_values(["k", "R"], ascending=[True, False], kind="mergesort").index)
        def r_par(i):
            rt, ry, at, ay = cnt(i, "PTY_Rec"), cnt(i, "PY_Rec"), cnt(i, "PTY_Act"), cnt(i, "PY_Act")
            return [rt, ry, rt - at, ry - ay, pct(at, rt), pct(ay, ry)]
        def r_doc(i):
            rt, ry, at, ay = cnt(i, "DTY_Rec"), cnt(i, "DY_Rec"), cnt(i, "DTY_Act"), cnt(i, "DY_Act")
            return [rt, ry, rt - at, ry - ay, pct(at, rt), pct(ay, ry)]
        def r_dss(i): return [cnt(i, "DSS_TY_PDM"), cnt(i, "DSS_Y_PDM"), cnt(i, "DSS_TY_PDM") - cnt(i, "DSS_TY_DSS"), cnt(i, "DSS_Y_PDM") - cnt(i, "DSS_Y_DSS"), pct(cnt(i, "DSS_TY_DSS"), cnt(i, "DSS_TY_PDM")), pct(cnt(i, "DSS_Y_DSS"), cnt(i, "DSS_Y_PDM"))]
        per, dd = ws.cell(tb["h1"] + 1, 4).value, ws.cell(tb["h1"] + 1, 5).value
        specs = [
            ("2. Defaulters in Parcels (D+0 %% below %s for the period)" % thr_d, [i for i in ids if fp(i)], d0p, "PTY_Rec", r_par, ["Parcels Received", "Parcels On Hold D+0", "Parcel D+0 %"], {8: "d0def", 9: "d0def"}),
            ("3. Defaulters in Documents (D+0 %% below %s for the period)" % thr_d, [i for i in ids if fd(i)], d0d, "DTY_Rec", r_doc, ["Documents Received", "Documents On Hold D+0", "Documents D+0 %"], {8: "d0def", 9: "d0def"}),
            ("4. Defaulters in DSS (DSS usage below %s for the period)" % thr_s, [i for i in ids if fs(i)], dssr, "DSS_TY_PDM", r_dss, ["PDM Articles", "Articles Not on DSS", "DSS Usage %"], {8: "dssdef", 9: "dssdef"}),
        ]
        nxt = l_ + 3; ends = []
        def build_tbl(ttl, rws, heads, bakespec, count_cols, c0, std=False):
            sc = cx.out.create_sheet("_scratch")
            sc.merge_cells(start_row=1, start_column=2, end_row=1, end_column=9)
            c = sc.cell(1, 2); c.value = ttl; c.font = Font(name="Arial", size=12, bold=True); c.alignment = Alignment(horizontal="left", vertical="center"); sc.row_dimensions[1].height = 21
            empty = not rws
            f2, l2, _, _n = render_block(cx, sc, name, tb, 0, 2, rws if rws else [([None, "None in this category"] + [None] * 6, 0)], None)
            if not std:
                for col, txt in zip((4, 6, 8), heads): sc.cell(2, col).value = txt
            for col in (4, 6, 8): sc.cell(3, col).value = per; sc.cell(3, col + 1).value = dd
            if not empty:
                for rr in range(f2, l2 + 1):
                    for cc in count_cols: sc.cell(rr, cc).number_format = "#,##0"
                bake_cols(sc, f2, l2, bakespec, R)
            from copy import copy as _cp
            for r in range(1, l2 + 1):
                for cc in range(2, 10):
                    sx, dx = sc.cell(r, cc), ws.cell(nxt + r - 1, c0 + cc - 2)
                    dx.value = None if (empty and r >= f2 and cc > 2) else sx.value; dx._style = _cp(sx._style)
                h_ = sc.row_dimensions[r].height
                if h_: ws.row_dimensions[nxt + r - 1].height = max(h_, ws.row_dimensions[nxt + r - 1].height or 0)
            for m in list(sc.merged_cells.ranges):
                ws.merge_cells(start_row=nxt + m.min_row - 1, start_column=c0 + m.min_col - 2, end_row=nxt + m.max_row - 1, end_column=c0 + m.max_col - 2)
            cx.out.remove(sc); return l2
        for k_, (ttl, sel_ids, ser, rec, rowfn, heads, spec) in enumerate(specs):
            sel_ids = sort_by(sel_ids, ser, rec) if sel_ids else []
            rws = [([n_, Mi.loc[i, "Label"]] + rowfn(i), i) for n_, i in enumerate(sel_ids, 1)]
            ends.append(build_tbl(ttl, rws, heads, spec, (4, 5, 6, 7), (2, 11, 20)[k_]))
            info[f"def{k_ + 2}_{s}"] = len(sel_ids)
        allf = order_by_d0([i for i in ids if fp(i) and fd(i) and fs(i)])
        rws = [([n_, Mi.loc[i, "Label"]] + vals(A([i]), lb=False)[:6], i) for n_, i in enumerate(allf, 1)]
        ends.append(build_tbl("5. Branch Offices failing ALL three tests (Parcels, Documents and DSS)", rws, None, DEF, (), 29, std=True))
        info[f"def5_{s}"] = len(allf)
        from openpyxl.worksheet.dimensions import ColumnDimension
        W = [7, 32, 15.7, 11, 15.7, 11, 15.7, 11]
        for cstart in (2, 11, 20, 29):
            for k_, w_ in enumerate(W): ws.column_dimensions[get_column_letter(cstart + k_)] = ColumnDimension(ws, index=get_column_letter(cstart + k_), width=w_)
        for g_ in (10, 19, 28): ws.column_dimensions[get_column_letter(g_)] = ColumnDimension(ws, index=get_column_letter(g_), width=3)
        l_ = nxt + max(ends) - 1
        ws.page_setup.orientation = "landscape"; ws.page_setup.paperSize = 8; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
        rowsig = [rr for rr in range(tb["end"] + 1, t.max_row + 1) if any(t.cell(rr, c).value for c in range(1, 17))]
        clone_rows(cx, name, rowsig[0], rowsig[-1], ws, l_ + (rowsig[0] - tb["end"]))
        info[f"def_{s}"] = (len(sel), len(ids))

    # ---------------- AO tables
    for s in SUBS:
        name = f"AO Tables - {s}"; t = cx.wb[name]; ws = init_sheet(cx, name); tbs = find_tables(t)
        big = max(tbs, key=lambda x: x["dn"] - x["d1"]); zero = [x for x in tbs if x["dn"] == x["d1"]]
        gap = (tbs[1]["h1"] - 2) - (tbs[0]["end"] + 1); dr = tbs[0]["h1"] - 2
        sos = mt.ids(sub=s, group="SO")
        def ao_rate(i):
            g = PF.loc[mt.ids(so=Mi.loc[i, "SO"])]; return g.PTY_Act.sum() / g.PTY_Rec.sum() if g.PTY_Rec.sum() else 9
        sos = sorted(sos, key=ao_rate)
        for i in sos:
            nm = Mi.loc[i, "SO"]; bos = order_by_d0(mt.ids(so=nm, group="BO")) if mt.ids(so=nm, group="BO") else []
            tb = big if bos else (zero[0] if zero else big)
            def av(a): return [a["PTY_R"], a["PY_R"], a["PTY_d0"], a["PY_d0"], a["DTY_d0"], a["DY_d0"], a["DSS_TY"], a["DSS_Y"]]
            rows = [(["AO", Mi.loc[i, "Label"]] + av(A([i])), i)] + [([n_, Mi.loc[b, "Label"]] + av(A([b])), b) for n_, b in enumerate(bos, 1)]
            tot = ([None, f"AO Total ({len(bos)} B.O{'s' if len(bos) != 1 else ''} + S.O)"] + av(A(mt.ids(so=nm))),)
            if bos:
                pf_, pm_, pl_ = big["d1"], big["d1"] + 2 if big["dn"] - big["d1"] >= 3 else big["d1"] + 1, big["dn"]
                # protos by position: AO row, BO first, BO mid, BO last -> expand per row
                top_start = tb["h1"] - 2
                clone_rows(cx, name, top_start, tb["d1"] - 1, ws, dr); r = dr + (tb["d1"] - top_start); f_ = r
                nb = len(bos)
                for k, (v_, id_) in enumerate(rows):
                    if k == 0: src = tb["d1"]
                    elif k == nb: src = tb["dn"]
                    elif k == 1: src = tb["d1"] + 1
                    else: src = tb["d1"] + 2
                    put_row(cx, ws, name, src, r, v_, 2, id_); r += 1
                put_row(cx, ws, name, tb["total"], r, tot[0], 2, None); tr_ = r; nx = r + 1
            else:
                f_, l_, tr_, nx = render_block(cx, ws, name, tb, 2, dr, rows, tot)
            ws.cell(dr, 2).value = f"MMU Report {cx.PL} – {Mi.loc[i, 'Label']} and attached B.Os"
            bake_cols(ws, f_, tr_, AOS, R); dr = nx + gap
        info[f"ao_{s}"] = len(sos)

    # ---------------- Extras
    have = [i for i in M.id if PF.loc[i, "PTY_Rec"] > 0 or PF.loc[i, "DTY_Rec"] > 0]
    def lead(i, n_): return [n_, Mi.loc[i, "Label"], Mi.loc[i, "Sub"], "SO" if Mi.loc[i, "Group"] == "SO" else "BO"]
    def x_sheet(name, first_data, rows, total, id_col=20, protos=None):
        t = cx.wb[name]; ws = init_sheet(cx, name); clone_rows(cx, name, 1, first_data - 1 - (1 if total else 0) if False else 5, ws, 1)
        r = 6
        if total is not None:
            put_row(cx, ws, name, 6, 6, total, 1); r = 7; src0 = 7
        else: src0 = 6
        for k, v_ in enumerate(rows): put_row(cx, ws, name, src0 + min(k, 1), r, v_[0], 1, v_[1], id_col); r += 1
        return ws, r - 1
    # Extra 1
    name = "Extra 1 - Unaccounted Articles"
    f = pd.DataFrame({"PNA": PF.PTY_Rec - PF.PTY_Act, "DNA": PF.DTY_Rec - PF.DTY_Act}).loc[have]
    ids = list(f.sort_values(["PNA", "DNA"], ascending=[False, False], kind="mergesort").index)
    def x1(a): 
        pu, du = a["PTY_R"] - a["PTY_A"], a["DTY_R"] - a["DTY_A"]
        return [a["PTY_R"], pu, (pu / a["PTY_R"]) if a["PTY_R"] else None, a["PY_R"], a["PY_R"] - a["PY_A"], a["DTY_R"], du, (du / a["DTY_R"]) if a["DTY_R"] else None, a["DY_R"], a["DY_R"] - a["DY_A"]]
    tot = [None, "Karad Division – all offices", None, None] + x1(A(list(M.id)))
    rows = [(lead(i, n_) + x1(A([i])), i) for n_, i in enumerate(ids, 1)]
    ws, lr = x_sheet(name, 6, rows, tot)
    ws["A1"].value = cx.retext(ws["A1"].value); 
    for c in (7, 12):
        for rr in range(6, lr + 1):
            x = num(ws.cell(rr, c).value)
            if x is None: continue
            if x > 0.1: _fontc(ws.cell(rr, c), "C00000", True); ws.cell(rr, c).font = Font(name="Arial", size=11, bold=True, underline="single", color="C00000"); ws.cell(rr, c).fill = PatternFill("solid", fgColor="F8A5A5", bgColor="F8A5A5")
            elif x >= 0.07: ws.cell(rr, c).font = Font(name="Arial", size=11, color="C00000"); ws.cell(rr, c).fill = PatternFill("solid", fgColor="FCE4E4", bgColor="FCE4E4")
    for c in (6, 11):
        mxv = max([num(ws.cell(rr, c).value) or 0 for rr in range(7, lr + 1)] + [1])
        for rr in range(7, lr + 1):
            x = num(ws.cell(rr, c).value)
            if x: cc = _mix("FFF1E6", "F4B183", x / mxv); ws.cell(rr, c).fill = PatternFill("solid", fgColor=cc, bgColor=cc)
    ws.auto_filter.ref = f"A5:N{lr}"; ws.freeze_panes = "C6" if False else "C6"
    # Extra 2
    name = "Extra 2 - D0 RTS & Redirected"
    g = mt.DP.groupby(["ID", "Type"])[["Returned", "Redirected"]].sum().unstack(fill_value=0)
    def gv(i, f_, ty): return g.loc[i, (f_, ty)] if i in g.index else 0
    f = pd.DataFrame({"PRR": [gv(i, "Returned", "Parcel") + gv(i, "Redirected", "Parcel") for i in have], "DRR": [gv(i, "Returned", "Document") + gv(i, "Redirected", "Document") for i in have]}, index=have)
    ids = list(f.sort_values(["PRR", "DRR"], ascending=[False, False], kind="mergesort").index)
    def x2(a):
        o = []
        for k in ("P", "D"):
            R_, rt, rd = a[f"{k}TY_R"], a[f"{k}TY_Ret"], a[f"{k}TY_Red"]
            o += [R_, rt, (rt / R_) if R_ else None, rd, (rd / R_) if R_ else None, a[f"{k}Y_Ret"], a[f"{k}Y_Red"]]
        return o
    tot = [None, "Karad Division – all offices", None, None] + x2(A(list(M.id)))
    rows = [(lead(i, n_) + x2(A([i])), i) for n_, i in enumerate(ids, 1)]
    ws, lr = x_sheet(name, 6, rows, tot)
    for c in (7, 9, 14, 16):
        for rr in range(6, lr + 1):
            x = num(ws.cell(rr, c).value)
            if x is None: continue
            if x > 0.1: ws.cell(rr, c).font = Font(name="Arial", size=11, bold=True, underline="single", color="C00000"); ws.cell(rr, c).fill = PatternFill("solid", fgColor="F8A5A5", bgColor="F8A5A5")
            elif x >= 0.05: ws.cell(rr, c).font = Font(name="Arial", size=11, color="C00000"); ws.cell(rr, c).fill = PatternFill("solid", fgColor="FCE4E4", bgColor="FCE4E4")
    ws.auto_filter.ref = f"A5:R{lr}"; ws.freeze_panes = "C6"
    # Extra 3
    name = "Extra 3 - Consistent Defaulters"
    pa = mt.DP.groupby(["ID", "Type", "Date"])[["Received", "Actioned"]].sum(); pa = pa[pa.Received > 0]; pa["bad"] = (pa.Actioned / pa.Received) < R["cons_d0"]
    dd = pa.groupby(["ID", "Type"]).agg(days=("bad", "size"), bad=("bad", "sum")).unstack(fill_value=0)
    def dday(i, k, ty): return int(dd.loc[i, (k, ty)]) if i in dd.index and (k, ty) in dd.columns else 0
    out = []
    for i in M.id:
        pdays, pbad, ddays, dbad = dday(i, "days", "Parcel"), dday(i, "bad", "Parcel"), dday(i, "days", "Document"), dday(i, "bad", "Document")
        tm, ty_ = PF.loc[i, "DSS_TY_PDM"], PF.loc[i, "DSS_Y_PDM"]
        dm = PF.loc[i, "DSS_TY_DSS"] / tm if tm else None; dy = PF.loc[i, "DSS_Y_DSS"] / ty_ if ty_ else None
        fp = pbad >= R["cons_days"] and pdays and pbad / pdays >= R["cons_share"]; fd = dbad >= R["cons_days"] and ddays and dbad / ddays >= R["cons_share"]
        fs = dm is not None and dm < R["cons_dss"] and (dy is None or dy < R["cons_dss"])
        if fp or fd or fs:
            reason = " + ".join([x for x, fl in (("Parcels", fp), ("Documents", fd), ("DSS", fs)) if fl])
            out.append((i, pdays, pbad, ddays, dbad, dm, dy, bool(fp), bool(fd), bool(fs), reason))
    out.sort(key=lambda z: (-(int(z[7]) + int(z[8]) + int(z[9])), -(z[2] + z[4])))
    rows = []
    for n_, z in enumerate(out, 1):
        i = z[0]; pd0 = d0p.loc[i]; dd0 = d0d.loc[i]
        rows.append((lead(i, n_) + [num(pd0) if pd0 == pd0 else None, z[1], z[2], (z[2] / z[1]) if z[1] else None, num(dd0) if dd0 == dd0 else None, z[3], z[4], (z[4] / z[3]) if z[3] else None, z[5], z[6], z[10]], i))
    ws, lr = x_sheet(name, 6, rows, None)
    ws["A1"].value = cx.retext(ws["A1"].value)
    ws["A2"].value = (f"Listed when, for Parcels or Documents, daily D+0 % was below {R['cons_d0']*100:.0f} % on at least {R['cons_share']*100:.0f} % of the days with receipts (minimum {R['cons_days']} days), "
                      f"or DSS Usage was below {R['cons_dss']*100:.0f} % for the month and on the latest day. Daily DSS history is not available, so DSS consistency is judged on month-to-date and yesterday only.")
    for c, (a_, b_) in {5: (0.9, 0.93), 9: (0.9, 0.93), 13: (0.95, 0.99), 14: (0.95, 0.99)}.items():
        for rr in range(6, lr + 1):
            x = num(ws.cell(rr, c).value)
            if x is None: continue
            if x < a_: ws.cell(rr, c).font = Font(name="Arial", size=11, bold=True, underline="single", color="C00000"); ws.cell(rr, c).fill = PatternFill("solid", fgColor="F8A5A5", bgColor="F8A5A5")
            elif x < b_: ws.cell(rr, c).fill = PatternFill("solid", fgColor="FCE4E4", bgColor="FCE4E4")
    for c in (8, 12):
        for rr in range(6, lr + 1):
            x = num(ws.cell(rr, c).value)
            if x is not None and x >= 0.5: ws.cell(rr, c).font = Font(name="Arial", size=11, bold=True, underline="single", color="C00000"); ws.cell(rr, c).fill = PatternFill("solid", fgColor="F8A5A5", bgColor="F8A5A5")
    ws.auto_filter.ref = f"A5:O{lr}"; ws.freeze_panes = "C6"; info["extra3"] = len(out)

    # ---------------- Raw Data
    build_raw(cx, mt, M, PF, d0p, d0d, dssr, R)
    build_cod(cx, M, mt.PF, "S.O", "Only SO COD Digital Txn", "SO")
    build_cod(cx, M, mt.PF, "B.O", "All BO COD Digital Txn", "BO")

    build_impact(cx, M, mt)
    order = (["IDC Report"] if has_idc else []) + ["Divisional Summary", "Excluding B.Os", "Excluding B.Os SDN wise"] + [f"Defaulter BO {s}" for s in SUBS] + ["Highest Negative Impact"] + [f"AO Tables - {s}" for s in SUBS] + \
            ["Extra 1 - Unaccounted Articles", "Extra 2 - D0 RTS & Redirected", "Extra 3 - Consistent Defaulters", "Raw Data - All Offices", "Only SO COD Digital Txn", "All BO COD Digital Txn"]
    cx.out._sheets = [cx.out[n] for n in order]
    cx.out.active = 0
    cx.out.save(out_path); info["out"] = out_path
    return info, mt

def build_impact(cx, M, mt, topn=25):
    """Offices holding back the most parcels: parcels received in the period but not actioned (delivered/returned/redirected) on D+0.
    Two lists, Only SO & HO and Only BO, ranked by parcels on hold for the period."""
    PF = mt.PF; ws = cx.out.create_sheet("Highest Negative Impact"); ws.sheet_view.showGridLines = False
    AR = lambda sz=11, b=False, c="000000": Font(name="Arial", size=sz, bold=b, color=c)
    thin = Side(style="thin", color="808080"); hf = PatternFill("solid", fgColor=NAVY, bgColor=NAVY); hfont = Font(name="Arial", size=11, bold=True, color="FFFFFF")
    hold = (PF["PTY_Rec"] - PF["PTY_Act"]); holdy = (PF["PY_Rec"] - PF["PY_Act"]); dhold = (PF["DTY_Rec"] - PF["DTY_Act"])
    tot = float(hold.sum()); tmap = {"HPO": "H.O", "SPO": "S.O", "BPO": "B.O"}
    ws["A1"].value = f"Highest Negative Impact Offices – parcels on hold · {cx.PL}"; ws["A1"].font = AR(14, True)
    ws["A2"].value = (f"Parcels on hold = parcels received minus parcels delivered, returned or redirected on the day of receipt (D+0). Ranked by the {cx.PL} count, highest first; "
                      f"top {topn} of each type. Division total on hold: {tot:,.0f} parcels. The {cx.day:%d-%b} columns are for that single date. Share is of the whole division's on-hold parcels.")
    ws["A2"].font = AR(10, c="595959"); ws["A2"].alignment = Alignment(wrap_text=True, vertical="top"); ws.merge_cells("A2:P2"); ws.row_dimensions[2].height = 42
    P, Dd = cx.PL, f"{cx.day:%d-%b}"
    heads = [("Rank", None), ("Office Type", None), ("Sub Division", None), ("Parent SPO", None), ("Office Name", None), ("Office ID", None),
             ("Parcels Received", [P, Dd]), ("Parcels On Hold (D+0)", [P, Dd]), ("Parcel D+0 %", [P, Dd]),
             ("Share of Division On Hold", [P, "Cumulative"]), ("Documents On Hold", [P]), ("Documents D+0 %", [P]), ("DSS Usage %", [P])]
    r = 4
    for title, grp in (("A. Sub Post Offices and Head Office (Only SO)", "SO"), ("B. Branch Post Offices (Only BO)", "BO")):
        ws.cell(r, 1, title).font = AR(12, True); r += 1
        H1, H2 = r, r + 1; c = 1
        for lab, subs in heads:
            if subs is None or len(subs) == 1:
                ws.cell(H1, c, lab); ws.merge_cells(start_row=H1, start_column=c, end_row=H2, end_column=c); span = [c]; c += 1
            else:
                ws.cell(H1, c, lab); ws.merge_cells(start_row=H1, start_column=c, end_row=H1, end_column=c + 1)
                for k, t in enumerate(subs): ws.cell(H2, c + k, t)
                span = [c, c + 1]; c += 2
            for cc in span:
                for rr in (H1, H2):
                    x = ws.cell(rr, cc); x.font = hfont; x.fill = hf; x.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True); x.border = Border(left=thin, right=thin, top=thin, bottom=thin)
        ws.row_dimensions[H1].height = 30; ws.row_dimensions[H2].height = 30
        ids = [i for i in mt.ids(group=grp) if hold.loc[i] > 0]
        d0p_ = {i: (PF.loc[i, "PTY_Act"] / PF.loc[i, "PTY_Rec"]) if PF.loc[i, "PTY_Rec"] else 1 for i in ids}
        ids.sort(key=lambda i: (-hold.loc[i], d0p_[i])); ids = ids[:topn]
        r = H2 + 1; cum = 0.0
        for n_, i in enumerate(ids, 1):
            m = mt.Mi.loc[i]; s = PF.loc[i]; a = mt.agg([i]); cum += hold.loc[i] / tot if tot else 0
            vals = [n_, tmap.get(m.OType, m.OType), m.Sub, m.SO, m.Label, int(i), a["PTY_R"], a["PY_R"], hold.loc[i], holdy.loc[i], a["PTY_d0"], a["PY_d0"],
                    (hold.loc[i] / tot if tot else None), cum, dhold.loc[i], a["DTY_d0"], a["DSS_TY"]]
            for k, v in enumerate(vals, 1):
                x = ws.cell(r, k, num(v)); x.font = AR(11); x.border = Border(left=thin, right=thin, top=thin, bottom=thin)
                x.alignment = Alignment(horizontal="left" if k in (3, 4, 5) else "center", vertical="center")
                if k in (7, 8, 9, 10, 15): x.number_format = "#,##0"
                if k in (11, 12, 13, 14, 16, 17): x.number_format = "0.0%"
            bake_cols(ws, r, r, {11: "d0", 12: "d0", 17: "dss"}, cx.rules)
            r += 1
        if not ids: ws.cell(r, 5, "No offices with parcels on hold").font = AR(11); r += 1
        r += 2
    for k, w in enumerate([7, 10, 17, 24, 30, 11, 11, 11, 12, 12, 11, 11, 13, 13, 13, 12, 12], 1): ws.column_dimensions[L(k)].width = w
    ws.page_setup.orientation = "landscape"; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)


def build_raw(cx, mt, M, PF, d0p, d0d, dssr, R):
    ws = cx.out.create_sheet("Raw Data - All Offices"); ws.sheet_view.showGridLines = False
    AR = lambda sz=11, b=False, c="000000": Font(name="Arial", size=sz, bold=b, color=c)
    thin = Side(style="thin", color="808080"); med = Side(style="medium", color="000000")
    ws["A1"].value = f"MMU Raw Data – all offices · {cx.PL}"; ws["A1"].font = AR(14, True)
    ws["A2"].value = ("D+0 % = (D0 delivered + D0 returned + D0 redirected) ÷ articles received. DSS Usage % = DSS articles ÷ PDM articles. "
                      f"The {cx.day:%d-%b} columns are for that single date. 0 = nothing received; blank % = nothing received or no data for that office.")
    ws["A2"].font = AR(10, c="595959")
    heads = [("Office Type", None), ("Sr No", None), ("Sub Division", None), ("Parent SPO", None), ("Office Name", None),
             ("Parcels Received", [f"{cx.PL}", f"{cx.day:%d-%b}"]), ("Parcel D+0 %", [f"{cx.PL}", f"{cx.day:%d-%b}"]),
             ("Documents Received", [f"{cx.PL}", f"{cx.day:%d-%b}"]), ("Documents D+0 %", [f"{cx.PL}", f"{cx.day:%d-%b}"]), ("DSS Usage %", [f"{cx.PL}", f"{cx.day:%d-%b}"]),
             ("Office ID", None)]
    c = 1; H1, H2 = 4, 5; hf = PatternFill("solid", fgColor=NAVY, bgColor=NAVY); hfont = Font(name="Arial", size=11, bold=True, color="FFFFFF")
    for lab, subs in heads:
        if subs is None:
            ws.cell(H1, c, lab); ws.merge_cells(start_row=H1, start_column=c, end_row=H2, end_column=c); span = [c]; c += 1
        else:
            ws.cell(H1, c, lab); ws.merge_cells(start_row=H1, start_column=c, end_row=H1, end_column=c + 1)
            for k, s in enumerate(subs): ws.cell(H2, c + k, s)
            span = [c, c + 1]; c += 2
        for cc in span:
            for rr in (H1, H2):
                x = ws.cell(rr, cc); x.font = hfont; x.fill = hf; x.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True); x.border = Border(left=thin, right=thin, top=thin, bottom=thin)
    ws.row_dimensions[H1].height = 22; ws.row_dimensions[H2].height = 30
    # order: Sub Division, Parent SPO (alphabetical), SO first then BOs alphabetical
    M2 = M.copy(); M2["so_first"] = (M2.Group != "SO").astype(int); M2["sub_i"] = M2.Sub.map({s: k for k, s in enumerate(SUBS)}).fillna(9)
    M2 = M2.sort_values(["sub_i", "SO", "so_first", "name"], kind="mergesort")
    tmap = {"HPO": "H.O", "SPO": "S.O", "BPO": "B.O"}
    r = H2 + 1; first = r
    for n_, row in enumerate(M2.itertuples(), 1):
        i = row.id; s = PF.loc[i]; a = mt.agg([i])
        vals = [tmap.get(row.OType, row.OType), n_, row.Sub, row.SO, row.Label, a["PTY_R"], a["PY_R"], a["PTY_d0"], a["PY_d0"], a["DTY_R"], a["DY_R"], a["DTY_d0"], a["DY_d0"], a["DSS_TY"], a["DSS_Y"], int(i)]
        for k, v in enumerate(vals, 1):
            x = ws.cell(r, k, num(v)); x.font = AR(11, row.Group == "SO"); x.border = Border(left=thin, right=thin, top=thin, bottom=thin)
            x.alignment = Alignment(horizontal="left" if k in (3, 4, 5) else "center", vertical="center")
            if k in (6, 7, 10, 11): x.number_format = '#,##0;-#,##0;;@' if False else "#,##0"
            if k in (8, 9, 12, 13, 14, 15): x.number_format = "0.0%"
        for k, kind in ((8, "d0"), (9, "d0"), (12, "d0"), (13, "d0"), (14, "dss"), (15, "dss")): bake_cols(ws, r, r, {k: kind}, R)
        r += 1
    for k, w in enumerate([10, 7, 17, 24, 30, 11, 11, 12, 12, 12, 12, 12, 12, 12, 12, 12], 1): ws.column_dimensions[L(k)].width = w
    ws.auto_filter.ref = f"A{H2}:P{r - 1}"; ws.freeze_panes = f"F{H2 + 1}"
    ws.page_setup.orientation = "landscape"


def build_cod(cx, M, PF, tlabel, title, grp):
    ws = cx.out.create_sheet(title); ws.sheet_view.showGridLines = False
    AR = lambda sz=11, b=False, c="000000": Font(name="Arial", size=sz, bold=b, color=c)
    thin = Side(style="thin", color="808080")
    kind = "Sub Post Offices (incl. Head Office)" if grp == "SO" else "Branch Post Offices"
    ws["A1"].value = f"COD Digital Transactions – {kind} · {cx.PL}"; ws["A1"].font = AR(14, True)
    ws["A2"].value = (f"COD Digital Txn % = digital COD transactions ÷ COD parcels. The {cx.day:%d-%b} columns are for that single date. "
                      "Blank = no COD parcels for that office in the period.")
    ws["A2"].font = AR(10, c="595959")
    heads = [("Sr No", None), ("Sub Division", None), ("Parent SPO", None), ("Office Name", None),
             ("COD Parcels", [cx.PL, f"{cx.day:%d-%b}"]), ("COD Digital Txn %", [cx.PL, f"{cx.day:%d-%b}"])]
    H1, H2 = 4, 5; c = 1; hf = PatternFill("solid", fgColor=NAVY, bgColor=NAVY); hfont = Font(name="Arial", size=11, bold=True, color="FFFFFF")
    for lab, subs in heads:
        if subs is None:
            ws.cell(H1, c, lab); ws.merge_cells(start_row=H1, start_column=c, end_row=H2, end_column=c); span = [c]; c += 1
        else:
            ws.cell(H1, c, lab); ws.merge_cells(start_row=H1, start_column=c, end_row=H1, end_column=c + 1)
            for k, t in enumerate(subs): ws.cell(H2, c + k, t)
            span = [c, c + 1]; c += 2
        for cc in span:
            for rr in (H1, H2):
                x = ws.cell(rr, cc); x.font = hfont; x.fill = hf; x.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True); x.border = Border(left=thin, right=thin, top=thin, bottom=thin)
    ws.row_dimensions[H1].height = 22; ws.row_dimensions[H2].height = 30
    M2 = M[M.Group == grp].copy(); M2["so_first"] = (M2.Group != "SO").astype(int); M2["sub_i"] = M2.Sub.map({s_: k for k, s_ in enumerate(SUBS)}).fillna(9)
    M2 = M2.sort_values(["sub_i", "SO", "so_first", "name"], kind="mergesort")
    r = H2 + 1
    for n_, row in enumerate(M2.itertuples(), 1):
        s = PF.loc[row.id]; tt, dt, ty, dy = s["COD_TY_T"], s["COD_TY_D"], s["COD_Y_T"], s["COD_Y_D"]
        vals = [n_, row.Sub, row.SO, row.Label, (tt if tt else None), (dt / tt if tt else None), (ty if ty else None), (dy / ty if ty else None)]
        for k, v in enumerate(vals, 1):
            x = ws.cell(r, k, num(v)); x.font = AR(11, grp == "SO" and k == 4); x.border = Border(left=thin, right=thin, top=thin, bottom=thin)
            x.alignment = Alignment(horizontal="left" if k in (2, 3, 4) else "center", vertical="center")
            if k in (5, 7): x.number_format = "#,##0"
            if k in (6, 8): x.number_format = "0.0%"
        r += 1
    for k, w in enumerate([7, 17, 24, 30, 12, 12, 12, 12], 1): ws.column_dimensions[L(k)].width = w
    ws.auto_filter.ref = f"A{H2}:H{max(r - 1, H2)}"; ws.freeze_panes = f"E{H2 + 1}"
    ws.page_setup.orientation = "landscape"; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.print_title_rows = f"{H1}:{H2}"
