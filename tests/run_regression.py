"""Regression: rebuild the daily workbook from the raw inputs and compare cell values with an approved workbook.
usage: python tests/run_regression.py <inputs_folder> <approved.xlsx>"""
import sys, os, tempfile, glob
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import openpyxl
from kmmu import runner, validate as V

def main(folder, approved):
    g = lambda pat: sorted(glob.glob(os.path.join(folder, pat)))
    files = dict(master=g("Office Master*.xlsx")[0], dtr=g("Delivery Transit*")[:2], dss_mtd=g("DSS 01*")[0], dss_day=g("DSS 28*")[0],
                 lb=g("LB*")[0], cod_mtd=g("COD 01*")[0], cod_day=g("COD 28*")[0], idc_dpr=g("IDC DPR*")[:2], idc_dss=g("IDC DSS*")[0])
    fs = runner.validate_daily(files, "2026-11-01", "2026-11-28", "2026-11-28", "2026-11-30")
    print("errors:", [f.title for f in fs if f.level == "error"]); print("warnings:", [f.title for f in fs if f.level == "warning"])
    out = os.path.join(tempfile.mkdtemp(), "o.xlsx")
    runner.run_daily(files, "2026-11-01", "2026-11-28", "2026-11-28", "2026-11-30", None, out)
    a, b = openpyxl.load_workbook(out), openpyxl.load_workbook(approved)
    print("sheets equal:", a.sheetnames == b.sheetnames)
    diffs = 0
    for n in a.sheetnames:
        if n not in b.sheetnames: continue
        for row in a[n].iter_rows():
            for c in row:
                v = b[n][c.coordinate].value
                if c.value != v and not (isinstance(c.value, float) and isinstance(v, float) and abs(c.value - v) < 1e-9):
                    diffs += 1
                    if diffs <= 8: print("DIFF", n, c.coordinate, repr(c.value)[:50], repr(v)[:50])
    print("total diffs:", diffs)
if __name__ == "__main__": main(*sys.argv[1:])
