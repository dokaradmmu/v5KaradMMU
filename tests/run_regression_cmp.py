"""usage: python tests/run_regression_cmp.py <comparative_folder> <master.xlsx> <approved.xlsx>"""
import sys, os, tempfile
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import openpyxl
from kmmu import runner
C, master, approved = sys.argv[1], sys.argv[2], sys.argv[3]; P = lambda n: os.path.join(C, n)
A = dict(dtr=[P("DTR September.csv")], dss=P("DSS September.csv"), lb=P("LB September.csv"), cod=P("COD September.csv"),
         idc_dpr=[P("IDC DPR September (01-15).csv"), P("IDC DPR September (16-30).csv")], idc_dss=P("IDC DSS September.csv"))
B = dict(dtr=[P("DTR October.csv")], dss=P("DSS October 2026.csv"), lb=P("LB October.csv"), cod=P("COD October.csv"),
         idc_dpr=[P("IDC DPR October (01-15).csv"), P("IDC DPR October (16-31).csv")], idc_dss=P("IDC DSS October.csv"))
a, b = ("2026-09-01", "2026-09-30"), ("2026-10-01", "2026-10-31")
fs = runner.validate_comparative(master, a, b, A, B, "2026-11-27")
print("errors:", [f.title for f in fs if f.level == "error"]); print("warnings:", [f.title for f in fs if f.level == "warning"])
out = os.path.join(tempfile.mkdtemp(), "c.xlsx"); runner.run_comparative(master, a, b, A, B, "2026-11-27", None, out)
x, y = openpyxl.load_workbook(out), openpyxl.load_workbook(approved)
print("sheets (IDC Comparison now on its own page):", x.sheetnames == [n for n in y.sheetnames if n != "IDC Comparison"]); d = 0
for n in x.sheetnames:
    for row in x[n].iter_rows():
        for c in row:
            v = y[n][c.coordinate].value
            if c.value != v and not (isinstance(v, float) and isinstance(c.value, float) and abs(v - c.value) < 1e-9):
                d += 1
                if d <= 6: print("DIFF", n, c.coordinate, repr(c.value)[:40], repr(v)[:40])
print("total diffs:", d)

# ---- IDC comparative page: data rows must equal the IDC Comparison sheet of the approved workbook
fa = dict(idc_dpr=A["idc_dpr"], idc_dss=A["idc_dss"]); fb = dict(idc_dpr=B["idc_dpr"], idc_dss=B["idc_dss"])
print("idc errors:", [f.title for f in runner.validate_idc_comparative(a, b, fa, fb) if f.level == "error"])
o2 = os.path.join(tempfile.mkdtemp(), "i.xlsx"); runner.run_idc_comparative(a, b, fa, fb, "2026-11-27", o2)
rows = lambda ws: [tuple(c.value for c in r) for r in ws.iter_rows() if isinstance(r[1].value, str) and isinstance(r[2].value, (int, float))]
ri, ra = rows(openpyxl.load_workbook(o2)["IDC Comparison"]), rows(y["IDC Comparison"])
print("idc sheet:", openpyxl.load_workbook(o2).sheetnames, "| data rows", len(ri), len(ra), "| equal:", ri == ra)
