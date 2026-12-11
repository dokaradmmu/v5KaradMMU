"""MMU data engine: raw CSV/XLSX -> office-level metrics. No Excel concerns here."""
import pandas as pd, numpy as np, datetime as dt, warnings
warnings.filterwarnings("ignore")

SUBS = ["ASP Karad West", "SDIP Karad East", "SDIP Vaduj"]

def _csv(p):
    for enc in ("utf-8-sig", "latin1"):
        try: return pd.read_csv(p, encoding=enc, low_memory=False)
        except UnicodeDecodeError: continue
    raise ValueError(p)

def load_master(path):
    m = pd.read_excel(path, sheet_name=0)
    m = m.dropna(subset=["Office ID"])
    M = pd.DataFrame({"id": m["Office ID"].astype(int), "name": m["Office Name"].astype(str).str.strip(),
                      "SO": m["Sub Office Name"].astype(str).str.strip(), "Sub": m["Sub Division Name"].astype(str).str.strip(),
                      "OType": m["Office Type Code"].astype(str).str.strip()})
    M["Group"] = M.OType.map({"BPO": "BO", "SPO": "SO", "HPO": "SO"})
    dup = set(M.name[M.name.duplicated(keep=False)])
    M["Label"] = [f"{n} ({s.replace('SDIP ', '').replace('ASP ', '')})" if n in dup else n for n, s in zip(M.name, M.Sub)]
    return M.reset_index(drop=True)

def load_dtr(paths, d_from, d_to):
    d = pd.concat([_csv(p) for p in paths], ignore_index=True)
    d["Date"] = pd.to_datetime(d["receipt_date"].astype(str).str[:10])
    d = d[(d.Date >= pd.Timestamp(d_from)) & (d.Date <= pd.Timestamp(d_to))]
    d["Type"] = np.where(d["Product Category"].astype(str).str.contains("parcel", case=False), "Parcel", "Document")
    a = d.groupby(["Date", "office_id", "Type"], as_index=False)[["Received", "D0 Delivered", "D0 Returned", "D0 Redirected"]].sum()
    a.columns = ["Date", "ID", "Type", "Received", "Delivered", "Returned", "Redirected"]
    a["ID"] = a.ID.astype(int); a["Actioned"] = a.Delivered + a.Returned + a.Redirected
    return a

def empty_dss(): return pd.DataFrame({"PDM": pd.Series(dtype=float), "DSS": pd.Series(dtype=float)}, index=pd.Index([], name="ID"))
def empty_lb(): return pd.DataFrame({c: pd.Series(dtype=float) for c in ("Boxes", "BoxDays", "ClearedTY", "ClearedY")}, index=pd.Index([], name="office-id"))
def empty_cod(): return pd.DataFrame({"Tot": pd.Series(dtype=float), "Dig": pd.Series(dtype=float)}, index=pd.Index([], name="Office ID"))

def dss_event_dates(d):
    """event_date as dates; None when the export is aggregated (all 0001-01-01 / blank), i.e. it has no real dates."""
    if "event_date" not in d.columns: return None
    x = pd.to_datetime(d["event_date"].astype(str).str[:10], errors="coerce")
    x = x.where(x.dt.year > 1900)
    return x if x.notna().any() else None

def load_dss(path, d_from=None, d_to=None):
    """Sum per office. A date-wise export (real event_date) is filtered to [d_from, d_to]; an aggregated export is used as it is."""
    if path is None: return empty_dss()
    d = _csv(path); d = d[pd.to_numeric(d["office_id"], errors="coerce").notna()].copy()
    ev = dss_event_dates(d)
    if ev is not None and d_from is not None:
        keep = (ev >= pd.Timestamp(d_from)) & (ev <= pd.Timestamp(d_to if d_to is not None else d_from))
        d = d[keep.reindex(d.index, fill_value=False)]
    d["ID"] = d.office_id.astype(float).astype(int)
    return d.groupby("ID")[["total_pdm_art_count", "total_dss_art_count"]].sum().rename(columns={"total_pdm_art_count": "PDM", "total_dss_art_count": "DSS"})

def load_lb(path):
    if path is None: return empty_lb()
    d = _csv(path); g = d.groupby("office-id")
    return pd.DataFrame({"Boxes": g["total-letterboxes"].first(), "BoxDays": g["total-letterboxes"].sum(),
                         "ClearedTY": g["total-cleared"].sum(), "ClearedY": g["total-cleared"].last()})

def load_cod(path):
    if path is None: return empty_cod()
    d = _csv(path); g = d.groupby("Office ID")[["Total COD Count", "COD Digital Count"]].sum()
    g.columns = ["Tot", "Dig"]; return g

class Metrics:
    """Per-office table PF (index = office id) and group aggregation helpers."""
    def __init__(self, M, dtr, dss_m, dss_d, lb, cod_m=None, cod_d=None, day=None):
        self.M = M; self.Mi = M.set_index("id"); self.day = pd.Timestamp(day)
        self.DP = dtr.copy()
        for c in ("Sub", "Group", "SO", "Label"): self.DP[c] = self.DP.ID.map(self.Mi[c])
        PF = pd.DataFrame(index=M.id)
        for t, k in (("Parcel", "P"), ("Document", "D")):
            x = self.DP[self.DP.Type == t]
            for per, xx in (("TY", x), ("Y", x[x.Date == self.day])):
                g = xx.groupby("ID")[["Received", "Delivered", "Returned", "Redirected", "Actioned"]].sum()
                for f in g.columns: PF[f"{k}{per}_{f[:3]}"] = g[f]
        PF = PF.fillna(0)
        self.PF = PF.join(dss_m.rename(columns={"PDM": "DSS_TY_PDM", "DSS": "DSS_TY_DSS"})).join(dss_d.rename(columns={"PDM": "DSS_Y_PDM", "DSS": "DSS_Y_DSS"}))
        self.PF = self.PF.join(lb).fillna(0)
        if cod_m is not None: self.PF = self.PF.join(cod_m.rename(columns={"Tot": "COD_TY_T", "Dig": "COD_TY_D"})).join(cod_d.rename(columns={"Tot": "COD_Y_T", "Dig": "COD_Y_D"})).fillna(0)
        self.PF.index.name = "id"
        # daily series for consistency tests
        self.daily = self.DP.groupby(["ID", "Type", "Date"])[["Received", "Actioned"]].sum()

    def ids(self, sub=None, group=None, so=None):
        m = self.M
        if sub: m = m[m.Sub == sub]
        if group: m = m[m.Group == group]
        if so: m = m[m.SO == so]
        return list(m.id)

    @staticmethod
    def _r(a, b): return (a / b) if b else None

    def agg(self, ids):
        s = self.PF.loc[ids].sum(); r = self._r
        o = {}
        for k, t in (("P", "Parcel"), ("D", "Document")):
            for per in ("TY", "Y"):
                R, A = s[f"{k}{per}_Rec"], s[f"{k}{per}_Act"]
                o[f"{k}{per}_R"] = R; o[f"{k}{per}_A"] = A; o[f"{k}{per}_d0"] = r(A, R)
                o[f"{k}{per}_Ret"] = s[f"{k}{per}_Ret"]; o[f"{k}{per}_Red"] = s[f"{k}{per}_Red"]
        for per in ("TY", "Y"): o[f"DSS_{per}"] = r(s[f"DSS_{per}_DSS"], s[f"DSS_{per}_PDM"]); o[f"PDM_{per}"] = s[f"DSS_{per}_PDM"]
        o["LB_T"] = s["Boxes"]; o["LB_TY"] = r(s["ClearedTY"], s["BoxDays"]); o["LB_Y"] = r(s["ClearedY"], s["Boxes"])
        if "COD_TY_T" in s: o["COD_T"] = s["COD_TY_T"]; o["COD_YT"] = s["COD_Y_T"]; o["COD_TY"] = r(s["COD_TY_D"], s["COD_TY_T"]); o["COD_Y"] = r(s["COD_Y_D"], s["COD_Y_T"])
        return o

    def one(self, i): return self.agg([i])

def load_idc(dpr_paths, dss_path, d_from, d_to, day):
    ir = pd.concat([_csv(p) for p in dpr_paths], ignore_index=True)
    ir["IsParcel"] = ir.Product.astype(str).str.contains("parcel", case=False).astype(int)
    ir["Date"] = pd.to_datetime(ir.Date, format="%d-%m-%Y"); ir["Person"] = ir.Postman.astype(str).str.split().str.join(" ").str.title()
    ir = ir[(ir.Date >= pd.Timestamp(d_from)) & (ir.Date <= pd.Timestamp(d_to))]
    I = ir.groupby(["Date", "Person", "IsParcel"], as_index=False)[["Invoiced", "Returned", "Deposited", "Redirected"]].sum()
    s = _csv(dss_path); s["Date"] = pd.to_datetime(s["Invoiced Date"], format="%d-%m-%Y", errors="coerce")
    s["Person"] = s["Postman Name"].astype(str).str.split().str.join(" ").str.title()
    s = s[(s.Date >= pd.Timestamp(d_from)) & (s.Date <= pd.Timestamp(d_to))]
    S = s.groupby(["Date", "Person"], as_index=False)[["PDMS Invoiced Count", "DSS Invoiced Count"]].sum(); S.columns = ["Date", "Person", "PDMS", "DSS"]
    day = pd.Timestamp(day); rows = []
    for p in sorted(set(I.Person) | set(S.Person)):
        a = I[I.Person == p]; ad = a[a.Date == day]; ap = a[a.IsParcel == 1]; b = S[S.Person == p]; bd = b[b.Date == day]
        r = Metrics._r
        rows.append(dict(Person=p, inv=a.Invoiced.sum(), dep=a.Deposited.sum(), del_all=r(a.Invoiced.sum() - a.Deposited.sum(), a.Invoiced.sum()),
                         del_day=r(ad.Invoiced.sum() - ad.Deposited.sum(), ad.Invoiced.sum()),
                         pinv=ap.Invoiced.sum(), pdel=r(ap.Invoiced.sum() - ap.Deposited.sum(), ap.Invoiced.sum()),
                         dss=r(b.DSS.sum(), b.PDMS.sum()), dss_day=r(bd.DSS.sum(), bd.PDMS.sum()),
                         rts=r(a.Returned.sum(), a.Invoiced.sum()), red=r(a.Redirected.sum(), a.Invoiced.sum())))
    P = pd.DataFrame(rows)
    tot = dict(inv=I.Invoiced.sum(), dep=I.Deposited.sum())
    Id = I[I.Date == day]; Ip = I[I.IsParcel == 1]; Sd = S[S.Date == day]; r = Metrics._r
    T = dict(del_all=r(I.Invoiced.sum() - I.Deposited.sum(), I.Invoiced.sum()), del_day=r(Id.Invoiced.sum() - Id.Deposited.sum(), Id.Invoiced.sum()),
             pinv=Ip.Invoiced.sum(), pdel=r(Ip.Invoiced.sum() - Ip.Deposited.sum(), Ip.Invoiced.sum()), dss=r(S.DSS.sum(), S.PDMS.sum()),
             dss_day=r(Sd.DSS.sum(), Sd.PDMS.sum()), rts=r(I.Returned.sum(), I.Invoiced.sum()), red=r(I.Redirected.sum(), I.Invoiced.sum()))
    return P, T
