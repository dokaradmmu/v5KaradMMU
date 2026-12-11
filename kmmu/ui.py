"""Shared Streamlit helpers for KaradMMU pages."""
import io, os, json, hashlib, tempfile, datetime as dt
import pandas as pd
import streamlit as st
from . import VERSION
from .validate import sort_findings, has_errors, to_frame, Finding

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TEMPLATE = os.path.join(ROOT, "assets", "daily_template.xlsx")
LOGO = os.path.join(ROOT, "assets", "logo.png")
ICON = {"error": "❌", "warning": "⚠️", "info": "ℹ️", "pass": "✅"}


def header(title, sub=""):
    st.markdown(f"## {title}")
    st.caption(f"KaradMMU v{VERSION}  ·  Karad Division, Department of Posts" + (f"  ·  {sub}" if sub else ""))


def save_upload(f, tmp):
    """Write an uploaded file to the run's temp dir; return its path (None if no file)."""
    if f is None: return None
    p = os.path.join(tmp, f"{abs(hash(f.name + str(f.size)))}_{f.name}")
    with open(p, "wb") as o: o.write(f.getbuffer())
    return p


def uploader(label, key, types=("csv",), multiple=False, help=None):
    return st.file_uploader(label, type=list(types), key=key, accept_multiple_files=multiple, help=help)


def digest(parts):
    """Fingerprint of every input (dates, rules, file bytes) so a stale report can be detected."""
    h = hashlib.md5()
    for p in parts:
        if hasattr(p, "getbuffer"): h.update(bytes(p.getbuffer()))
        elif isinstance(p, (list, tuple)): h.update(digest(p).encode())
        else: h.update(repr(p).encode())
    return h.hexdigest()


def show_findings(fs, expanded_errors=True):
    fs = sort_findings(fs)
    n = {k: sum(1 for f in fs if f.level == k) for k in ICON}
    st.markdown(f"**Checks:** ❌ {n['error']} errors · ⚠️ {n['warning']} warnings · ℹ️ {n['info']} notes · ✅ {n['pass']} passed")
    for lv in ("error", "warning"):
        for f in [x for x in fs if x.level == lv]:
            (st.error if lv == "error" else st.warning)(f"**{f.title}**" + (f"\n\n{f.detail}" if f.detail else ""))
    rest = [f for f in fs if f.level in ("info", "pass")]
    if rest:
        with st.expander(f"Notes and passed checks ({len(rest)})"):
            for f in rest: st.markdown(f"{ICON[f.level]} **{f.title}**" + (f" — {f.detail}" if f.detail else ""))
    return fs


def log_buttons(fs, stem):
    df = to_frame(fs)
    c1, c2 = st.columns(2)
    c1.download_button("Validation log (CSV)", df.to_csv(index=False).encode("utf-8-sig"), f"{stem}_validation_log.csv", "text/csv")
    b = io.BytesIO()
    with pd.ExcelWriter(b, engine="openpyxl") as w: df.to_excel(w, index=False, sheet_name="Validation log")
    c2.download_button("Validation log (Excel)", b.getvalue(), f"{stem}_validation_log.xlsx",
                       "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


def thresholds(prefix, defaults):
    with st.expander("Defaulter thresholds (editable for this run)"):
        c = st.columns(2)
        d0 = c[0].number_input("D+0 defaulter below (%)", 50.0, 100.0, defaults["d0_def"] * 100, 0.5, key=prefix + "d0")
        ds = c[1].number_input("DSS defaulter below (%)", 50.0, 100.0, defaults["dss_def"] * 100, 0.5, key=prefix + "dss")
    return dict(d0_def=d0 / 100, dss_def=ds / 100)


def delivery(path, name, mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"):
    with open(path, "rb") as f: data = f.read()
    st.session_state.setdefault("_dl", {})
    return st.download_button(f"⬇ Download {name}", data, name, mime, type="primary")


def stale_notice(key, fp):
    """Show a notice if inputs changed after the last generated report."""
    last = st.session_state.get(key)
    if last and last != fp:
        st.warning("Inputs have changed since the report below was generated. Generate again to update it.")
        return True
    return False


# ---------------------------------------------------------------- one row per file: uploader + its own date pickers + live tick
from . import validate as V


def _probe(kind, path, label):
    """Read and schema-check a file once per upload; result cached for the session."""
    cache = st.session_state.setdefault("_probe", {}); k = (kind, path)
    if k in cache: return cache[k]
    if kind == "master":
        M, fs = V.read_master(path)
        res = (M is not None, f"{len(M)} offices" if M is not None else (next((f.title for f in fs if f.level == "error"), "unreadable")), None)
    else:
        d, fs = V.read_checked(kind, path, label)
        if d is None:
            e = next((f for f in fs if f.level == "error"), None); res = (False, (e.title + (" – " + e.detail if e.detail else "")) if e else "unreadable", None)
        else:
            rng = V.file_range(kind, d)
            res = (True, f"{len(d):,} rows" + (f", covers {rng[0]:%d %b} to {rng[1]:%d %b %Y}" if rng else ""), rng)
    cache[k] = res; return res


def slot(label, key, kind, mode, top, tmp, required=False, types=None):
    """mode 'range' (From/To), 'day' (one date) or 'none'. top = (from, to, single). Returns a dict describing the slot."""
    c = st.columns([5, 4, 5])
    f = c[0].file_uploader(label + ("" if required else " (optional)"), type=types or (["xlsx"] if kind == "master" else ["csv"]), key=key)
    path = save_upload(f, tmp); ok = msg = rng = None
    if path: ok, msg, rng = _probe(kind, path, label)
    d0 = d1 = None
    if mode != "none":
        dflt = rng if (rng and kind in V.DATED) else (pd.Timestamp(top[0]).date(), pd.Timestamp(top[1]).date())
        dflt = tuple(pd.Timestamp(x).date() for x in dflt)
        if mode == "range":
            a, b = c[1].columns(2)
            d0 = a.date_input("From", dflt[0], key=f"{key}_f_{dflt[0]}_{dflt[1]}", format="DD/MM/YYYY")
            d1 = b.date_input("To", dflt[1], key=f"{key}_t_{dflt[0]}_{dflt[1]}", format="DD/MM/YYYY")
        else:
            dd = pd.Timestamp(top[2]).date()
            d0 = c[1].date_input("Date", dd, key=f"{key}_d_{dd}", format="DD/MM/YYYY")
    if not path: c[2].markdown("<br>" + ("⬜ **Not uploaded** (required)" if required else "⬜ not uploaded"), unsafe_allow_html=True)
    elif ok: c[2].markdown(f"<br>✅ **Looks right** – {msg}", unsafe_allow_html=True)
    else: c[2].markdown(f"<br>❌ **{msg}**", unsafe_allow_html=True)
    fs = []
    if path and ok and mode != "none": fs = V.check_declared(label, kind, mode, d0, d1, top, rng)
    return dict(path=path, file=f, label=label, ok=ok, required=required, d0=d0, d1=d1, findings=fs)


def ready_strip(slots):
    ups = [s for s in slots if s["path"]]; good = [s for s in ups if s["ok"] and not any(x.level == "error" for x in s["findings"])]
    miss = [s["label"] for s in slots if not s["path"]]
    st.markdown(f"**{len(good)} of {len(slots)} files ready**" + (f" · not uploaded: {', '.join(miss)}" if miss else ""))
