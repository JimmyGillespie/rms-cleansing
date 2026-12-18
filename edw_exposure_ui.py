"""
Property exposure  -  Streamlit front end for edw_exposure.py
=============================================================
Runs inside the RMS Cleansing app (app.py, page "Exposure"):  edw_exposure_ui.run(embedded=True, edw_source=...)
or on its own while developing:                                 streamlit run edw_exposure_ui.py

Optional environment variables (Posit Connect "Vars"):
    EDW_PATH    a file (xlsx / csv / parquet) opened automatically on start
    STORE_DIR   a folder that survives restarts: every extract loaded is kept there, so it reopens instantly and can be compared later
"""
from __future__ import annotations

import concurrent.futures as cf
import hashlib
import io
import json
import os
import pickle
import threading
import time
from pathlib import Path

import altair as alt
import numpy as np
import pandas as pd
import pydeck as pdk
import streamlit as st

import edw_exposure as ex

EMBED = False                      # True when the dashboard runs as a page of the RMS Cleansing app (no sidebar, no st.navigation)

# ----------------------------------------------------------------------------------------------------------------------
# design tokens
#   ink navy #12284C (brand, headings, sidebar) · paper #FFFFFF · survey grey #F2F4F7 · rule #D7DDE5 · text #18202B / muted #5D6B7E
#   data: validated categorical slots in fixed order, one-hue blue ramp, red / blue diverging pair, reserved status colours
#   type: Barlow (text) and Barlow Semi Condensed (headings, figures), tabular numerals
# ----------------------------------------------------------------------------------------------------------------------
INK, RULE, MUTED = "#12284C", "#D7DDE5", "#5D6B7E"
SERIES = ["#257de0", "#f47230", "#00b894", "#f2a600", "#ee7fac", "#008a17", "#6a4ce2", "#ec4647"]
OTHER = "#b8bfc9"
BLUE_RAMP = ["#cce3fd", "#9dc8f7", "#6aabf1", "#338ced", "#2370cd", "#1757ac", "#0e3d7e"]
STATUS = {"Critical": "#dc3c3d", "Major": "#f18a59", "Minor": "#fbb315", "Good": "#0aac23"}
SEV_ICON = {"Critical": ":material/error:", "Major": ":material/warning:", "Minor": ":material/info:"}
SEV_TEXT = {"Critical": "🔴 Critical", "Major": "🟠 Major", "Minor": "🟡 Minor"}
TEXT, TEXT2, GRID = "#18202B", MUTED, "#E6EAF0"
FONT = "Barlow, Segoe UI, sans-serif"
FONT_FIG = "Barlow Semi Condensed, Barlow, Segoe UI, sans-serif"
GEO_COLOURS = {"Point / parcel": SERIES[0], "Street (exact)": SERIES[2], "Street (interpolated)": SERIES[3], "Area (ZIP / city)": SERIES[1], "No match code": SERIES[4]}

_FONT_FACES = "".join(f"@font-face {{font-family: '{fam}'; src: url('app/static/{fn}.woff2') format('woff2'); font-weight: {w}; font-display: swap;}}"
                      for fam, fn, w in (("Barlow", "Barlow-Regular", 400), ("Barlow", "Barlow-Medium", 500), ("Barlow", "Barlow-SemiBold", 600),
                                         ("Barlow Semi Condensed", "BarlowSemiCondensed-Medium", 500), ("Barlow Semi Condensed", "BarlowSemiCondensed-SemiBold", 600)))
_PAGE_CSS = f"""<style>
.block-container {{padding-top: 3.6rem; max-width: 1500px;}}
h1, h2, h3 {{letter-spacing: -0.005em; color: {INK};}}
[data-testid="stCaptionContainer"] p {{color: {MUTED};}}
/* figures: tabular, semi-condensed */
[data-testid="stMetricValue"], [data-testid="stMetricValue"] div {{font-family: {FONT_FIG}; font-weight: 600; font-size: 1.85rem; color: {INK};
  font-variant-numeric: tabular-nums; line-height: 1.15;}}
[data-testid="stMetricLabel"] p {{font-size: .86rem; color: {MUTED}; font-weight: 500;}}
[data-testid="stMetricDelta"] {{font-size: .82rem;}}
/* metrics read as a ledger: a hairline to the left of each figure, no boxes */
[data-testid="stMetric"] {{border-left: 1px solid {RULE}; padding: 2px 0 4px 14px; background: none;}}
/* page header */
.ex-head {{display: flex; flex-wrap: wrap; align-items: baseline; gap: 6px 28px; margin: -0.4rem 0 1.1rem 0; padding-bottom: .65rem; border-bottom: 1px solid {RULE};}}
.ex-head span {{font-size: .86rem; color: {MUTED};}}
.ex-head b {{font-weight: 600; color: {TEXT};}}
.ex-filters {{font-size: .86rem; color: {MUTED}; margin: -0.6rem 0 1rem 0;}}
.ex-filters b {{color: {INK}; font-weight: 600;}}
/* the overview statement: the one large typographic moment */
.ex-statement {{font-family: {FONT_FIG}; font-weight: 500; font-size: clamp(1.7rem, 2.5vw, 2.6rem); line-height: 1.14; color: {INK};
  max-width: 24ch; margin: .2rem 0 1.2rem 0; font-variant-numeric: tabular-nums;}}
.ex-sub {{font-size: 1.02rem; color: {MUTED}; max-width: 62ch; line-height: 1.5;}}
.ex-note {{font-size: .9rem; color: {MUTED}; line-height: 1.5; max-width: 60ch;}}
.ex-saved {{display: grid; grid-template-columns: 1fr auto; gap: 2px 16px; padding: 10px 0; border-top: 1px solid {RULE};}}
.ex-saved .n {{font-weight: 600; color: {TEXT};}}
.ex-saved .m {{font-size: .86rem; color: {MUTED};}}
/* sidebar */
section[data-testid="stSidebar"] .ex-brand {{font-family: {FONT_FIG}; font-weight: 600; font-size: 1.35rem; color: #fff; margin: 0 0 .1rem 0;}}
section[data-testid="stSidebar"] .ex-ds {{font-size: .86rem; color: #C9D5E6; line-height: 1.45; margin-bottom: .4rem;}}
section[data-testid="stSidebar"] .ex-ds b {{color: #fff; font-weight: 600;}}
section[data-testid="stSidebar"] hr {{border-color: #2D4A7A;}}
/* figures in tables */
[data-testid="stDataFrame"] {{font-variant-numeric: tabular-nums;}}
:focus-visible {{outline: 2px solid #257de0 !important; outline-offset: 2px;}}
@media (max-width: 760px) {{ .ex-statement {{max-width: none;}} .block-container {{padding-top: 2.4rem;}} }}
</style>"""
_EMBED_CSS = f"""<style>
.ex-bar {{display: flex; flex-wrap: wrap; gap: 4px 22px; font-size: .88rem; color: {MUTED}; padding: 2px 0 6px 0;}}
.ex-bar b {{color: {TEXT}; font-weight: 600;}}
.ex-root h2, .ex-root h3 {{font-family: {FONT_FIG};}}
</style>"""


def _inject_css():
    """Fonts are served from ./static (needs [server] enableStaticServing = true). In the RMS Cleansing app only the dashboard's own classes are styled,
    so the host's pages keep their look; on its own the whole page is styled."""
    css = _PAGE_CSS if not EMBED else _PAGE_CSS.replace(".block-container {{padding-top: 3.6rem; max-width: 1500px;}}", "") + _EMBED_CSS
    if EMBED:                                    # the host owns the page layout and the sidebar
        css = "\n".join(ln for ln in css.split("\n") if not ln.startswith((".block-container", "section[data-testid=\"stSidebar\"]", "@media")))
    st.markdown(css.replace("<style>", "<style>" + _FONT_FACES, 1), unsafe_allow_html=True)      # one block: markdown ends an HTML block at its first </style>


def esc(s) -> str:
    return str(s).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace("$", "&#36;")


# ----------------------------------------------------------------------------------------------------------------------
# data: every extract is prepared once, then kept (in this process for everyone, and in STORE_DIR across restarts)
# ----------------------------------------------------------------------------------------------------------------------
_MEM: dict = {}                    # sig -> prepared frame, shared by every session of this app process
_MEM_LOCK = threading.Lock()
_MEM_MAX = 4


def _store() -> Path | None:
    p = os.environ.get("STORE_DIR")
    if not p:
        return None
    q = Path(p) / "edw_exposure_cache"
    try:
        q.mkdir(parents=True, exist_ok=True)
        return q
    except OSError:
        return None


def _pkl(sig) -> Path | None:
    s = _store()
    return s / f"{sig}_{ex.VERSION}.pkl" if s else None


def _mem_put(sig, d):
    with _MEM_LOCK:
        _MEM[sig] = d
        while len(_MEM) > _MEM_MAX:
            _MEM.pop(next(iter(_MEM)))


def open_saved(sig):
    """A prepared extract from memory or STORE_DIR, or None."""
    if sig in _MEM:
        return _MEM[sig]
    fr = st.session_state.get("snap_frames", {})
    if sig in fr:
        return fr[sig]
    f = _pkl(sig)
    if f and f.exists():
        try:
            d = pickle.loads(f.read_bytes())
            _mem_put(sig, d)
            return d
        except Exception:
            return None
    return None


def _timer(fut, bar, label, estimate):
    """Move a progress bar on elapsed time while a blocking step runs in a thread (the Excel reader cannot report progress)."""
    t0 = time.time()
    while not fut.done():
        el = time.time() - t0
        bar.progress(min(0.95, el / max(estimate, 1)), text=f"{label}: {el:,.0f} s of about {estimate:,.0f} s")
        time.sleep(0.25)
    return fut.result()


def load_new(data: bytes | None, name: str, sig: str, raw: pd.DataFrame | None = None):
    """Read, prepare and keep a new extract, showing each stage. Returns the prepared frame. raw: an already-read frame (the file loaded on the AmTrust EDW page)."""
    is_xl = name.lower().endswith((".xlsx", ".xlsm", ".xlsb", ".xls"))
    t0 = time.time()
    with st.status(f"Opening {name}", expanded=True) as box:
        if raw is None:
            mb = len(data) / 1e6
            est = ex.excel_seconds(len(data)) if is_xl else max(1.0, mb / 40)
            st.write(f"Reading {mb:,.0f} MB. Only the {len(ex.USED_COLUMNS)} columns the dashboard uses are read.")
            bar = st.progress(0.0)
            with cf.ThreadPoolExecutor(1) as pool:
                raw = _timer(pool.submit(ex.read_edw, data, name), bar, "Reading", est)
            t1 = time.time()
            bar.progress(1.0, text=f"Read {len(raw):,} rows in {t1 - t0:,.0f} s")
        else:
            raw = raw[[c for c in raw.columns if str(c).strip() in set(ex.USED_COLUMNS)]].copy()
            raw.columns = [str(c).strip() for c in raw.columns]
            t1 = time.time()
        st.write("Working out values, geocode precision, distance to coast, hazard bands and data-quality checks.")
        bar2 = st.progress(0.0)
        rd_name = None if "ReportDate" in raw.columns else ex.report_date_from_name(name)
        d = ex.prepare(raw, report_date=rd_name, progress=lambda m, f=None: bar2.progress(min(float(f or 0), 1.0), text=m))
        if rd_name is not None:
            d.attrs["report_date_source"] = "file name"
        t2 = time.time()
        d.attrs.update(source=name, raw_columns=len(raw.columns), timings={"read": t1 - t0, "prepare": t2 - t1})
        fast = ex.to_parquet_bytes(raw) if (data is not None and not name.lower().endswith(".parquet")) else None
        del raw
        f = _pkl(sig)
        if f:
            try:
                tmp = f.with_suffix(".tmp")
                tmp.write_bytes(pickle.dumps(d, protocol=5))
                tmp.replace(f)
                if fast:
                    (f.parent / f"{sig}_fast.parquet").write_bytes(fast)
            except OSError:
                pass
        if fast:
            st.session_state.setdefault("fast", {})[sig] = fast
        box.update(label=f"Opened {name} in {time.time() - t0:,.0f} s", state="complete", expanded=False)
    _mem_put(sig, d)
    return d


def fast_copy(sig):
    fc = st.session_state.get("fast", {}).get(sig)
    if fc is None and _store() and (_store() / f"{sig}_fast.parquet").exists():
        fc = (_store() / f"{sig}_fast.parquet").read_bytes()
    return fc


def activate(sig, d):
    """Make an extract the open one. Its id goes in the address (?x=...), so a refresh or a shared link reopens it."""
    st.session_state["sig"] = sig
    if not EMBED:
        st.query_params["x"] = sig[:12]
    register_snapshot(sig, d)


# ----------------------------------------------------------------------------------------------------------------------
# snapshots: the list of extracts that can be reopened and compared
# ----------------------------------------------------------------------------------------------------------------------
def _meta(sig, d):
    rd = d.attrs.get("report_date")
    return {"sig": sig, "name": d.attrs.get("source", ""), "report_date": rd.strftime("%Y-%m-%d") if rd is not None else "", "rows": len(d), "layout": d.attrs.get("layout", ""),
            "tiv": float(d["TIV"].sum()), "loaded": pd.Timestamp.now().strftime("%Y-%m-%d %H:%M")}


def _index_file():
    s = _store()
    return s / "snapshots.json" if s else None


def _read_index() -> dict:
    f = _index_file()
    if f and f.exists():
        try:
            return json.loads(f.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            return {}
    return {}


def register_snapshot(sig, d):
    ss = st.session_state
    ss.setdefault("snap_frames", {})[sig] = d
    m = _meta(sig, d)
    ss.setdefault("snap_meta", {})[sig] = m
    f = _index_file()
    if f:
        idx = _read_index()
        if sig not in idx:
            idx[sig] = m
            try:
                tmp = f.with_suffix(".tmp")
                tmp.write_text(json.dumps(idx, indent=1), encoding="utf-8")
                tmp.replace(f)
            except OSError:
                pass


def list_snapshots() -> list:
    """Known extracts, newest report date first: this session's plus those saved in STORE_DIR whose prepared copy still exists."""
    allm = {k: v for k, v in _read_index().items() if _pkl(k) and _pkl(k).exists()}
    allm.update(st.session_state.get("snap_meta", {}))
    return sorted(allm.values(), key=lambda m: (m.get("report_date", ""), m.get("loaded", "")), reverse=True)


def get_snapshot(sig):
    d = open_saved(sig)
    if d is None:
        raise FileNotFoundError(sig)
    return d


def _date_long(s):
    try:
        t = pd.Timestamp(s)
        return f"{t.day} {t:%b %Y}"
    except Exception:
        return s or "no report date"


def snap_label(m):
    lay = {"full": "full", "condensed": "condensed"}.get(m.get("layout", ""), "")
    return f"{_date_long(m.get('report_date'))}: {m['name']}, {m['rows']:,} buildings, {ex.fmt_money(m['tiv'])}" + (f" ({lay})" if lay else "")


# ----------------------------------------------------------------------------------------------------------------------
# landing: load or reopen an extract
# ----------------------------------------------------------------------------------------------------------------------
EDW_SOURCE = None                  # (name, DataFrame, signature) of the file loaded on the host's AmTrust EDW page, when there is one


def landing():
    if not EMBED:
        st.title("Property exposure")
    st.markdown("<p class='ex-sub'>Load the Property EDW extract to map the book, find accumulations, check data quality and see what changed since last month. "
                "Either layout works: the full extract (all columns) or the condensed CPP rollup.</p>", unsafe_allow_html=True)
    left, right = st.columns([1.35, 1], gap="large")
    with left:
        if EDW_SOURCE is not None:
            nm, frame, sg = EDW_SOURCE
            if st.button(f"Use the file loaded on the AmTrust EDW page: {nm} ({len(frame):,} rows)", icon=":material/arrow_forward:", type="primary", key="land_edw"):
                d = open_saved(sg)
                try:
                    d = d if d is not None else load_new(None, nm, sg, raw=frame)
                except ex.EdwSchemaError as e:
                    st.error(str(e), icon=":material/error:")
                    return
                activate(sg, d)
                st.rerun()
            st.caption("Or load another extract:")
        up = st.file_uploader("Load an EDW extract", type=["xlsx", "xlsm", "csv", "txt", "parquet"], key="land_up",
                              help="The full Property EDW extract or the condensed CPP rollup, as Excel, CSV or Parquet. Without a ReportDate column, a date in the "
                                   "file name (20261214, 2026-12, Dec 2026) is used as the report date.")
        st.markdown(
            "<p class='ex-note'>A 130,000-row Excel file takes about 25 seconds the first time. CSV takes about 3 seconds and Parquet about 1. "
            "After the first load the extract is kept, so it opens instantly from the list on the right.</p>", unsafe_allow_html=True)
        if up is not None:
            data = up.getvalue()
            sig = hashlib.md5(data).hexdigest()
            d = open_saved(sig)
            try:
                d = d if d is not None else load_new(data, up.name, sig)
            except ex.EdwSchemaError as e:
                st.error(str(e), icon=":material/error:")
                return
            activate(sig, d)
            st.rerun()
    with right:
        st.subheader("Saved extracts")
        snaps = list_snapshots()
        if not snaps:
            st.markdown("<p class='ex-note'>Nothing saved yet. Extracts you load appear here" +
                        (" and stay available after a restart." if _store() else " for this session. Set STORE_DIR on the server to keep them for good.") + "</p>",
                        unsafe_allow_html=True)
        for m in snaps[:8]:
            c1, c2 = st.columns([4, 1], vertical_alignment="center")
            c1.markdown(f"<div class='ex-saved'><div><div class='n'>{esc(_date_long(m.get('report_date')))}</div>"
                        f"<div class='m'>{esc(m['name'])}<br>{m['rows']:,} buildings, {esc(ex.fmt_money(m['tiv']))} TIV"
                        f"{', ' + esc(ex.LAYOUT_PHRASE.get(m.get('layout', ''), '').replace('the ', '', 1)) if m.get('layout') else ''}</div></div></div>", unsafe_allow_html=True)
            if c2.button("Open", key=f"open_{m['sig']}", use_container_width=True):
                d = open_saved(m["sig"])
                if d is None:
                    st.error("That saved copy is no longer available. Load the file again.", icon=":material/error:")
                else:
                    activate(m["sig"], d)
                    st.rerun()


def current_data():
    """The active extract, or None (then the landing screen shows). EDW_PATH opens a file on a session's first run."""
    ss = st.session_state
    if ss.get("sig"):
        d = open_saved(ss["sig"])
        if d is not None:
            if not EMBED and st.query_params.get("x") != ss["sig"][:12]:
                st.query_params["x"] = ss["sig"][:12]
            return d
        ss.pop("sig", None)
    want = None if EMBED else st.query_params.get("x")
    if want and not ss.get("x_tried"):
        ss["x_tried"] = True
        for m in list_snapshots() + [{"sig": k} for k in list(_MEM)]:
            if m["sig"].startswith(want):
                d = open_saved(m["sig"])
                if d is not None:
                    activate(m["sig"], d)
                    return d
    p = os.environ.get("EDW_PATH")
    if p and Path(p).exists() and not ss.get("edw_path_done"):
        ss["edw_path_done"] = True
        data = Path(p).read_bytes()
        sig = hashlib.md5(data).hexdigest()
        d = open_saved(sig)
        if d is None:
            try:
                d = load_new(data, Path(p).name, sig)
            except ex.EdwSchemaError as e:
                st.error(str(e), icon=":material/error:")
                return None
        activate(sig, d)
        return d
    return None


# ----------------------------------------------------------------------------------------------------------------------
# filters (sidebar) and the page header
# ----------------------------------------------------------------------------------------------------------------------
MAIN_FILTERS = ["Profit centre", "Sales region", "State", "Product", "Segment", "Business"]
MORE_FILTERS = ["Distribution", "Company", "LOB", "Construction", "TIV band", "Geocode", "Coast band", "Underwriter", "Agent", "Occupancy", "Year built",
                "Sprinklered", "PPC", "Wind tier", "DQ band"]


def _options(d, col):
    c = d[col]
    if str(c.dtype) == "category":
        present = set(c.unique().astype(str))
        return [x for x in c.cat.categories.astype(str) if x in present]
    return sorted(c.astype(str).unique())


def _change_extract():
    st.session_state.pop("sig", None)
    st.session_state["edw_path_done"] = True
    if not EMBED:
        st.query_params.clear()


def _rd_text(d):
    rd = d.attrs.get("report_date")
    s = f"{rd.day} {rd:%b %Y}" if rd is not None else "not given"
    return s + (" (from the file name)" if d.attrs.get("report_date_source") == "file name" else "")


def sidebar_filters(d) -> dict:
    """The dataset and the filters: in the sidebar on its own, in a 'Filter the book' panel above the pages inside the RMS Cleansing app."""
    f = {}
    if EMBED:
        n_on = st.session_state.get("xs_nf", 0)                                     # filters active on the last run
        box = st.expander(f"Filter the book ({n_on} active)" if n_on else "Filter the book", icon=":material/filter_alt:", expanded=False)
    else:
        box = st.sidebar
    with box:
        if not EMBED:
            st.markdown("<div class='ex-brand'>Property exposure</div>", unsafe_allow_html=True)
            st.markdown(f"<div class='ex-ds'><b>{esc(d.attrs.get('source', ''))}</b><br>{esc(ex.LAYOUTS.get(d.attrs.get('layout'), ''))}<br>Report date {esc(_rd_text(d))}"
                        f"<br>{len(d):,} buildings</div>", unsafe_allow_html=True)
            st.button("Change extract", icon=":material/swap_horiz:", use_container_width=True, key="chg", on_click=_change_extract)
            st.divider()
            st.markdown("**Filter the book**")
        cols = st.columns(3) if EMBED else [st.container()] * 3
        for i, c in enumerate(MAIN_FILTERS):
            f[c] = cols[i % 3].multiselect(ex.DIM_LABEL.get(c, c), _options(d, c), key=f"f_{c}", placeholder="All")
        with st.expander("More filters", icon=":material/tune:"):
            cols2 = st.columns(3) if EMBED else [st.container()] * 3
            for i, c in enumerate(MORE_FILTERS):
                f[c] = cols2[i % 3].multiselect(ex.DIM_LABEL.get(c, c), _options(d, c), key=f"f_{c}", placeholder="All")
            mx = float(d["TIV"].max() or 1)
            lo, hi = st.select_slider("Building TIV", options=[0, 1e5, 2.5e5, 5e5, 1e6, 2.5e6, 5e6, 1e7, 2.5e7, 5e7, 1e8, max(mx, 1e8 + 1)],
                                      value=(0, max(mx, 1e8 + 1)), format_func=lambda v: ex.fmt_money(v) if v < 1e8 + 1 else "Max", key="f_tiv")
            if (lo, hi) != (0, max(mx, 1e8 + 1)):
                f["tiv"] = (lo, hi)
            f["precise_only"] = st.toggle("Street or point geocodes only", key="f_precise", help="Leaves out area-level (ZIP or city centroid) geocodes and rows without coordinates.")
        f["text"] = st.text_input("Search policy, insured or address", key="f_text", placeholder="WPP2012 or Main St")
        if any(v for k, v in f.items()) and st.button("Clear filters", icon=":material/filter_alt_off:", use_container_width=True):
            for k in list(st.session_state):
                if k.startswith("f_"):
                    del st.session_state[k]
            st.rerun()
    out = {k: v for k, v in f.items() if v}
    st.session_state["xs_nf"] = len(out)
    return out


def page_header(title, x, f, intro=None):
    """Title, one line on what the page is for, and the active selection."""
    if EMBED:
        st.subheader(title)
    else:
        st.title(title)
    if intro:
        st.markdown(f"<p class='ex-sub'>{intro}</p>", unsafe_allow_html=True)
    sel = "the whole book" if not f else esc(ex.describe_filters(f))
    st.markdown(f"<div class='ex-head'><span>Showing <b>{sel}</b></span><span><b>{len(x):,}</b> buildings</span>"
                f"<span><b>{esc(ex.fmt_money(x['TIV'].sum()))}</b> TIV</span></div>", unsafe_allow_html=True)


# ----------------------------------------------------------------------------------------------------------------------
# chart helpers
# ----------------------------------------------------------------------------------------------------------------------
def _theme(ch, height=None):
    if height:
        ch = ch.properties(height=height)
    return (ch.configure_axis(labelFontSize=12, titleFontSize=12, labelColor=TEXT2, titleColor=TEXT2, gridColor=GRID, domain=False, tickColor=GRID)
              .configure_view(stroke=None).configure_legend(labelFontSize=11, titleFontSize=11, orient="top", direction="horizontal", labelColor=TEXT, symbolType="square")
              .configure(font=FONT))


def _unit(vmax):
    for div, suf in ((1e9, "bn"), (1e6, "m"), (1e3, "k")):
        if vmax >= div * 1.5:
            return div, suf
    return 1.0, ""


MONEY = {"TIV", "Premium", "Avg TIV", "TIV affected"}


def bar(summary: pd.DataFrame, cat: str, measure: str = "TIV", height=None, ordered=False, highlight=None, n_labels=True, sort_desc=True):
    """Horizontal bars: thin, rounded data-end, direct value labels, one hue (unknown / other in grey), hover tooltip."""
    s = summary.copy()
    if not len(s):
        st.info("Nothing to show for the current filters.", icon=":material/info:")
        return
    vmax = float(s[measure].max() or 0)
    div, suf = _unit(vmax) if measure in MONEY else (1.0, "")
    s["_v"] = s[measure] / div
    s["_lab"] = s[measure].map(ex.fmt_money) if measure in MONEY else s[measure].map(lambda v: f"{v:,.0f}" if measure in ("Locations", "Policies") else f"{v:,.2f}")
    s["_tiv"] = s["TIV"].map(ex.fmt_money) if "TIV" in s else ""
    s["_prem"] = s["Premium"].map(ex.fmt_money) if "Premium" in s else ""
    order = list(s[cat]) if ordered or not sort_desc else list(s.sort_values(measure, ascending=False)[cat])
    order = [o for o in order if o != "All others"] + [o for o in order if o == "All others"]
    grey = [x for x in s[cat] if str(x) in ("Unknown", "No value", "All others", "Not scored", "No valuation", "Not supplied", "No coordinates", "No match code")]
    col = alt.condition(alt.FieldOneOfPredicate(field=cat, oneOf=grey), alt.value(OTHER), alt.value(highlight or SERIES[0])) if grey else alt.value(highlight or SERIES[0])
    tip = [alt.Tooltip(f"{cat}:N", title=ex.DIM_LABEL.get(cat, cat))]
    for c, t in (("Locations", "Locations"), ("Policies", "Policies")):
        if c in s:
            tip.append(alt.Tooltip(f"{c}:Q", format=",.0f", title=t))
    if "TIV" in s:
        tip += [alt.Tooltip("_tiv:N", title="TIV")]
    if "% of TIV" in s:
        tip += [alt.Tooltip("% of TIV:Q", format=".1f", title="% of TIV")]
    if "Premium" in s:
        tip += [alt.Tooltip("_prem:N", title="Premium")]
    if "Rate per $100" in s:
        tip += [alt.Tooltip("Rate per $100:Q", format=".3f", title="Rate per $100")]
    if "DQ score" in s:
        tip += [alt.Tooltip("DQ score:Q", format=".0f", title="DQ score (TIV-weighted)")]
    h = height or (30 * len(s) + 58)
    base = alt.Chart(s).encode(y=alt.Y(f"{cat}:N", sort=order, title=None, axis=alt.Axis(labelLimit=230, labelOverlap=False)),
                               x=alt.X("_v:Q", title=f"{measure} (${suf})" if suf else (f"{measure} ($)" if measure in MONEY else measure),
                                       axis=alt.Axis(format=",.1f" if suf else ",.0f", tickCount=5), scale=alt.Scale(domain=[0, float(s["_v"].max() or 1) * 1.18], nice=False)),
                               tooltip=tip)
    bars = base.mark_bar(cornerRadiusEnd=4, size=16).encode(color=col)
    ch = bars + base.mark_text(align="left", dx=4, fontSize=11, color=TEXT2).encode(text="_lab:N") if n_labels else bars
    st.altair_chart(_theme(ch, h), use_container_width=True)


def heat(pv: pd.DataFrame, measure="TIV", height=None):
    """Matrix from ex.pivot (totals dropped), one-hue ramp, numbers on the cells, hover per cell."""
    rows = pv.columns[0]
    m = pv[pv[rows].astype(str) != "Total"].drop(columns=["Total"], errors="ignore")
    long = m.melt(id_vars=rows, var_name="col", value_name="v")
    if not len(long) or long["v"].max() <= 0:
        st.info("Nothing to show for the current filters.", icon=":material/info:")
        return
    div, suf = _unit(long["v"].max()) if measure in MONEY else (1.0, "")
    long["val"] = long["v"] / div
    long["lab"] = long["val"].map(lambda v: "" if v == 0 else (f"{v:,.1f}" if v < 100 else f"{v:,.0f}"))
    long["tip"] = long["v"].map(ex.fmt_money) if measure in MONEY else long["v"].map(lambda v: f"{v:,.0f}")
    ro, co = list(dict.fromkeys(m[rows].astype(str))), [c for c in m.columns if c != rows]
    hgt = height or max(160, 28 * len(ro) + 50)
    b = alt.Chart(long).encode(x=alt.X("col:N", sort=co, title=None, axis=alt.Axis(labelAngle=-35 if (len(co) > 4 or max(len(str(c)) for c in co) > 12) else 0, orient="top", labelLimit=140, labelOverlap=False, labelAlign="left" if (len(co) > 4 or max(len(str(c)) for c in co) > 12) else "center")),
                               y=alt.Y(f"{rows}:N", sort=ro, title=None, axis=alt.Axis(labelLimit=220, labelOverlap=False)),
                               tooltip=[alt.Tooltip(f"{rows}:N"), alt.Tooltip("col:N", title="Column"), alt.Tooltip("tip:N", title=measure)])
    rect = b.mark_rect(cornerRadius=3, stroke="#ffffff", strokeWidth=2).encode(color=alt.Color("val:Q", scale=alt.Scale(range=BLUE_RAMP[:6]), legend=None))
    txt = b.mark_text(fontSize=10.5).encode(text="lab:N", color=alt.condition(alt.datum.val > float(long["val"].max()) * .5, alt.value("#ffffff"), alt.value(TEXT)))
    st.altair_chart(_theme(rect + txt, hgt), use_container_width=True)
    if suf:
        st.caption(f"Cells in ${suf}.")


def money_cols(cols, fmt="localized"):
    return {c: st.column_config.NumberColumn(f"{c} ($)", format=fmt, step=1) for c in cols}


def table(df, money=("TIV", "Premium", "Avg TIV", "TIV affected", "Largest", "Building", "Contents", "BI"), pct=(), height=None, key=None):
    cfg = money_cols([c for c in money if c in df.columns])
    for c in pct:
        if c in df.columns:
            cfg[c] = st.column_config.NumberColumn(c, format="%.1f%%")
    for c in ("DQ score", "Avg DQ score (TIV-weighted)"):
        if c in df.columns:
            cfg[c] = st.column_config.ProgressColumn(c, min_value=0, max_value=100, format="%.0f")
    for c in df.columns:
        if str(df[c].dtype).startswith("datetime64"):
            cfg[c] = st.column_config.DateColumn(c, format="YYYY-MM-DD")
    for c in ("Rate per $100",):
        if c in df.columns:
            cfg[c] = st.column_config.NumberColumn(c, format="%.3f")
    df = df.copy(deep=False)
    df.attrs = {}
    return st.dataframe(df, use_container_width=True, hide_index=True, column_config=cfg, height=height or "auto", key=key)


def kpis(items, per_row=4):
    for i in range(0, len(items), per_row):
        chunk = items[i:i + per_row]
        cols = st.columns(per_row)
        for c, (label, value, helptext) in zip(cols, chunk):
            c.metric(label, value, help=helptext)


def md(v) -> str:
    """Money for markdown / captions: '$' escaped so two amounts on one line are not read as LaTeX."""
    return ex.fmt_money(v).replace("$", "\\$")


def downloads(df: pd.DataFrame, base: str, key: str):
    """CSV straight away; Excel only when asked for (writing a big workbook on every rerun would slow the page down)."""
    c1, c2, _ = st.columns([1, 1, 4])
    c1.download_button("CSV", df.to_csv(index=False).encode("utf-8-sig"), f"{base}.csv", "text/csv", icon=":material/download:", key=key + "_csv", use_container_width=True)
    sk = f"xl_{key}"
    if c2.button("Excel", icon=":material/table_view:", key=key + "_mk", use_container_width=True):
        b = io.BytesIO()
        with pd.ExcelWriter(b, engine="openpyxl") as w:
            df.to_excel(w, index=False, sheet_name=base[:31])
        st.session_state[sk] = (base, b.getvalue())
    if st.session_state.get(sk, (None,))[0] == base:
        c2.download_button("Save .xlsx", st.session_state[sk][1], f"{base}.xlsx", icon=":material/download:", key=key + "_xlsx", use_container_width=True)


def filters_line(f):
    st.caption(":material/filter_alt: " + ex.describe_filters(f))


# ----------------------------------------------------------------------------------------------------------------------
# map helpers
# ----------------------------------------------------------------------------------------------------------------------
def _ramp(t: np.ndarray, alpha=225) -> list:
    stops = np.array([[int(h[i:i + 2], 16) for i in (1, 3, 5)] for h in BLUE_RAMP[1:]], float)
    pos = np.linspace(0, 1, len(stops))
    t = np.clip(np.nan_to_num(t), 0, 1)
    rgb = np.stack([np.interp(t, pos, stops[:, k]) for k in range(3)], 1)
    return np.concatenate([rgb, np.full((len(t), 1), alpha)], 1).astype(int).tolist()


def _hex_rgba(h, a=220):
    return [int(h[1:3], 16), int(h[3:5], 16), int(h[5:7], 16), a]


def _norm(v: pd.Series, scale: str):
    v = v.astype(float).clip(lower=0).fillna(0)
    mx = float(v.max()) or 1.0
    if scale == "quantile":
        return v.rank(pct=True, method="average")
    return (np.log1p(v) / np.log1p(mx)) if scale == "log" else (np.sqrt(v / mx) if scale == "sqrt" else v / mx)


def fit_view(lat, lon):
    lat, lon = np.asarray(lat, float), np.asarray(lon, float)
    ok = ~(np.isnan(lat) | np.isnan(lon))
    lat, lon = lat[ok], lon[ok]
    if not len(lat):
        return pdk.ViewState(latitude=38.5, longitude=-96, zoom=3.3)
    if len(lat) > 50:
        la0, la1 = np.percentile(lat, [3, 97])
        lo0, lo1 = np.percentile(lon, [3, 97])
    else:
        la0, la1, lo0, lo1 = lat.min(), lat.max(), lon.min(), lon.max()
    span = max(lo1 - lo0, (la1 - la0) * 1.6, 0.02)
    zoom = float(np.clip(np.log2(360 / span) - 0.3, 2.5, 14))
    return pdk.ViewState(latitude=float((la0 + la1) / 2), longitude=float((lo0 + lo1) / 2), zoom=zoom, pitch=0)


TOOLTIP_STYLE = {"backgroundColor": "#ffffff", "color": TEXT, "fontSize": "12.5px", "fontFamily": FONT, "lineHeight": "1.45", "border": "1px solid #dfe3e8", "borderRadius": "6px", "padding": "8px 10px",
                 "boxShadow": "0 2px 8px rgba(0,0,0,.12)"}


# ----------------------------------------------------------------------------------------------------------------------
# pages
# ----------------------------------------------------------------------------------------------------------------------
PAGES: dict = {}


def _go(key):
    st.session_state["xs_section"] = SECTION_TITLES[key]


def _link(key, label, icon=None, n=0):
    if EMBED:
        st.button(label, icon=icon, key=f"go_{key}_{n}", on_click=_go, args=(key,), type="tertiary" if hasattr(st, "segmented_control") else "secondary")
    elif key in PAGES:
        st.page_link(PAGES[key], label=label, icon=icon)


def page_overview(d, x, f):
    t = ex.totals(x)
    rd = d.attrs.get("report_date")
    if not len(x):
        page_header("Overview", x, f)
        st.info("No buildings match the filters. Clear one or more filters in the sidebar.", icon=":material/filter_alt_off:")
        return
    states = int(x["State"].astype(str).replace("Unknown", np.nan).dropna().nunique())
    where = "in the selection" if f else ("in " + (f"{states} states" if states > 1 else f"{states} state"))
    left, right = st.columns([1.05, 1], gap="large")
    with left:
        st.markdown(f"<div class='ex-statement'>{esc(ex.fmt_money(t['tiv']))} insured across {t['locations']:,} buildings on {t['policies']:,} policies {where}.</div>",
                    unsafe_allow_html=True)
        sub = (f"Report date {rd.day} {rd:%B %Y}. " if rd is not None else "") + f"Premium {ex.fmt_money(t['premium'])}, a rate of {t['rate']:.3f} per $100 of TIV."
        if f:
            sub += f" Filtered to {esc(ex.describe_filters(f))}."
        st.markdown(f"<p class='ex-sub'>{esc(sub)}</p>", unsafe_allow_html=True)
        c = ex.concentration(x)
        m1, m2 = st.columns(2)
        m1.metric("Largest state", f"{c['top_state']} {c['top_state_pct']:.0f}%", help="Share of TIV in the largest state")
        m2.metric("Ten largest policies", f"{c['top10_policies_pct']:.1f}%", help="Share of TIV")
        m3, m4 = st.columns(2)
        m3.metric("Largest building", ex.fmt_money(t["largest"]))
        m4.metric("Precisely geocoded", f"{t['precise']:.0f}%", help="Share of TIV geocoded to a point, parcel or street")
    with right:
        h = ex.hex_cells(x, 4)
        if len(h):
            h["colour"] = _ramp(_norm(h["TIV"], "quantile").to_numpy())
            h["tiv_s"] = h["TIV"].map(ex.fmt_money)
            layer = (pdk.Layer("H3HexagonLayer", h[["hex", "colour", "Place", "tiv_s", "Locations"]], get_hexagon="hex", get_fill_color="colour", pickable=True,
                               stroked=False) if ex.HAS_H3 else
                     pdk.Layer("ColumnLayer", h, get_position=["lon", "lat"], get_fill_color="colour", radius=19000, disk_resolution=6, pickable=True))
            st.pydeck_chart(pdk.Deck(layers=[layer], initial_view_state=fit_view(x["Lat"], x["Lon"]), map_style="light",
                                     tooltip={"html": "<b>{Place}</b><br/>{tiv_s} across {Locations} buildings", "style": TOOLTIP_STYLE}), height=380, use_container_width=True)
            st.caption("TIV by ~22 km hexagon, lighter to darker by rank. The Map page goes down to single buildings.")

    # what needs attention, in order of what would most mislead a cat model
    s = ex.dq_summary(x)
    crit = s[(s["Severity"] == "Critical") & (s["Rows"] > 0)].rename(columns={"TIV affected": "TIV_affected"})
    area = float(x.loc[x["Geocode"].astype(str) == "Area (ZIP / city)", "TIV"].sum() / max(t["tiv"], 1) * 100)
    acts = int(x.loc[x["Wind action"] | x["AOP action"], "Policy"].nunique())
    notes = []
    for r in crit.head(3).itertuples():
        notes.append((f"{r.Rows:,} buildings, {ex.fmt_money(r.TIV_affected)} TIV: {r.Check.lower()}.", "dq"))
    if area >= 5:
        notes.append((f"{area:.0f}% of TIV is geocoded only to a ZIP or city centroid, so hazard scores and accumulations there are approximate.", "dq"))
    if acts:
        notes.append((f"{acts:,} policies are flagged in the EDW for a wind or AOP deductible change.", "actions"))
    if notes:
        st.subheader("Needs attention")
        box, _ = st.columns([1.05, 1], gap="large")
        with box:
            for n_i, (text, page) in enumerate(notes):
                a, b = st.columns([3.2, 1.3], vertical_alignment="center")
                a.markdown(f"<p class='ex-note' style='margin:0'>{esc(text)}</p>", unsafe_allow_html=True)
                with b:
                    _link(page, "Open Data quality" if page == "dq" else "Open UW actions", ":material/arrow_forward:", n=n_i)
    st.subheader("Where the TIV is")
    left, right = st.columns(2, gap="large")
    with left:
        dim = st.selectbox("Break down by", ["State", "Profit centre", "Sales region", "Product", "Segment", "Company", "Construction", "Occupancy", "Underwriter", "Agent"],
                           key="ov_dim")
        meas = st.segmented_control("Measure", ["TIV", "Premium", "Locations", "Policies"], default="TIV", key="ov_meas",
                                    format_func=lambda m: "Buildings" if m == "Locations" else m) or "TIV"
        bar(ex.top_n(ex.summarize(x, dim), dim, meas, 15), dim, meas)
    with right:
        dim2 = st.selectbox("Building characteristic", ["Year built", "TIV band", "Construction", "Stories", "Floor area", "Sprinklered", "PPC", "Roof age", "Deductible",
                                                        "ITV band", "Geocode", "Coast band", "Business"], key="ov_dim2", format_func=lambda c: ex.DIM_LABEL.get(c, c))
        bar(ex.summarize(x, dim2), dim2, "TIV", ordered=dim2 in ex.ORDERED_DIMS, sort_desc=dim2 not in ex.ORDERED_DIMS)
    st.subheader("Largest policies")
    table(ex.policy_table(x, 25), height=420)


def page_map(d, x, f):
    page_header("Map", x, f, "Where the exposure sits. Hexagons add up TIV over an area; points show single buildings.")
    if not x["Has coords"].any():
        st.warning("No rows with usable coordinates in the current selection.", icon=":material/location_off:")
        return
    c1, c2, c3, c4, c5 = st.columns([1.1, 1.2, 1, 1, 1])
    layer = c1.segmented_control("Show", ["Hexagons", "Points"], default="Hexagons", key="mp_layer") or "Hexagons"
    auto = ex.auto_res(x["Lat"], x["Lon"])
    res = c2.select_slider("Hexagon size", options=[0] + list(ex.H3_RES), value=0, key="mp_res",
                           format_func=lambda r: f"Auto, {ex.H3_RES[auto]}" if r == 0 else f"H{r}, {ex.H3_RES[r]}",
                           help="Uber H3 hexagons. Auto picks a size that suits the selection: H4 for the whole US, H6 (~3 km) for a state, H7-H8 for a city.")
    res = res or auto
    metric = c3.selectbox("Colour by", ["TIV", "Locations", "Premium", "DQ gap", "% coarse", "Wildfire", "Hail"], key="mp_metric",
                          help="DQ gap = 100 - TIV-weighted DQ score. % coarse = share of TIV geocoded to an area centroid.")
    scale = c4.selectbox("Scale", ["quantile", "sqrt", "log", "linear"], key="mp_scale", help="quantile: each shade holds the same number of hexagons - best for seeing where exposure is")
    extrude = c5.toggle("3D", value=False, key="mp_3d", help="Hexagon height = TIV")
    view = fit_view(x["Lat"], x["Lon"])
    layers = []
    if layer == "Hexagons":
        h = ex.hex_cells(x, res)
        h["DQ gap"] = 100 - h["DQ score"]
        v = h[metric].astype(float)
        h["colour"] = _ramp(_norm(v, scale).to_numpy())
        h["tiv_s"], h["prem_s"] = h["TIV"].map(ex.fmt_money), h["Premium"].map(ex.fmt_money)
        h["dq_s"] = h["DQ score"].map(lambda v: f"{v:.0f}" if v == v else "-")
        h["coarse_s"] = h["% coarse"].map(lambda v: f"{v:.0f}%" if v == v else "-")
        h["wf_s"] = h["Wildfire"].map(lambda v: f"{v:.0f}" if v == v else "not scored")
        h["coast_s"] = h["Coast (mi)"].map(lambda v: f"{v:.1f} mi" if v == v else "over 60 mi")
        h["elev"] = _norm(h["TIV"], "sqrt") * 60000 * (0.5 ** max(res - 4, 0))
        tip = ("<b>{Place}</b><br/>TIV <b>{tiv_s}</b>, {Locations} buildings, {Policies} policies<br/>Premium {prem_s}<br/>DQ score {dq_s}, coarse geocode {coarse_s}"
               "<br/>Wildfire {wf_s}, nearest coast {coast_s}")
        if ex.HAS_H3:
            layers.append(pdk.Layer("H3HexagonLayer", h[["hex", "colour", "elev", "Place", "tiv_s", "prem_s", "Locations", "Policies", "dq_s", "coarse_s", "wf_s", "coast_s"]],
                                    get_hexagon="hex", get_fill_color="colour", extruded=extrude, get_elevation="elev", elevation_scale=1, pickable=True, stroked=True,
                                    get_line_color=[255, 255, 255, 160], line_width_min_pixels=0.5, auto_highlight=True, highlight_color=[241, 138, 89, 230]))
        else:
            layers.append(pdk.Layer("ColumnLayer", h, get_position=["lon", "lat"], get_fill_color="colour", get_elevation="elev", elevation_scale=1 if extrude else 0,
                                    radius={3: 50000, 4: 19000, 5: 7300, 6: 2700, 7: 1000, 8: 400, 9: 150}[res], disk_resolution=6, extruded=extrude, pickable=True))
        if extrude:
            view.pitch, view.bearing = 45, -10
    else:
        p1, p2 = st.columns([1, 3])
        colour_by = p1.selectbox("Point colour", ["Geocode", "Construction", "Coast band", "Business", "DQ band"], key="mp_pc")
        mx = p2.slider("Most points drawn (largest TIV first)", 5_000, 100_000, 40_000, 5_000, key="mp_max")
        pts = x[x["Has coords"]].nlargest(mx, "TIV").sort_values("TIV")
        cats = pts[colour_by].astype(str)
        top = list(pts.groupby(cats)["TIV"].sum().sort_values(ascending=False).index[:7]) if colour_by != "Geocode" else list(GEO_COLOURS)
        cmap = GEO_COLOURS if colour_by == "Geocode" else {k: SERIES[i] for i, k in enumerate(top)}
        pf = pd.DataFrame({"lon": pts["Lon"].round(5), "lat": pts["Lat"].round(5), "c": [_hex_rgba(cmap.get(k, OTHER)) for k in cats],
                           "r": np.clip(np.log10(pts["TIV"].clip(lower=1)) - 3.6, 0.8, 5.0).round(2), "n": pts["Insured"].str.slice(0, 40),
                           "a": pts["Address"].str.slice(0, 40) + ", " + pts["City"].astype(str) + " " + pts["State"].astype(str), "v": pts["TIV"].map(ex.fmt_money),
                           "g": pts["Geocode"].astype(str), "p": pts["Policy"]})
        layers.append(pdk.Layer("ScatterplotLayer", pf, get_position=["lon", "lat"], get_fill_color="c", get_radius="r", radius_units="pixels", radius_scale=1.6,
                                stroked=True, get_line_color=[255, 255, 255, 200], line_width_min_pixels=0.6, pickable=True, auto_highlight=True))
        tip = "<b>{n}</b><br/>{a}<br/>TIV <b>{v}</b>, {p}<br/>Geocode: {g}"
        st.caption("  ".join(f"<span style='color:{cmap[k]}'>●</span> {k}" for k in cmap) + f"  <span style='color:{OTHER}'>●</span> Other", unsafe_allow_html=True)
        if len(x[x["Has coords"]]) > mx:
            st.caption(f"Showing the {mx:,} largest of {int(x['Has coords'].sum()):,} located buildings.")
    st.pydeck_chart(pdk.Deck(layers=layers, initial_view_state=view, map_style="light", tooltip={"html": tip, "style": TOOLTIP_STYLE}), height=640, use_container_width=True)
    if layer == "Hexagons":
        st.caption(f"{len(h):,} {'Uber H3' if ex.HAS_H3 else 'equal-area'} hexagons at H{res} ({ex.H3_RES[res]}), coloured by {metric} ({scale} scale), light to dark.")
        with st.expander("Largest hexagons", icon=":material/table:"):
            table(h[["Place", "TIV", "Locations", "Policies", "Premium", "DQ score", "% coarse", "Wildfire", "Hail", "Coast (mi)", "lat", "lon"]].head(200), pct=("% coarse",))
    nloc = int((~x["Has coords"]).sum())
    if nloc:
        st.caption(f":material/location_off: {nloc:,} buildings ({md(x.loc[~x['Has coords'], 'TIV'].sum())} TIV) have no usable coordinates and are not on the map.")


RADII = {"100 m": 0.1, "200 m (terror RDS)": 0.2, "250 m": 0.25, "500 m": 0.5, "1 km": 1.0, "1 mile": 1.609344, "2 miles": 3.218688, "5 km": 5.0, "5 miles": 8.04672,
         "10 km": 10.0, "25 miles": 40.2336}


@st.cache_data(max_entries=12, show_spinner=False)
def _acc_cached(sig, fkey, radius, top, excl, _x):
    return ex.accumulate(_x, radius, top, exclude_coarse=excl)


def page_accumulation(d, x, f):
    page_header("Accumulation", x, f, "The largest concentrations of TIV inside a radius, for terrorism, fire and other single-event scenarios.")
    st.caption("Every located building is tried as the centre of a circle; the table lists the largest circles that do not overlap, so no TIV is counted twice. "
               "Area-level geocodes pile up at centroids and can create false accumulations - the last column shows how much of each circle they make up.")
    c1, c2, c3, c4 = st.columns([1.3, 1, 1, 1.4])
    rlab = c1.selectbox("Radius", list(RADII) + ["Custom"], index=2, key="ac_r")
    radius = RADII.get(rlab) if rlab != "Custom" else c1.number_input("Radius (km)", 0.05, 100.0, 0.5, 0.05, key="ac_rc")
    top = c2.number_input("Circles", 5, 100, 20, 5, key="ac_top")
    excl = c3.toggle("Leave out area geocodes", key="ac_excl")
    mode = c4.segmented_control("Mode", ["Largest circles", "Around a point"], default="Largest circles", key="ac_mode") or "Largest circles"
    fkey = hashlib.md5(json.dumps(f, sort_keys=True, default=str).encode()).hexdigest()
    if mode == "Largest circles":
        with st.spinner("Summing TIV around every location ..."):
            a = _acc_cached(st.session_state.get("sig"), fkey, float(radius), int(top), bool(excl), x)
        if not len(a):
            st.info("No located buildings in the selection.", icon=":material/info:")
            return
        kpis([("Largest circle", ex.fmt_money(a["TIV"].iloc[0]), f"{a['City'].iloc[0]}, {a['State'].iloc[0]}"),
              (f"Top {len(a)} circles", ex.fmt_money(a["TIV"].sum()), "Non-overlapping"),
              ("% of filtered TIV", f"{a['TIV'].sum() / max(x['TIV'].sum(), 1) * 100:.1f}%", None),
              ("Coarse geocode in #1", f"{a['% coarse geocode'].iloc[0]:.0f}%", "Share of the circle's TIV geocoded to an area centroid")])
        pick = st.selectbox("Circle to inspect", a["Rank"], format_func=lambda r: f"#{r}  {ex.fmt_money(a.loc[a['Rank'] == r, 'TIV'].iloc[0])}  {a.loc[a['Rank'] == r, 'City'].iloc[0]}, "
                                                                                    f"{a.loc[a['Rank'] == r, 'State'].iloc[0]}", key="ac_pick")
        row = a[a["Rank"] == pick].iloc[0]
        lat0, lon0 = float(row["lat"]), float(row["lon"])
        circles = pd.DataFrame({"poly": [ex.circle_polygon(r.lat, r.lon, radius) for r in a.itertuples()], "rank": a["Rank"], "tiv_s": a["TIV"].map(ex.fmt_money),
                                "where": a["City"] + ", " + a["State"], "c": [[244, 114, 48, 70] if r == pick else [37, 125, 224, 45] for r in a["Rank"]]})
    else:
        p1, p2, p3 = st.columns([1, 1, 2])
        srch = p3.text_input("Centre on a policy or insured (first match), or type coordinates", key="ac_q", placeholder="WPP2012 / Main St")
        lat0 = p1.number_input("Latitude", -90.0, 90.0, float(x["Lat"].median() if x["Has coords"].any() else 40.75), format="%.5f", key="ac_lat")
        lon0 = p2.number_input("Longitude", -180.0, 180.0, float(x["Lon"].median() if x["Has coords"].any() else -73.98), format="%.5f", key="ac_lon")
        if srch:
            hit = d[d["Has coords"] & (d["Policy"].str.contains(srch, case=False, regex=False) | d["Insured"].str.contains(srch, case=False, regex=False) |
                                        d["Address"].str.contains(srch, case=False, regex=False))]
            if len(hit):
                h0 = hit.nlargest(1, "TIV").iloc[0]
                lat0, lon0 = float(h0["Lat"]), float(h0["Lon"])
                st.caption(f"Centred on {h0['Insured']}, {h0['Address']}, {h0['City']} {h0['State']} ({h0['Policy']}).")
            else:
                st.caption("No located match - using the coordinates.")
        circles = pd.DataFrame({"poly": [ex.circle_polygon(lat0, lon0, radius)], "rank": [0], "tiv_s": [""], "where": ["Selected point"], "c": [[244, 114, 48, 70]]})
    m = ex.within(x, lat0, lon0, radius, exclude_coarse=excl)
    inside = x[m]
    st.subheader(f"Within {rlab if rlab != 'Custom' else f'{radius} km'} of {lat0:.4f}, {lon0:.4f}")
    k1, k2, k3, k4 = st.columns(4)
    k1.metric("TIV", ex.fmt_money(inside["TIV"].sum()))
    k2.metric("Buildings", f"{len(inside):,}")
    k3.metric("Policies", f"{inside['Policy'].nunique():,}")
    k4.metric("Terrorism covered", f"{inside.loc[inside['Terror cover'].astype(str) == 'Covered', 'TIV'].sum() / max(inside['TIV'].sum(), 1) * 100:.0f}% TIV")
    near = x[ex.within(x, lat0, lon0, max(radius * 4, 1.0))]
    pts = pd.DataFrame({"lon": near["Lon"], "lat": near["Lat"], "inside": ex.within(near, lat0, lon0, radius, exclude_coarse=excl), "v": near["TIV"].map(ex.fmt_money),
                        "n": near["Insured"].str.slice(0, 40), "g": near["Geocode"].astype(str), "r": np.clip(np.log10(near["TIV"].clip(lower=1)) - 3.6, 0.8, 5.0)})
    pts["c"] = [[37, 125, 224, 230] if i else [150, 158, 168, 150] for i in pts["inside"]]
    layers = [pdk.Layer("PolygonLayer", circles, get_polygon="poly", get_fill_color="c", get_line_color=[18, 40, 76, 200], line_width_min_pixels=1.2, stroked=True, pickable=True),
              pdk.Layer("ScatterplotLayer", pts, get_position=["lon", "lat"], get_fill_color="c", get_radius="r", radius_units="pixels", radius_scale=1.8, pickable=True,
                        stroked=True, get_line_color=[255, 255, 255, 200], line_width_min_pixels=.5)]
    zoom = float(np.clip(np.log2(40000 / (radius * 6)) , 3, 17))
    st.pydeck_chart(pdk.Deck(layers=layers, initial_view_state=pdk.ViewState(latitude=lat0, longitude=lon0, zoom=zoom), map_style="light",
                             tooltip={"html": "<b>{n}</b><br/>TIV {v}<br/>{g}{where} {tiv_s}", "style": TOOLTIP_STYLE}), height=480, use_container_width=True)
    if mode == "Largest circles":
        st.subheader("Largest non-overlapping circles")
        table(a.drop(columns=["lat", "lon"]).assign(Centre=a["lat"].round(5).astype(str) + ", " + a["lon"].round(5).astype(str)), pct=("% coarse geocode",))
        downloads(a, f"accumulation_{str(rlab).split(' (')[0].replace(' ', '')}", "acc")
    st.subheader("Buildings in the circle")
    loc = ex.location_table(inside, 500)
    table(loc, height=360)


def hazard_block(x, key, label):
    v, status = x[f"hz_{key}"], x[f"hz_{key}_status"].astype(str)
    tot = max(float(x["TIV"].sum()), 1)
    if (status == "Not supplied in this file").all():
        st.info(f"{label}: the column is empty in this extract, so there is nothing to analyse. It will light up when the EDW feed populates it.", icon=":material/info:")
        return
    sc = status == "Scored"
    kpis([("TIV scored", f"{x.loc[sc, 'TIV'].sum() / tot * 100:.0f}%", "Share of TIV with a score"),
          ("TIV missing a score", f"{x.loc[status == 'Missing', 'TIV'].sum() / tot * 100:.0f}%", "In states where the vendor does score"),
          ("Not scored in state", f"{x.loc[status == 'Not scored in this state', 'TIV'].sum() / tot * 100:.0f}%", "States with almost no scores - not low risk"),
          ("TIV score 81+", ex.fmt_money(x.loc[sc & (v > 80), "TIV"].sum()), None)])
    a, b = st.columns(2, gap="large")
    with a:
        st.markdown(f"**TIV by {label.lower()}**")
        bar(ex.summarize(x, f"hz_{key}_band"), f"hz_{key}_band", "TIV", ordered=True, sort_desc=False)
    with b:
        st.markdown(f"**{label} band by construction (TIV)**")
        heat(ex.pivot(x[sc], "Construction", f"hz_{key}_band", "TIV"))
    st.markdown(f"**Highest {label.lower()} locations**")
    table(ex.location_table(x[sc].sort_values([f"hz_{key}", "TIV"], ascending=False).head(100), 100).sort_values("TIV", ascending=False), height=320)


def page_hazards(d, x, f):
    page_header("Hazards", x, f, "TIV by hazard, from the scores in the extract and a distance to coast worked out from each building's coordinates.")
    with st.expander("Hazard data coverage", icon=":material/fact_check:", expanded=False):
        ho = ex.hazard_overview(x)
        table(ho.drop(columns=["Supplied in file"]), money=("TIV score 81+",), pct=("% TIV scored", "% TIV missing", "% TIV not scored in state"))
        st.caption("A blank score is not low risk. 'Not scored in state' means the vendor scores almost nothing in that state; 'Missing' is a gap in a state that is scored.")
    tabs = st.tabs([":material/waves: Coast and wind", ":material/local_fire_department: Wildfire", ":material/thunderstorm: Hail, tornado, wind", ":material/flood: Flood and earthquake",
                    ":material/shield: Crime and habitational"])
    with tabs[0]:
        tot = max(float(x["TIV"].sum()), 1)
        c1 = x["Coast miles"] < 1
        c5 = x["Coast miles"] < 5
        kpis([("TIV within 1 mile of the coast", ex.fmt_money(x.loc[c1, "TIV"].sum()), f"{x.loc[c1, 'TIV'].sum() / tot * 100:.1f}% of TIV"),
              ("Within 5 miles", ex.fmt_money(x.loc[c5, "TIV"].sum()), f"{x.loc[c5, 'TIV'].sum() / tot * 100:.1f}% of TIV"),
              ("Within 5 miles, wind excluded", ex.fmt_money(x.loc[c5 & (x["Wind cover"].astype(str) == "Excluded"), "TIV"].sum()), None),
              ("Within 5 miles, area geocode", f"{x.loc[c5 & x['Coarse geocode'], 'TIV'].sum() / max(x.loc[c5, 'TIV'].sum(), 1) * 100:.0f}%",
               "Distance from a centroid can be miles out")])
        a, b = st.columns(2, gap="large")
        with a:
            st.markdown("**TIV by distance to coast**")
            bar(ex.summarize(x, "Coast band"), "Coast band", "TIV", ordered=True, sort_desc=False)
        with b:
            st.markdown("**Wind deductible by distance to coast (TIV)**")
            heat(ex.pivot(x[x["Coast miles"] < 50], "Wind deductible", "Coast band", "TIV"))
        st.markdown("**Coastal states by distance to coast (TIV)**")
        cx = x[x["Gulf / Atlantic / HI"] & (x["Coast miles"] < 50)]
        if len(cx):
            heat(ex.pivot(cx, "State", "Coast band", "TIV"))
        st.markdown("**Largest locations within 1 mile of the coast**")
        table(ex.location_table(x[c1], 100), height=320)
        both = x[x["EDW coast miles"].notna() & np.isfinite(x["Coast miles"])]
        if len(both):
            with st.expander(f"EDW DistanceToCoast vs calculated ({len(both):,} rows with both)", icon=":material/compare_arrows:"):
                diff = both["EDW coast miles"] - both["Coast miles"]
                st.caption(f"Median difference {diff.median():+.1f} miles. Positive = the EDW figure is further from the coast (it may measure to the open coast, not bays).")
                table(pd.DataFrame({"Policy": both["Policy"], "City": both["City"].astype(str), "State": both["State"].astype(str), "EDW miles": both["EDW coast miles"],
                                    "Calculated miles": both["Coast miles"].round(1), "Difference": diff.round(1), "TIV": both["TIV"]}).sort_values("TIV", ascending=False).head(300))
    with tabs[1]:
        hazard_block(x, "wildfire", "Wildfire score")
        st.markdown("**TIV by distance to high wildfire risk**")
        bar(ex.summarize(x, "Wildfire distance"), "Wildfire distance", "TIV", ordered=True, sort_desc=False)
        st.caption(f"WildFireDistanceToHighRisk read as {ex.WILDFIRE_DISTANCE_UNIT}.")
    with tabs[2]:
        hk = st.segmented_control("Peril", ["Hail", "Tornado", "Straight-line wind"], default="Hail", key="hz_conv") or "Hail"
        key = {"Hail": "hail", "Tornado": "tornado", "Straight-line wind": "slw"}[hk]
        hazard_block(x, key, f"{hk} score")
        st.markdown(f"**{hk} score by state (TIV, scored rows)**")
        sc = x[x[f"hz_{key}_status"].astype(str) == "Scored"]
        top_states = sc.groupby("State", observed=True)["TIV"].sum().nlargest(20).index
        heat(ex.pivot(sc[sc["State"].isin(top_states)], "State", f"hz_{key}_band", "TIV"))
    with tabs[3]:
        a, b = st.columns(2, gap="large")
        with a:
            st.markdown("**Earthquake cover**")
            bar(ex.summarize(x, "EQ cover"), "EQ cover", "TIV", ordered=True, sort_desc=False)
            eqc = x[x["EQ cover"].astype(str) == "Covered"]
            if len(eqc):
                st.markdown("**EQ-covered TIV by state**")
                bar(ex.top_n(ex.summarize(eqc, "State"), "State", "TIV", 10), "State", "TIV")
            hazard_block(x, "mmi", "Earthquake MMI")
        with b:
            st.markdown("**Flood cover**")
            bar(ex.summarize(x, "Flood cover"), "Flood cover", "TIV", ordered=True, sort_desc=False)
            hazard_block(x, "flood", "Flood risk score")
    with tabs[4]:
        hazard_block(x, "crime", "Violent crime score")
        hab = x[x["hz_hab"].notna()]
        if len(hab):
            st.markdown("**Habitational risk score (scored rows)**")
            hb = hab.assign(_b=pd.cut(hab["hz_hab"], [0, 400, 600, 800, 900, 1000], labels=["Under 400", "400-599", "600-799", "800-899", "900+"]))
            bar(ex.summarize(hb, "_b").rename(columns={"_b": "Habitational score"}), "Habitational score", "TIV", ordered=True, sort_desc=False)


def page_dq(d, x, f):
    page_header("Data quality", x, f, "What would mislead a cat model, ranked by the TIV it affects, and who can fix it.")
    s = ex.dq_summary(x)
    t = ex.totals(x)
    tot = max(float(x["TIV"].sum()), 1)
    crit = np.zeros(len(x), bool)
    for r in ex.DQ_RULES:
        if r.severity == "Critical":
            crit |= x[r.col].to_numpy()
    kpis([("DQ score", f"{t['dq']:.0f}/100", "TIV-weighted. Each building starts at 100: critical -40, major -15, minor -5 per failed check."),
          ("TIV with a critical issue", f"{x.loc[crit, 'TIV'].sum() / tot * 100:.1f}%", ex.fmt_money(x.loc[crit, "TIV"].sum())),
          ("TIV at area geocode", f"{x.loc[x['Geocode'].astype(str) == 'Area (ZIP / city)', 'TIV'].sum() / tot * 100:.1f}%", "ZIP / city centroid"),
          ("Checks failing", f"{int((s['Rows'] > 0).sum())} of {int((s['Status'] != 'Not in this file').sum())}",
           "Checks that need a column this extract does not have are left out" if (s["Status"] == "Not in this file").any() else None)])
    for note in d.attrs.get("schema_notes", []):
        st.caption(":material/info: " + note)
    nic = s[s["Status"] == "Not in this file"]
    if len(nic):
        st.caption(f"Not checked, because {ex.LAYOUT_PHRASE.get(d.attrs.get('layout'), 'this extract')} has no column for them: "
                   + "; ".join(f"{r.ID} {r.Check.lower()}" for r in nic.itertuples()) + ".")
    view = s[s["Rows"] > 0].drop(columns=["Status"]).copy()
    view["Severity"] = view["Severity"].map(SEV_TEXT)
    st.markdown("**Checks that fail** (worst first: severity, then TIV affected)")
    ev = st.dataframe(view, use_container_width=True, hide_index=True, on_select="rerun", selection_mode="single-row", key="dq_tbl",
                      column_config={"TIV affected": st.column_config.NumberColumn("TIV affected ($)", format="localized", step=1), "% of rows": st.column_config.NumberColumn(format="%.2f%%"),
                                     "% of TIV": st.column_config.ProgressColumn(format="%.2f%%", min_value=0, max_value=max(float(view["% of TIV"].max() if len(view) else 1), 1)),
                                     "Why it matters": st.column_config.TextColumn(width="large")})
    sel = ev.selection.rows if ev and ev.selection else []
    a, b = st.columns([1, 1], gap="large")
    with a:
        st.markdown("**TIV by DQ score band**")
        bar(ex.summarize(x, "DQ band"), "DQ band", "TIV", ordered=True, sort_desc=False)
    with b:
        st.markdown("**TIV by geocode precision**")
        sg = ex.summarize(x, "Geocode")
        bar(sg, "Geocode", "TIV", ordered=True, sort_desc=False)
    st.subheader("Who to chase")
    by = st.segmented_control("By", ["Agent", "Underwriter", "UW office", "System", "Profit centre", "Program"], default="Agent", key="dq_by") or "Agent"
    table(ex.dq_by(x, by).head(50), pct=("% TIV with a critical issue", "% TIV with any issue"), height=340)
    st.subheader("Fix list")
    ids = [view.iloc[sel[0]]["ID"]] if sel else st.multiselect("Checks", [r.id for r in ex.DQ_RULES if r.col in x and x[r.col].any()],
                                                                  format_func=lambda i: f"{i} {ex.RULE_BY_ID[i].title}", key="dq_ids", placeholder="All failing checks")
    if sel:
        st.caption(f"Rows failing **{ids[0]} {ex.RULE_BY_ID[ids[0]].title}** (selected in the table above - click it again to clear).")
    fl = ex.fix_list(x, ids or None)
    table(fl.head(2000), height=380)
    st.caption(f"{len(fl):,} rows{' (first 2,000 shown; the download has them all)' if len(fl) > 2000 else ''}.")
    downloads(fl, "edw_fix_list", "fix")


def page_actions(d, x, f):
    page_header("Underwriting actions", x, f, "Policies the EDW guidance flags for a wind or AOP deductible change, and buildings insured well below their value.")
    st.caption("From the EDW's own guidance columns (WindHailDedGuidance / WindHailActionNeeded / AOPActionNeeded / NewAOPD) plus insurance-to-value.")
    wa, aa, itv = x[x["Wind action"]], x[x["AOP action"]], x[x["ITV"] < 0.6]
    kpis([("Wind deductible action", f"{wa['Policy'].nunique():,} policies", ex.fmt_money(wa["TIV"].sum()) + " TIV"),
          ("AOP deductible action", f"{aa['Policy'].nunique():,} policies", ex.fmt_money(aa["TIV"].sum()) + " TIV"),
          ("Insurance to value under 60%", f"{itv['Policy'].nunique():,} policies", ex.fmt_money(itv["TIV"].sum()) + " TIV"),
          ("Renewing in 90 days with an action", f"{x.loc[(x['Wind action'] | x['AOP action']) & (x['Expiry'] <= (d.attrs.get('report_date') or pd.Timestamp.now()) + pd.Timedelta(days=90)), 'Policy'].nunique():,}", None)])
    a, b = st.columns(2, gap="large")
    with a:
        st.markdown("**Current wind deductible by guidance tier (TIV)**")
        heat(ex.pivot(x[x["Wind tier"].astype(str) != "Unknown"], "Wind tier", "Wind deductible", "TIV"))
    with b:
        st.markdown("**TIV by insurance to value**")
        bar(ex.summarize(x, "ITV band"), "ITV band", "TIV", ordered=True, sort_desc=False)
    st.markdown("**Policies with an action, by TIV**")
    g = ex.actions_table(x)
    if len(g):
        table(g.head(1000), money=("TIV", "AOP now", "AOP proposed"), pct=("Min ITV %",), height=420)
        st.caption(f"{len(g):,} policies" + (" (first 1,000 shown; the download has them all)." if len(g) > 1000 else "."))
        downloads(g, "edw_uw_actions", "act")


def page_explore(d, x, f):
    page_header("Explore", x, f, "Cross any two dimensions, list the largest buildings, or look up one record.")
    t1, t2, t3 = st.tabs([":material/grid_on: Pivot", ":material/leaderboard: Top locations", ":material/search: Record"])
    with t1:
        c1, c2, c3 = st.columns(3)
        rows = c1.selectbox("Rows", ex.DIMENSIONS, index=ex.DIMENSIONS.index("State"), format_func=lambda c: ex.DIM_LABEL.get(c, c), key="px_r")
        cols = c2.selectbox("Columns", ex.DIMENSIONS, index=ex.DIMENSIONS.index("Construction"), format_func=lambda c: ex.DIM_LABEL.get(c, c), key="px_c")
        meas = c3.selectbox("Measure", ["TIV", "Premium", "Locations", "Policies"], key="px_m")
        if rows == cols:
            st.info("Pick two different dimensions.", icon=":material/info:")
        else:
            pv = ex.pivot(x, rows, cols, meas)
            if len(pv) <= 32 and len(pv.columns) <= 16:
                heat(pv, meas)
            table(pv, money=tuple(c for c in pv.columns if c != pv.columns[0]) if meas in ("TIV", "Premium") else ())
            downloads(pv, f"pivot_{rows}_by_{cols}".replace(" ", "_"), "pv")
    with t2:
        sort = st.segmented_control("Largest by", ["TIV", "Premium", "Building", "BI"], default="TIV", key="tl_s") or "TIV"
        tl = ex.location_table(x, 500, sort)
        table(tl, height=520)
        downloads(tl, "top_locations", "tl")
    with t3:
        q = st.text_input("Policy number, insured or address", key="rc_q")
        if q:
            hit = x[x["Policy"].str.contains(q, case=False, regex=False) | x["Insured"].str.contains(q, case=False, regex=False) |
                    x["Address"].str.contains(q, case=False, regex=False)]
            st.caption(f"{len(hit):,} matching buildings.")
            if len(hit):
                pick = st.selectbox("Building", hit.index[:200], format_func=lambda i: f"{hit.at[i, 'Policy']} L{int(hit.at[i, 'LocNum'])} B{int(hit.at[i, 'BldgNum'])}, "
                                                                                         f"{hit.at[i, 'Insured']}, {hit.at[i, 'Address']}, {hit.at[i, 'City']}, {ex.fmt_money(hit.at[i, 'TIV'])}")
                r = hit.loc[pick]
                itv_s = "" if pd.isna(r["ITV"]) else f"{r['ITV'] * 100:.0f}%"
                yb_s = "" if pd.isna(r["YearBuilt"]) else str(int(r["YearBuilt"]))
                ll_s = "" if pd.isna(r["Lat"]) else f"{r['Lat']:.5f}, {r['Lon']:.5f}"
                fails = [f"{SEV_TEXT[rr.severity]} {rr.id} {rr.title}" for rr in ex.DQ_RULES if bool(r[rr.col])]
                a, b, c = st.columns(3)
                a.markdown(f"**{r['Insured']}**  \n{r['Address']}, {r['City']} {r['State']} {r['ZIP']}  \nPolicy {r['Policy']}, location {int(r['LocNum'])}, building {int(r['BldgNum'])}  \n"
                           f"{r['Product']}, {r['Segment']}, {r['Business']}  \nUW {r['Underwriter']}, agent {r['Agent']}")
                b.markdown(f"TIV **{md(r['TIV'])}** (building {md(r['Building'])}, contents {md(r['Contents'])}, BI {md(r['BI'])})  \n"
                           f"Premium {md(r['Premium'])}, ITV {itv_s}  \n"
                           f"{r['Construction']}, built {yb_s}, {r['Stories']} storeys, sprinklered {r['Sprinklered']}, PPC {r['PPC']}")
                cm = r["Coast miles"]
                c.markdown(f"Geocode **{r['Geocode']}** ({r['GeoCode raw']}), {ll_s}  \n"
                           f"Coast {'over 60' if np.isinf(cm) else ('-' if pd.isna(cm) else f'{cm:.1f}')} miles, wildfire {r['hz_wildfire'] if pd.notna(r['hz_wildfire']) else 'not scored'}, "
                           f"hail {r['hz_hail'] if pd.notna(r['hz_hail']) else '-'}, tornado {r['hz_tornado'] if pd.notna(r['hz_tornado']) else '-'}  \n"
                           f"DQ score **{r['DQ score']:.0f}**" + ("  \n" + "  \n".join(fails) if fails else ", no issues"))


# ----------------------------------------------------------------------------------------------------------------------
# compare two files
# ----------------------------------------------------------------------------------------------------------------------
UP, DOWN, TOTAL = "#ec4647", "#257de0", "#5b6470"            # diverging pair (red = more exposure, blue = less) and a neutral for totals
DIVERGING = ["#0e3d7e", "#2370cd", "#6aabf1", "#b6d5f8", "#efefef", "#f7c1c1", "#f07c7c", "#d93636", "#9e1c1c"]


def _div_colour(v: np.ndarray, scale="sqrt", alpha=225) -> list:
    """Signed values -> diverging colours, grey at zero, symmetric so the same size of change gets the same depth either way."""
    v = np.nan_to_num(np.asarray(v, float))
    m = float(np.nanmax(np.abs(v))) or 1.0
    if scale == "rank":                          # signed percentile of the size of the change: every shade is used, small changes still show
        r = pd.Series(np.abs(v)).rank(pct=True).to_numpy()
        t = np.sign(v) * (0.25 + 0.75 * r)
    else:
        t = np.sign(v) * (np.sqrt(np.abs(v) / m) if scale == "sqrt" else np.abs(v) / m)
    stops = np.array([[int(h[i:i + 2], 16) for i in (1, 3, 5)] for h in DIVERGING], float)
    pos = np.linspace(-1, 1, len(stops))
    rgb = np.stack([np.interp(t, pos, stops[:, k]) for k in range(3)], 1)
    return np.concatenate([rgb, np.full((len(t), 1), alpha)], 1).astype(int).tolist()


@st.cache_data(max_entries=6, show_spinner=False)
def _cmp_cached(sig_b, sig_c, fkey, _b, _c):
    sb, sc = ex.match(_b, _c)
    return sb, sc, ex.compare_totals(_b, _c, sb, sc)


@st.cache_data(max_entries=12, show_spinner=False)
def _cmp_hex_cached(sig_b, sig_c, fkey, res, _b, _c, _sb, _sc):
    if res == 6:
        return ex.compare_by(_b, _c, "H6", _sb, _sc)
    return ex.compare_by(ex.with_hex(_b, res), ex.with_hex(_c, res), f"H{res}", _sb, _sc)


@st.cache_data(max_entries=24, show_spinner=False)
def _cmp_by_cached(sig_b, sig_c, fkey, by, _b, _c, _sb, _sc):
    return ex.compare_by(_b, _c, by, _sb, _sc)


def waterfall(t):
    steps = [("Baseline", t["base_tiv"], "total"), ("New business", t["new_tiv"], "up"), ("Lapsed", t["lapsed_tiv"], "down"),
             ("Increases", t["up_tiv"], "up"), ("Decreases", t["down_tiv"], "down"), ("Current", t["cur_tiv"], "total")]
    rows, run = [], 0.0
    for lab, v, kind in steps:
        if kind == "total":
            rows.append({"Step": lab, "start": 0.0, "end": v, "kind": "Total", "amt": v})
            run = v
        else:
            rows.append({"Step": lab, "start": run, "end": run + v, "kind": "Increase" if v >= 0 else "Decrease", "amt": v})
            run += v
    w = pd.DataFrame(rows)
    div, suf = _unit(max(abs(t["base_tiv"]), abs(t["cur_tiv"])))
    w["s"], w["e"] = w["start"] / div, w["end"] / div
    w["lab"] = w["amt"].map(lambda v: ("+" if v > 0 else "") + ex.fmt_money(v))
    w["lab"] = np.where(w["kind"] == "Total", w["amt"].map(ex.fmt_money), w["lab"])
    lo = float(min(w.loc[w["kind"] != "Total", ["s", "e"]].min().min(), w["e"].min())) if t["base_tiv"] > 0 else 0.0
    lo = max(lo - (float(w["e"].max()) - lo) * 0.6, 0.0)             # zoom in on the movement, keep the totals visibly taller
    w.loc[w["kind"] == "Total", "s"] = lo
    base = alt.Chart(w).encode(x=alt.X("Step:N", sort=list(w["Step"]), title=None, axis=alt.Axis(labelAngle=0, labelLimit=140, labelOverlap=False)),
                               tooltip=[alt.Tooltip("Step:N"), alt.Tooltip("lab:N", title="TIV")])
    bars = base.mark_bar(size=60, cornerRadius=3).encode(
        y=alt.Y("s:Q", title=f"TIV (${suf})", scale=alt.Scale(domain=[lo, float(w[["s", "e"]].max().max()) * 1.02], zero=False), axis=alt.Axis(format=",.1f")),
        y2="e:Q", color=alt.Color("kind:N", scale=alt.Scale(domain=["Total", "Increase", "Decrease"], range=[TOTAL, UP, DOWN]), legend=None))
    txt = base.mark_text(dy=-8, fontSize=11, color=TEXT).encode(y=alt.Y("top:Q"), text="lab:N").transform_calculate(top="max(datum.s, datum.e)")
    st.altair_chart(_theme(bars + txt, 300), use_container_width=True)
    st.caption("Grey = totals, red = added exposure, blue = removed. Increases / decreases are value changes on buildings in both files. "
               "The axis does not start at zero, to show the movement.")


def movers_chart(s, by, n=12):
    up = s[s["Change"] > 0].nlargest(n, "Change")
    dn = s[s["Change"] < 0].nsmallest(n, "Change")
    x = pd.concat([up, dn])
    if not len(x):
        st.info("No change between the two files for this selection.", icon=":material/info:")
        return
    lab_col = "Place" if "Place" in x else by
    x = x.assign(Area=(x[lab_col].astype(str) + ("  [" + x[by].astype(str).str[2:9] + "]" if by == "H6" else "")))     # H3 ids differ in their first characters
    x["Area"] = x["Area"].where(~x["Area"].duplicated(keep=False), x["Area"] + " " + x[by].astype(str).str[-9:])
    div, suf = _unit(float(x["Change"].abs().max()))
    x["v"] = x["Change"] / div
    x["dir"] = np.where(x["Change"] > 0, "Increase", "Decrease")
    for c in ("Baseline TIV", "Current TIV", "Change", "New business", "Lapsed", "Value change"):
        x[c + " s"] = x[c].map(ex.fmt_money)
    x["pct"] = x["% change"].map(lambda v: f"{v:+.1f}%" if v == v else "new area")
    order = list(x.sort_values("Change", ascending=False)["Area"])
    tip = [alt.Tooltip("Area:N", title=ex.DIM_LABEL.get(by, by)), alt.Tooltip("Change s:N", title="Change"), alt.Tooltip("pct:N", title="% change"),
           alt.Tooltip("Baseline TIV s:N", title="Baseline"), alt.Tooltip("Current TIV s:N", title="Current"), alt.Tooltip("New business s:N", title="New business"),
           alt.Tooltip("Lapsed s:N", title="Lapsed"), alt.Tooltip("Value change s:N", title="Value change (continuing)")]
    b = alt.Chart(x).encode(y=alt.Y("Area:N", sort=order, title=None, axis=alt.Axis(labelLimit=240, labelOverlap=False)),
                            x=alt.X("v:Q", title=f"Change in TIV (${suf})", axis=alt.Axis(format=",.1f"),
                                    scale=alt.Scale(domain=[min(float(x["v"].min()), 0) * 1.22, max(float(x["v"].max()), 0) * 1.22], nice=False)), tooltip=tip)
    bars = b.mark_bar(size=14, cornerRadiusEnd=4).encode(color=alt.Color("dir:N", scale=alt.Scale(domain=["Increase", "Decrease"], range=[UP, DOWN]), legend=alt.Legend(title=None)))
    txt = b.mark_text(fontSize=10.5, color=TEXT2, dx=alt.expr("datum.v >= 0 ? 4 : -4"), align=alt.expr("datum.v >= 0 ? 'left' : 'right'")).encode(text="Change s:N")
    rule = alt.Chart(pd.DataFrame({"z": [0]})).mark_rule(color="#9aa3ad").encode(x="z:Q")
    st.altair_chart(_theme(bars + txt + rule, 30 * len(x) + 70), use_container_width=True)


def page_compare(d, x, f):
    page_header("Compare two extracts", x, f, "What changed between two extracts, building by building: new business, lapses and value changes, and where they happened.")
    snaps = list_snapshots()
    if len(snaps) < 2:
        st.markdown("<p class='ex-note'><b>How to compare two months</b><br>"
                    "1. Open the later extract (it is the one in the sidebar now).<br>"
                    "2. Add the earlier extract below. The full extract and the condensed rollup can be mixed.<br>"
                    "3. Check the baseline and current pickers, then read the waterfall, the hexagon map and the growing and shrinking areas.<br>"
                    "Every extract you load is kept, so next month you only load the new one and pick last month from the list.</p>", unsafe_allow_html=True)
    with st.expander("Add an extract to compare with", icon=":material/upload_file:", expanded=len(snaps) < 2):
        up2 = st.file_uploader("Another EDW extract", type=["xlsx", "xlsm", "csv", "txt", "parquet"], key="cmp_up", label_visibility="collapsed")
        if up2 is not None:
            data2 = up2.getvalue()
            sig2 = hashlib.md5(data2).hexdigest()
            if sig2 not in st.session_state.get("snap_frames", {}):
                try:
                    d2 = open_saved(sig2)
                    register_snapshot(sig2, d2 if d2 is not None else load_new(data2, up2.name, sig2))
                except ex.EdwSchemaError as e:
                    st.error(str(e), icon=":material/error:")
                snaps = list_snapshots()
        st.caption("Every extract loaded is kept " + ("on the server, so earlier months stay available after a restart." if _store() else
                                                       "for this session only. Set STORE_DIR on Posit Connect to keep a monthly history."))
    if len(snaps) < 2:
        st.info("Load a second extract, for example last month's, to see what has changed.", icon=":material/compare_arrows:")
        return
    sigs = [m["sig"] for m in snaps]
    lab = {m["sig"]: snap_label(m) for m in snaps}
    cur_sig = st.session_state.get("sig", sigs[0])
    cur_meta = next((m for m in snaps if m["sig"] == cur_sig), snaps[0])
    older = [m["sig"] for m in snaps if m["sig"] != cur_meta["sig"] and m.get("report_date", "") <= cur_meta.get("report_date", "")]
    c1, c2 = st.columns(2)
    sig_b = c1.selectbox("Baseline (earlier)", sigs, index=sigs.index(older[0]) if older else (1 if sigs[0] == cur_meta["sig"] else 0), format_func=lab.get, key="cmp_b")
    sig_c = c2.selectbox("Current (later)", sigs, index=sigs.index(cur_meta["sig"]), format_func=lab.get, key="cmp_c")
    if sig_b == sig_c:
        st.warning("Pick two different files.", icon=":material/warning:")
        return
    try:
        B0, C0 = get_snapshot(sig_b), get_snapshot(sig_c)
    except Exception as e:                      # a saved copy from another engine / pandas version: load the file again
        st.error(f"A saved copy could not be opened ({type(e).__name__}). Load that file again with 'Add a file to compare with'.", icon=":material/error:")
        return
    B, C = B0[ex.filter_mask(B0, f)], C0[ex.filter_mask(C0, f)]
    if B0.attrs.get("layout") and C0.attrs.get("layout") and B0.attrs["layout"] != C0.attrs["layout"]:
        st.warning(f"The baseline is {ex.LAYOUT_PHRASE[B0.attrs['layout']]} and the current file is {ex.LAYOUT_PHRASE[C0.attrs['layout']]}. Buildings still match, "
                   "but the rollup's building value includes improvements and betterments and other cover (BuildingAndIBLimit + OtherCoverageLimit), so part of a value change "
                   "can come from the layout rather than the book. Compare the same layout each month for a clean trend.", icon=":material/warning:")
    if B0.attrs.get("report_date") is None or C0.attrs.get("report_date") is None:
        st.caption("One of the extracts has no report date (no ReportDate column and no date in the file name), so check which is earlier yourself.")
    if f:
        st.caption("The sidebar filters apply to both extracts.")
    fkey = hashlib.md5(json.dumps(f, sort_keys=True, default=str).encode()).hexdigest()
    with st.spinner("Matching buildings ..."):
        sb, sc, t = _cmp_cached(sig_b, sig_c, fkey, B, C)
    kpis([("TIV change", ("+" if t["change"] >= 0 else "") + ex.fmt_money(t["change"]), f"{t['change_pct']:+.1f}%, {ex.fmt_money(t['base_tiv'])} → {ex.fmt_money(t['cur_tiv'])}"),
          ("New business", "+" + ex.fmt_money(t["new_tiv"]), f"{t['new_n']:,} buildings in the current file only"),
          ("Lapsed", ex.fmt_money(t["lapsed_tiv"]), f"{t['lapsed_n']:,} buildings in the baseline only"),
          ("Value change (continuing)", ("+" if t["up_tiv"] + t["down_tiv"] >= 0 else "") + ex.fmt_money(t["up_tiv"] + t["down_tiv"]),
           f"{t['cont_n']:,} buildings in both: {t['up_n']:,} up, {t['down_n']:,} down"),
          ("Policies", f"{t['cur_pol']:,}", f"{t['cur_pol'] - t['base_pol']:+,} vs baseline"),
          ("Premium change", ("+" if t["cur_prem"] >= t["base_prem"] else "") + ex.fmt_money(t["cur_prem"] - t["base_prem"]), None),
          ("Buildings", f"{t['cur_n']:,}", f"{t['cur_n'] - t['base_n']:+,} vs baseline")])
    st.caption("A building is matched on the policy number without its 2-digit term, plus location and building number, so a renewal (…03 → …04) counts as the same building.")
    st.markdown("**Where the change came from**")
    waterfall(t)
    if True:
        st.markdown("**Change by hexagon**")
        auto = ex.auto_res(C["Lat"], C["Lon"])
        m0, m1, m2, m3 = st.columns([1, 1, 1, 1.3])
        hres = m0.selectbox("Hexagon size", [0, 4, 5, 6, 7, 8], key="cmp_res",
                            format_func=lambda r: f"Auto, H{auto} ({ex.H3_RES[auto]})" if r == 0 else f"H{r}, {ex.H3_RES[r]}") or auto
        h = _cmp_hex_cached(sig_b, sig_c, fkey, hres, B, C, sb, sc)
        hcol = f"H{hres}"
        metric = m1.selectbox("Colour by", ["Change", "% change", "New business", "Lapsed", "Value change"], key="cmp_metric")
        cscale = m2.selectbox("Shading", ["rank", "sqrt", "linear"], key="cmp_scale", help="rank: shade by how big the change is compared with other hexagons - small changes still show")
        min_b = m3.select_slider("Smallest baseline for % change", [0, 1e6, 5e6, 1e7, 5e7], value=5e6, format_func=ex.fmt_money, key="cmp_min",
                                 disabled=metric != "% change", help="Hexagons with less baseline TIV are left grey, so one new building does not show as +1000%.")
        hv = h.copy()
        val = hv[metric].where(~((metric == "% change") & (hv["Baseline TIV"] < min_b)), 0) if metric == "% change" else hv[metric]
        hv["colour"] = _div_colour(val.clip(-200, 200).to_numpy() if metric == "% change" else val.to_numpy(), cscale)
        for c in ("Baseline TIV", "Current TIV", "Change", "New business", "Lapsed", "Value change"):
            hv[c.replace(" ", "_") + "_s"] = hv[c].map(ex.fmt_money)
        hv["pct_s"] = hv["% change"].map(lambda v: f"{v:+.1f}%" if v == v else "new area")
        tip = ("<b>{Place}</b><br/>Change <b>{Change_s}</b> ({pct_s})<br/>{Baseline_TIV_s} → {Current_TIV_s}<br/>New {New_business_s}, lapsed {Lapsed_s}, "
               "value {Value_change_s}<br/>{Baseline buildings} → {Current buildings} buildings")
        keep = [hcol, "Place", "colour", "lat", "lon", "Baseline buildings", "Current buildings"] + [c for c in hv.columns if c.endswith("_s")]
        hv = hv[keep]
        if ex.HAS_H3:
            layer = pdk.Layer("H3HexagonLayer", hv, get_hexagon=hcol, get_fill_color="colour", pickable=True, stroked=True, get_line_color=[255, 255, 255, 120],
                              line_width_min_pixels=0.4, auto_highlight=True)
        else:
            layer = pdk.Layer("ColumnLayer", hv, get_position=["lon", "lat"], get_fill_color="colour", disk_resolution=6, pickable=True,
                              radius={4: 19000, 5: 7300, 6: 2700, 7: 1000, 8: 400}.get(hres, 2700))
        st.pydeck_chart(pdk.Deck(layers=[layer], initial_view_state=fit_view(C["Lat"], C["Lon"]), map_style="light", tooltip={"html": tip, "style": TOOLTIP_STYLE}),
                        height=560, use_container_width=True)
        st.caption("<span style='color:#9e1c1c'>■</span> more exposure  <span style='color:#bdbdbd'>■</span> no change  <span style='color:#0e3d7e'>■</span> less exposure"
                   f", darker = bigger change ({cscale} shading). {len(h):,} hexagons at H{hres}; zoom in for detail.", unsafe_allow_html=True)
    st.subheader("Which areas are growing and shrinking")
    by = st.selectbox("Area or group", ex.COMPARE_DIMS, format_func=lambda c: {"H6": "H6 hexagon (~3 km)", **ex.DIM_LABEL}.get(c, c), key="cmp_by")
    s = (h if hres == 6 else _cmp_hex_cached(sig_b, sig_c, fkey, 6, B, C, sb, sc)) if by == "H6" else _cmp_by_cached(sig_b, sig_c, fkey, by, B, C, sb, sc)
    movers_chart(s, by)
    show = s.drop(columns=[c for c in ("lat", "lon") if c in s.columns]).rename(columns={"H6": "H6 hexagon"})
    tabs = st.tabs([":material/trending_up: Increasing", ":material/trending_down: Decreasing", ":material/table: All"])
    money = ("Baseline TIV", "Current TIV", "Change", "New business", "Lapsed", "Value change", "Premium change")
    with tabs[0]:
        table(show[show["Change"] > 0].head(100), money=money, pct=("% change", "Share of movement %"), height=360)
    with tabs[1]:
        table(show[show["Change"] < 0].sort_values("Change").head(100), money=money, pct=("% change", "Share of movement %"), height=360)
    with tabs[2]:
        table(show, money=money, pct=("% change", "Share of movement %"), height=360)
        downloads(show, f"tiv_change_by_{by.replace(' ', '_')}", "cmpby")
    st.subheader("Largest building-level changes")
    mv = ex.movers(B, C, sb, sc, n=2000)
    stat = st.segmented_control("Show", ["All", "New", "Lapsed", "Continuing"], default="All", key="cmp_mv")
    if stat and stat != "All":
        mv = mv[mv["Status"] == stat]
    table(mv.head(500), money=("Baseline TIV", "Current TIV", "Change"), height=380)
    downloads(mv, "building_changes", "cmpmv")
    with st.expander("Data quality: baseline vs current", icon=":material/rule:"):
        dqc = ex.dq_compare(B, C)
        dqc["Severity"] = dqc["Severity"].map(SEV_TEXT)
        tb, tc = ex.totals(B), ex.totals(C)
        st.caption(f"TIV-weighted DQ score {tb['dq']:.0f} → {tc['dq']:.0f}, precise geocode {tb['precise']:.0f}% → {tc['precise']:.0f}% of TIV")
        table(dqc, money=(), pct=("Baseline % TIV", "Current % TIV"))


def page_about(d, x, f):
    st.title("Definitions")
    st.markdown("<p class='ex-sub'>How each figure is worked out, every data-quality check, and the assumptions to confirm.</p>", unsafe_allow_html=True)
    st.caption(f"Engine {ex.VERSION} ({ex.VERSION_DATE}), {'Uber H3' if ex.HAS_H3 else 'equal-area'} hexagons, source {d.attrs.get('source', '')} "
               f"({d.attrs.get('raw_columns', '?')} columns)" + (f", read {d.attrs['timings']['read']:.1f}s, prepared {d.attrs['timings']['prepare']:.1f}s" if d.attrs.get("timings") else ""))
    table(pd.DataFrame(ex.DEFINITIONS, columns=["Item", "Definition"]), money=())
    st.subheader("Data quality checks")
    table(pd.DataFrame([{"ID": r.id, "Area": r.area, "Severity": SEV_TEXT[r.severity], "Check": r.title, "Why it matters": r.why} for r in ex.DQ_RULES]), money=())
    st.subheader("Geocode match codes")
    st.dataframe(pd.DataFrame(ex.GEOCODE_TIERS, columns=["Code pattern", "Read as"]), hide_index=True)
    for n in d.attrs.get("schema_notes", []):
        st.caption(":material/info: " + n)


# ----------------------------------------------------------------------------------------------------------------------
# main
# ----------------------------------------------------------------------------------------------------------------------
SECTIONS = [("overview", "Overview", ":material/dashboard:"), ("map", "Map", ":material/map:"), ("hazards", "Hazards", ":material/storm:"),
            ("accumulation", "Accumulation", ":material/radar:"), ("compare", "Compare", ":material/compare_arrows:"), ("dq", "Data quality", ":material/rule:"),
            ("actions", "UW actions", ":material/assignment_late:"), ("explore", "Explore", ":material/travel_explore:"), ("about", "Definitions", ":material/menu_book:")]
SECTION_TITLES = {k: t for k, t, _ in SECTIONS}
_SECTION_FN = {"overview": "page_overview", "map": "page_map", "hazards": "page_hazards", "accumulation": "page_accumulation", "compare": "page_compare",
               "dq": "page_dq", "actions": "page_actions", "explore": "page_explore", "about": "page_about"}


def _tools(d, x, f, sig, where):
    """Summary workbook and the Parquet fast copy."""
    if where.button("Summary workbook", icon=":material/table_view:", use_container_width=True, help="Every summary for the current selection, in one Excel file", key="wb_make"):
        st.session_state["wb"] = ex.summary_workbook(x, ex.describe_filters(f))
    if st.session_state.get("wb"):
        where.download_button("Download workbook", st.session_state["wb"], "edw_exposure_summary.xlsx", icon=":material/download:", use_container_width=True, key="wb_dl")
    fc = fast_copy(sig)
    if fc:
        where.download_button(f"Fast copy, {len(fc) / 1e6:,.0f} MB", fc, Path(d.attrs.get("source", "edw")).stem + "_fast.parquet", icon=":material/bolt:", key="fc_dl",
                              use_container_width=True, help="The columns the dashboard uses, as Parquet. Load it next time instead of the Excel file: it opens in about a second.")


def run(embedded: bool = False, edw_source=None):
    """Draw the dashboard. embedded=True inside the RMS Cleansing app: sections in a selector, filters in a panel, no sidebar and no st.navigation.
    edw_source=(name, DataFrame, signature) offers the file already loaded on the AmTrust EDW page."""
    global EMBED, EDW_SOURCE
    EMBED, EDW_SOURCE = embedded, edw_source
    if not embedded:
        st.set_page_config(page_title="Property exposure", page_icon=":material/public:", layout="wide", initial_sidebar_state="auto")
    _inject_css()
    d = current_data()
    if d is None:
        if embedded:
            landing()
            return
        with st.sidebar:
            st.markdown("<div class='ex-brand'>Property exposure</div>", unsafe_allow_html=True)
            st.markdown("<div class='ex-ds'>No extract open.</div>", unsafe_allow_html=True)
        st.navigation([st.Page(landing, title="Property exposure", icon=":material/public:", default=True)], position="hidden").run()
        return
    sig = st.session_state.get("sig")
    if embedded:
        a, b, c = st.columns([5, 1.2, 1.2], vertical_alignment="center")
        a.markdown(f"<div class='ex-bar'><span><b>{esc(d.attrs.get('source', ''))}</b></span><span>{esc(ex.LAYOUTS.get(d.attrs.get('layout'), ''))}</span>"
                   f"<span>Report date <b>{esc(_rd_text(d))}</b></span><span><b>{len(d):,}</b> buildings</span></div>", unsafe_allow_html=True)
        b.button("Change extract", icon=":material/swap_horiz:", use_container_width=True, key="chg", on_click=_change_extract)
        with c.popover("Downloads", icon=":material/download:", use_container_width=True):
            holder = st.container()
    f = sidebar_filters(d)
    x = d[ex.filter_mask(d, f)]
    if embedded:
        _tools(d, x, f, sig, holder)
        ss = st.session_state
        ss.setdefault("xs_section", "Overview")
        titles = [t for _, t, _ in SECTIONS]
        sel = st.segmented_control("Section", titles, key="xs_section", label_visibility="collapsed") if hasattr(st, "segmented_control") else \
            st.radio("Section", titles, key="xs_section", horizontal=True, label_visibility="collapsed")
        key = next((k for k, t, _ in SECTIONS if t == (sel or "Overview")), "overview")
        globals()[_SECTION_FN[key]](d, x, f)          # only the chosen section is worked out
        return
    with st.sidebar:
        st.divider()
        st.markdown(f"<div class='ex-ds'><b>{len(x):,}</b> of {len(d):,} buildings selected<br><b>{esc(ex.fmt_money(x['TIV'].sum()))}</b> TIV</div>", unsafe_allow_html=True)
        _tools(d, x, f, sig, st)
    pages = {k: st.Page((lambda fn=_SECTION_FN[k]: globals()[fn](d, x, f)), title=t, icon=ic, url_path={"dq": "data-quality", "about": "definitions"}.get(k, k), default=(k == "overview"))
             for k, t, ic in SECTIONS}
    PAGES.clear()
    PAGES.update(pages)
    st.navigation(list(pages.values()), position="top").run()


if __name__ == "__main__":
    run()
