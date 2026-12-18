"""
EDW Exposure Dashboard  -  Streamlit front end for edw_exposure.py
==================================================================
    streamlit run edw_exposure_app.py

Optional environment variables (Posit Connect "Vars"):
    EDW_PATH    a file (xlsx / csv / parquet) loaded automatically on start
    STORE_DIR   a folder that survives restarts - the prepared file is cached there, so a reload is instant
"""
from __future__ import annotations

import hashlib
import io
import json
import os
import pickle
import time
from pathlib import Path

import altair as alt
import numpy as np
import pandas as pd
import pydeck as pdk
import streamlit as st

import edw_exposure as ex

st.set_page_config(page_title="EDW Exposure", page_icon=":material/public:", layout="wide", initial_sidebar_state="expanded")

# ----------------------------------------------------------------------------------------------------------------------
# palette (validated reference instance: categorical slots in fixed order, one-hue blue ramp, reserved status colours)
# ----------------------------------------------------------------------------------------------------------------------
SERIES = ["#257de0", "#f47230", "#00b894", "#f2a600", "#ee7fac", "#008a17", "#6a4ce2", "#ec4647"]
OTHER = "#b8bfc9"
BLUE_RAMP = ["#cce3fd", "#9dc8f7", "#6aabf1", "#338ced", "#2370cd", "#1757ac", "#0e3d7e"]
STATUS = {"Critical": "#dc3c3d", "Major": "#f18a59", "Minor": "#fbb315", "Good": "#0aac23"}
SEV_ICON = {"Critical": ":material/error:", "Major": ":material/warning:", "Minor": ":material/info:"}
SEV_TEXT = {"Critical": "🔴 Critical", "Major": "🟠 Major", "Minor": "🟡 Minor"}
TEXT, TEXT2, GRID = "#191919", "#666666", "#e9ecef"
GEO_COLOURS = {"Point / parcel": SERIES[0], "Street (exact)": SERIES[2], "Street (interpolated)": SERIES[3], "Area (ZIP / city)": SERIES[1], "No match code": SERIES[4]}

st.markdown("""<style>
[data-testid="stMetricValue"] {font-size: 1.55rem;}
[data-testid="stMetricLabel"] p {font-size: .82rem; color: #666;}
.block-container {padding-top: 1.6rem;}
div[data-testid="stCaptionContainer"] p {color:#666}
</style>""", unsafe_allow_html=True)


# ----------------------------------------------------------------------------------------------------------------------
# data
# ----------------------------------------------------------------------------------------------------------------------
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


@st.cache_data(max_entries=2, show_spinner=False)
def load_prepared(sig: str, _data: bytes, name: str):
    """Read + prepare, cached in memory by file signature and on disk in STORE_DIR."""
    store = _store()
    f = store / f"{sig}_{ex.VERSION}.pkl" if store else None
    if f and f.exists():
        try:
            return pickle.loads(f.read_bytes())
        except Exception:
            pass
    t0 = time.time()
    raw = ex.read_edw(_data, name)
    t1 = time.time()
    d = ex.prepare(raw)
    d.attrs["timings"] = {"read": t1 - t0, "prepare": time.time() - t1}
    d.attrs["source"] = name
    d.attrs["raw_columns"] = len(raw.columns)
    if f:
        try:
            tmp = f.with_suffix(".tmp")
            tmp.write_bytes(pickle.dumps(d, protocol=5))
            tmp.replace(f)
        except OSError:
            pass
    return d


def get_data():
    ss = st.session_state
    with st.sidebar:
        st.markdown("### :material/public: EDW Exposure")
        up = st.file_uploader("Property EDW extract", type=["xlsx", "xlsm", "csv", "txt", "parquet"], help="The full extract (all columns). CSV or Parquet loads much faster than Excel.",
                              label_visibility="collapsed")
    data, name = None, None
    if up is not None:
        data, name = up.getvalue(), up.name
    elif os.environ.get("EDW_PATH") and Path(os.environ["EDW_PATH"]).exists():
        p = Path(os.environ["EDW_PATH"])
        data, name = p.read_bytes(), p.name
    if data is None:
        return None
    sig = hashlib.md5(data).hexdigest()
    try:
        with st.spinner(f"Reading and preparing {name} - the first load of a large Excel file takes a minute; after that it is cached ..."):
            d = load_prepared(sig, data, name)
    except ex.EdwSchemaError as e:
        st.error(str(e), icon=":material/error:")
        st.stop()
    ss["sig"] = sig
    register_snapshot(sig, d)
    return d


# ----------------------------------------------------------------------------------------------------------------------
# snapshots: every file loaded is kept (in STORE_DIR when it is set, otherwise for this session) so two can be compared
# ----------------------------------------------------------------------------------------------------------------------
def _meta(sig, d):
    rd = d.attrs.get("report_date")
    return {"sig": sig, "name": d.attrs.get("source", ""), "report_date": rd.strftime("%Y-%m-%d") if rd is not None else "", "rows": len(d),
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
    """Known files, newest report date first: this session's plus those saved in STORE_DIR whose prepared copy still exists."""
    s = _store()
    allm = {k: v for k, v in _read_index().items() if s and (s / f"{k}_{ex.VERSION}.pkl").exists()}
    allm.update(st.session_state.get("snap_meta", {}))
    return sorted(allm.values(), key=lambda m: (m.get("report_date", ""), m.get("loaded", "")), reverse=True)


@st.cache_data(max_entries=4, show_spinner=False)
def _load_pickled(sig: str, version: str):
    return pickle.loads((_store() / f"{sig}_{version}.pkl").read_bytes())


def get_snapshot(sig):
    fr = st.session_state.get("snap_frames", {})
    if sig in fr:
        return fr[sig]
    return _load_pickled(sig, ex.VERSION)


def snap_label(m):
    return f"{m.get('report_date') or 'no report date'} · {m['name']} · {m['rows']:,} rows · {ex.fmt_money(m['tiv'])}"


# ----------------------------------------------------------------------------------------------------------------------
# filters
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


def sidebar_filters(d) -> dict:
    f = {}
    with st.sidebar:
        st.caption(f"{d.attrs.get('source', '')} · {len(d):,} rows")
        for c in MAIN_FILTERS:
            f[c] = st.multiselect(ex.DIM_LABEL.get(c, c), _options(d, c), key=f"f_{c}", placeholder="All")
        with st.expander("More filters", icon=":material/tune:"):
            for c in MORE_FILTERS:
                f[c] = st.multiselect(ex.DIM_LABEL.get(c, c), _options(d, c), key=f"f_{c}", placeholder="All")
            mx = float(d["TIV"].max() or 1)
            lo, hi = st.select_slider("Location TIV", options=[0, 1e5, 2.5e5, 5e5, 1e6, 2.5e6, 5e6, 1e7, 2.5e7, 5e7, 1e8, max(mx, 1e8 + 1)],
                                      value=(0, max(mx, 1e8 + 1)), format_func=lambda v: ex.fmt_money(v) if v < 1e8 + 1 else "Max", key="f_tiv")
            if (lo, hi) != (0, max(mx, 1e8 + 1)):
                f["tiv"] = (lo, hi)
            f["precise_only"] = st.toggle("Street / point geocodes only", key="f_precise", help="Leaves out area-level (ZIP / city centroid) geocodes and rows without coordinates.")
        f["text"] = st.text_input("Search policy, insured or address", key="f_text", placeholder="e.g. WPP2012 or Main St")
        if st.button("Clear filters", icon=":material/filter_alt_off:", use_container_width=True):
            for k in list(st.session_state):
                if k.startswith("f_"):
                    del st.session_state[k]
            st.rerun()
    return {k: v for k, v in f.items() if v}


# ----------------------------------------------------------------------------------------------------------------------
# chart helpers
# ----------------------------------------------------------------------------------------------------------------------
def _theme(ch, height=None):
    if height:
        ch = ch.properties(height=height)
    return (ch.configure_axis(labelFontSize=11, titleFontSize=11, labelColor=TEXT2, titleColor=TEXT2, gridColor=GRID, domain=False, tickColor=GRID)
              .configure_view(stroke=None).configure_legend(labelFontSize=11, titleFontSize=11, orient="top", direction="horizontal", labelColor=TEXT, symbolType="square")
              .configure(font="Source Sans Pro, Segoe UI, sans-serif"))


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
            c.metric(label, value, help=helptext, border=True)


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


TOOLTIP_STYLE = {"backgroundColor": "#ffffff", "color": TEXT, "fontSize": "12px", "border": "1px solid #dfe3e8", "borderRadius": "6px", "padding": "8px 10px",
                 "boxShadow": "0 2px 8px rgba(0,0,0,.12)"}


# ----------------------------------------------------------------------------------------------------------------------
# pages
# ----------------------------------------------------------------------------------------------------------------------
def page_overview(d, x, f):
    st.header("Portfolio overview")
    filters_line(f)
    t = ex.totals(x)
    kpis([("TIV", ex.fmt_money(t["tiv"]), "Building + contents + BI limits"), ("Premium", ex.fmt_money(t["premium"]), "PropertyPremium"),
          ("Rate per $100", f"{t['rate']:.3f}", "Premium per $100 of TIV"), ("Policies", f"{t['policies']:,}", None),
          ("Buildings", f"{t['locations']:,}", f"{t['sites']:,} sites (policy + location)"),
          ("Precise geocode", f"{t['precise']:.0f}% TIV", "Point / parcel or street level"), ("DQ score", f"{t['dq']:.0f}/100", "TIV-weighted; see Data quality")])
    if not len(x):
        return
    c = ex.concentration(x)
    st.caption(f"Largest state **{c['top_state']}** {c['top_state_pct']:.0f}% of TIV · top 5 states {c['top5_states_pct']:.0f}% · top 10 policies {c['top10_policies_pct']:.1f}% · "
               f"largest county **{c['top_county']}** {md(c['top_county_tiv'])} · largest building {md(t['largest'])} · state HHI {c['hhi_states']:,.0f}")
    left, right = st.columns(2, gap="large")
    with left:
        dim = st.selectbox("Break down by", ["State", "Profit centre", "Sales region", "Product", "Segment", "Company", "Construction", "Occupancy", "Underwriter", "Agent"],
                           key="ov_dim")
        meas = st.segmented_control("Measure", ["TIV", "Premium", "Locations", "Policies"], default="TIV", key="ov_meas") or "TIV"
        bar(ex.top_n(ex.summarize(x, dim), dim, meas, 15), dim, meas)
    with right:
        dim2 = st.selectbox("Characteristic", ["Year built", "TIV band", "Construction", "Stories", "Floor area", "Sprinklered", "PPC", "Roof age", "Deductible",
                                               "ITV band", "Geocode", "Coast band", "Business"], key="ov_dim2", format_func=lambda c: ex.DIM_LABEL.get(c, c))
        s = ex.summarize(x, dim2)
        bar(s, dim2, "TIV", ordered=dim2 in ex.ORDERED_DIMS, sort_desc=dim2 not in ex.ORDERED_DIMS)
    st.subheader("Largest policies")
    table(ex.policy_table(x, 25), height=420)


def page_map(d, x, f):
    st.header("Exposure map")
    filters_line(f)
    if not x["Has coords"].any():
        st.warning("No rows with usable coordinates in the current selection.", icon=":material/location_off:")
        return
    c1, c2, c3, c4, c5 = st.columns([1.1, 1.2, 1, 1, 1])
    layer = c1.segmented_control("Show", ["Hexagons", "Points"], default="Hexagons", key="mp_layer") or "Hexagons"
    res = c2.select_slider("Hexagon size", options=list(ex.H3_RES), value=6, format_func=lambda r: f"{ex.H3_RES[r]} (res {r})", key="mp_res",
                           help="Uber H3 hexagons" if ex.HAS_H3 else "Equal-area hexagons (install h3 for Uber H3)")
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
        tip = ("<b>{Place}</b><br/>TIV <b>{tiv_s}</b> · {Locations} buildings · {Policies} policies<br/>Premium {prem_s}<br/>DQ score {dq_s} · coarse geocode {coarse_s}"
               "<br/>Wildfire {wf_s} · nearest coast {coast_s}")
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
        tip = "<b>{n}</b><br/>{a}<br/>TIV <b>{v}</b> · {p}<br/>Geocode: {g}"
        st.caption("  ".join(f"<span style='color:{cmap[k]}'>●</span> {k}" for k in cmap) + f"  <span style='color:{OTHER}'>●</span> Other", unsafe_allow_html=True)
        if len(x[x["Has coords"]]) > mx:
            st.caption(f"Showing the {mx:,} largest of {int(x['Has coords'].sum()):,} located buildings.")
    st.pydeck_chart(pdk.Deck(layers=layers, initial_view_state=view, map_style="light", tooltip={"html": tip, "style": TOOLTIP_STYLE}), height=640, use_container_width=True)
    if layer == "Hexagons":
        st.caption(f"{len(h):,} hexagons · colour = {metric} ({scale} scale), light to dark · {'Uber H3' if ex.HAS_H3 else 'equal-area'} resolution {res} ({ex.H3_RES[res]}).")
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
    st.header("Accumulation")
    filters_line(f)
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
    k1.metric("TIV", ex.fmt_money(inside["TIV"].sum()), border=True)
    k2.metric("Buildings", f"{len(inside):,}", border=True)
    k3.metric("Policies", f"{inside['Policy'].nunique():,}", border=True)
    k4.metric("Terrorism covered", f"{inside.loc[inside['Terror cover'].astype(str) == 'Covered', 'TIV'].sum() / max(inside['TIV'].sum(), 1) * 100:.0f}% TIV", border=True)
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
    st.header("Hazards")
    filters_line(f)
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
    st.header("Data quality")
    filters_line(f)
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
          ("Checks failing", f"{int((s['Rows'] > 0).sum())} of {len(s)}", None)])
    for note in d.attrs.get("schema_notes", []):
        st.caption(":material/info: " + note)
    view = s[s["Rows"] > 0].copy()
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
    st.header("Underwriting actions")
    filters_line(f)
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
    st.header("Explore")
    filters_line(f)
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
                pick = st.selectbox("Building", hit.index[:200], format_func=lambda i: f"{hit.at[i, 'Policy']} L{int(hit.at[i, 'LocNum'])} B{int(hit.at[i, 'BldgNum'])} · "
                                                                                         f"{hit.at[i, 'Insured']} · {hit.at[i, 'Address']}, {hit.at[i, 'City']} · {ex.fmt_money(hit.at[i, 'TIV'])}")
                r = hit.loc[pick]
                itv_s = "" if pd.isna(r["ITV"]) else f"{r['ITV'] * 100:.0f}%"
                yb_s = "" if pd.isna(r["YearBuilt"]) else str(int(r["YearBuilt"]))
                ll_s = "" if pd.isna(r["Lat"]) else f"{r['Lat']:.5f}, {r['Lon']:.5f}"
                fails = [f"{SEV_TEXT[rr.severity]} {rr.id} {rr.title}" for rr in ex.DQ_RULES if bool(r[rr.col])]
                a, b, c = st.columns(3)
                a.markdown(f"**{r['Insured']}**  \n{r['Address']}, {r['City']} {r['State']} {r['ZIP']}  \nPolicy {r['Policy']} · location {int(r['LocNum'])} · building {int(r['BldgNum'])}  \n"
                           f"{r['Product']} · {r['Segment']} · {r['Business']}  \nUW {r['Underwriter']} · agent {r['Agent']}")
                b.markdown(f"TIV **{md(r['TIV'])}** (building {md(r['Building'])}, contents {md(r['Contents'])}, BI {md(r['BI'])})  \n"
                           f"Premium {md(r['Premium'])} · ITV {itv_s}  \n"
                           f"{r['Construction']} · built {yb_s} · {r['Stories']} storeys · sprinklered {r['Sprinklered']} · PPC {r['PPC']}")
                cm = r["Coast miles"]
                c.markdown(f"Geocode **{r['Geocode']}** ({r['GeoCode raw']}) · {ll_s}  \n"
                           f"Coast {'over 60' if np.isinf(cm) else ('-' if pd.isna(cm) else f'{cm:.1f}')} miles · wildfire {r['hz_wildfire'] if pd.notna(r['hz_wildfire']) else 'not scored'} · "
                           f"hail {r['hz_hail'] if pd.notna(r['hz_hail']) else '-'} · tornado {r['hz_tornado'] if pd.notna(r['hz_tornado']) else '-'}  \n"
                           f"DQ score **{r['DQ score']:.0f}**" + ("  \n" + "  \n".join(fails) if fails else " · no issues"))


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
    x = x.assign(Area=(x[lab_col].astype(str) + ("  ·" + x[by].astype(str).str[2:9] if by == "H6" else "")))     # H3 ids differ in their first characters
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
    st.header("Compare two files")
    snaps = list_snapshots()
    with st.expander("Add a file to compare with" + ("" if len(snaps) > 1 else " - load the earlier month here"), icon=":material/upload_file:", expanded=len(snaps) < 2):
        up2 = st.file_uploader("Another EDW extract", type=["xlsx", "xlsm", "csv", "txt", "parquet"], key="cmp_up", label_visibility="collapsed")
        if up2 is not None:
            data2 = up2.getvalue()
            sig2 = hashlib.md5(data2).hexdigest()
            if sig2 not in st.session_state.get("snap_frames", {}):
                try:
                    with st.spinner(f"Reading and preparing {up2.name} ..."):
                        register_snapshot(sig2, load_prepared(sig2, data2, up2.name))
                except ex.EdwSchemaError as e:
                    st.error(str(e), icon=":material/error:")
                snaps = list_snapshots()
        st.caption("Every file loaded is kept " + ("in STORE_DIR, so earlier months stay available after a restart." if _store() else
                                                    "for this session only. Set STORE_DIR on Posit Connect to keep a monthly history."))
    if len(snaps) < 2:
        st.info("Load a second extract (for example last month's) to see what has changed.", icon=":material/compare_arrows:")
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
    filters_line(f)
    if f:
        st.caption("The sidebar filters are applied to both files.")
    fkey = hashlib.md5(json.dumps(f, sort_keys=True, default=str).encode()).hexdigest()
    with st.spinner("Matching buildings ..."):
        sb, sc, t = _cmp_cached(sig_b, sig_c, fkey, B, C)
    kpis([("TIV change", ("+" if t["change"] >= 0 else "") + ex.fmt_money(t["change"]), f"{t['change_pct']:+.1f}% · {ex.fmt_money(t['base_tiv'])} → {ex.fmt_money(t['cur_tiv'])}"),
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
        st.markdown("**Change by H6 hexagon (~3 km)**")
        h = _cmp_by_cached(sig_b, sig_c, fkey, "H6", B, C, sb, sc)
        m1, m2, m3 = st.columns([1, 1, 1.4])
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
        tip = ("<b>{Place}</b><br/>Change <b>{Change_s}</b> ({pct_s})<br/>{Baseline_TIV_s} → {Current_TIV_s}<br/>New {New_business_s} · lapsed {Lapsed_s} · "
               "value {Value_change_s}<br/>{Baseline buildings} → {Current buildings} buildings")
        keep = ["H6", "Place", "colour", "lat", "lon", "Baseline buildings", "Current buildings"] + [c for c in hv.columns if c.endswith("_s")]
        hv = hv[keep]
        if ex.HAS_H3:
            layer = pdk.Layer("H3HexagonLayer", hv, get_hexagon="H6", get_fill_color="colour", pickable=True, stroked=True, get_line_color=[255, 255, 255, 120],
                              line_width_min_pixels=0.4, auto_highlight=True)
        else:
            layer = pdk.Layer("ColumnLayer", hv, get_position=["lon", "lat"], get_fill_color="colour", radius=2700, disk_resolution=6, pickable=True)
        st.pydeck_chart(pdk.Deck(layers=[layer], initial_view_state=fit_view(C["Lat"], C["Lon"]), map_style="light", tooltip={"html": tip, "style": TOOLTIP_STYLE}),
                        height=560, use_container_width=True)
        st.caption("<span style='color:#9e1c1c'>■</span> more exposure  <span style='color:#bdbdbd'>■</span> no change  <span style='color:#0e3d7e'>■</span> less exposure"
                   f" · darker = bigger change ({cscale} shading) · {len(h):,} hexagons.", unsafe_allow_html=True)
    st.subheader("Which areas are growing and shrinking")
    by = st.selectbox("Area or group", ex.COMPARE_DIMS, format_func=lambda c: {"H6": "H6 hexagon (~3 km)", **ex.DIM_LABEL}.get(c, c), key="cmp_by")
    s = h if by == "H6" else _cmp_by_cached(sig_b, sig_c, fkey, by, B, C, sb, sc)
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
        st.caption(f"TIV-weighted DQ score {tb['dq']:.0f} → {tc['dq']:.0f} · precise geocode {tb['precise']:.0f}% → {tc['precise']:.0f}% of TIV")
        table(dqc, money=(), pct=("Baseline % TIV", "Current % TIV"))


def page_about(d, x, f):
    st.header("Definitions and assumptions")
    st.caption(f"Engine {ex.VERSION} ({ex.VERSION_DATE}) · {'Uber H3' if ex.HAS_H3 else 'equal-area'} hexagons · source {d.attrs.get('source', '')} "
               f"({d.attrs.get('raw_columns', '?')} columns)" + (f" · read {d.attrs['timings']['read']:.1f}s, prepared {d.attrs['timings']['prepare']:.1f}s" if d.attrs.get("timings") else ""))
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
def main():
    d = get_data()
    if d is None:
        st.title("EDW Exposure")
        st.info("Load the full Property EDW extract in the sidebar (Excel, CSV or Parquet). Every column of the extract is used; "
                "the first load of a 130k-row Excel file takes about a minute, then it is cached.", icon=":material/upload_file:")
        st.stop()
    f = sidebar_filters(d)
    x = d[ex.filter_mask(d, f)]
    with st.sidebar:
        st.caption(f"**{len(x):,}** of {len(d):,} buildings · {md(x['TIV'].sum())} TIV")
        if st.button("Summary workbook", icon=":material/table_view:", use_container_width=True, help="Every summary for the current filters"):
            st.session_state["wb"] = ex.summary_workbook(x, ex.describe_filters(f))
        if st.session_state.get("wb"):
            st.download_button("Download workbook", st.session_state["wb"], "edw_exposure_summary.xlsx", icon=":material/download:", use_container_width=True)
    pages = [st.Page(lambda: page_overview(d, x, f), title="Overview", icon=":material/dashboard:", url_path="overview", default=True),
             st.Page(lambda: page_map(d, x, f), title="Map", icon=":material/map:", url_path="map"),
             st.Page(lambda: page_accumulation(d, x, f), title="Accumulation", icon=":material/radar:", url_path="accumulation"),
             st.Page(lambda: page_hazards(d, x, f), title="Hazards", icon=":material/storm:", url_path="hazards"),
             st.Page(lambda: page_dq(d, x, f), title="Data quality", icon=":material/rule:", url_path="data-quality"),
             st.Page(lambda: page_actions(d, x, f), title="UW actions", icon=":material/assignment_late:", url_path="actions"),
             st.Page(lambda: page_compare(d, x, f), title="Compare", icon=":material/compare_arrows:", url_path="compare"),
             st.Page(lambda: page_explore(d, x, f), title="Explore", icon=":material/travel_explore:", url_path="explore"),
             st.Page(lambda: page_about(d, x, f), title="Definitions", icon=":material/menu_book:", url_path="definitions")]
    st.navigation(pages, position="top").run()


main()
