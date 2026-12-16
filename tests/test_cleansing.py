"""
Regression tests for the cleansing engine (no browser needed).

    pip install pytest
    pytest tests

app.py starts the Streamlit page when it is imported, so the tests load everything above the final main() call
with a do-nothing stand-in for Streamlit. Nothing is written outside a temporary folder.
"""
import os
import sys
import tempfile
import types
from pathlib import Path

import pandas as pd
import pytest

APP = Path(__file__).resolve().parents[1] / "app.py"


class _Any:
    def __getattr__(self, k):
        return _Any()

    def __call__(self, *a, **k):
        return a[0] if (a and callable(a[0]) and not k) else _Any()

    def __iter__(self):
        return iter([])

    def __bool__(self):
        return False


@pytest.fixture(scope="session")
def app():
    try:
        pd.set_option("future.infer_string", False)          # pandas 3: behave like the pandas 2 the app is pinned to
    except Exception:
        pass
    stub = types.ModuleType("streamlit")
    stub.__getattr__ = lambda k: _Any()
    saved = sys.modules.get("streamlit")
    sys.modules["streamlit"] = stub
    os.environ["STORE_DIR"] = tempfile.mkdtemp()
    src = APP.read_text(encoding="utf-8")
    src = src[:src.rstrip().rfind("\nmain()")]
    mod = types.ModuleType("rms_app")
    exec(compile(src, str(APP), "exec"), mod.__dict__)
    if saved is not None:
        sys.modules["streamlit"] = saved
    return mod


@pytest.fixture()
def demo(app):
    lib = app.Library(tempfile.mkdtemp())
    raw = app.make_demo(60)
    cols = [c for c in raw.columns if c not in ("_row", "_id")]
    mapping = {c: v[0] for c, v in app.suggest_mapping(cols, lib).items() if v[0]}
    return lib, raw, mapping


def run(app, demo, raw=None, **settings):
    lib, raw0, mapping = demo
    res = app.build(raw0 if raw is None else raw, mapping, {**app.DEFAULTS, **settings}, dict(app.PROJECT_DEFAULTS), lib, {}, {})
    return res, res["qc"].set_index("ID")


# ---- deductibles ------------------------------------------------------------------------------------------------------
@pytest.mark.parametrize("text, aop, wind, status", [
    ("5%", 0.05, None, "ok"),
    ("5000", 5000, None, "ok"),
    ("$1,000 AOP", 1000, None, "ok"),
    ("$2,500 per occurrence", 2500, None, "ok"),
    ("10K", 10000, None, "ok"),
    ("None", 0, None, "ok"),
    ("1000 AOP / 5% Wind", 1000, 0.05, "ok"),
    ("$5,000 AOP; 2% Named Storm", 5000, 0.02, "ok"),
    ("5% W/H, $2,500 AOP", 2500, 0.05, "ok"),
    ("$1,000 all other perils / $5,000 wind/hail", 1000, 5000, "ok"),
    ("2,500 / 2,500", 2500, None, "ok"),
    ("2% / $25,000 min", 0.02, None, "assumed"),
    ("2% min $5,000", 0.02, None, "assumed"),
    ("5% (min $2,500)", 0.05, None, "assumed"),
    ("2% of TIV subject to a minimum of $10,000", 0.02, None, "assumed"),
    ("1,000/2,500", 2500, None, "assumed"),                    # unchanged from before: the last amount
    ("1% Hurricane", None, 0.01, "assumed"),
    ("N/A", 0, None, "assumed"),
    ("TBD", None, None, "bad"),
])
def test_parse_ded_parts(app, text, aop, wind, status):
    a, w, _note, s = app.parse_ded_parts(text)
    assert s == status
    assert (a != a) if aop is None else a == pytest.approx(aop)
    assert (w != w) if wind is None else w == pytest.approx(wind)


def test_deductibles_in_files_and_checks(app, demo):
    raw = demo[1].copy()
    raw.loc[1, "Deductible"] = "2% / $25,000 min"
    raw.loc[2, "Deductible"] = "TBD"
    raw.loc[3, "Deductible"] = "1000 AOP / 5% Wind"
    res, qc = run(app, demo, raw)
    loc = res["loc"]
    assert loc.loc[1, "EQSITEDED"] == "0.02"
    assert loc.loc[3, "EQSITEDED"] == "1000" and loc.loc[3, "WSSITEDED"] == "0.05" and loc.loc[3, "TOSITEDED"] == "0.05"
    assert qc.loc["Q42", "Status"] == "FAIL" and qc.loc["Q42", "Rows"] == 1
    assert qc.loc["Q43", "Status"] == "WARN"
    rid = int(res["work"]["_id"].iloc[2])                       # correcting the row clears Q42
    res2 = app.build(raw, demo[2], dict(app.DEFAULTS), dict(app.PROJECT_DEFAULTS), demo[0], {}, {rid: {"Deductible": "2500"}})
    assert res2["qc"].set_index("ID").loc["Q42", "Status"] == "PASS"
    assert res2["loc"]["EQSITEDED"].iloc[2] == "2500"


# ---- dates ------------------------------------------------------------------------------------------------------------
def _with_dates(raw, values):
    r = raw.copy()
    r["Eff Date"] = values
    r["Exp Date"] = [v[:-1] + "7" for v in values]
    return r


def test_uk_dates_read_one_way_even_when_setting_is_us(app, demo):
    vals = ["13/04/2026" if i % 2 else "03/04/2026" for i in range(len(demo[1]))]
    res, qc = run(app, demo, _with_dates(demo[1], vals), dayfirst=False)
    assert set(res["loc"]["INCEPTDATE"]) == {"04/03/2026", "04/13/2026"}      # 3 April and 13 April - never 4 March
    assert qc.loc["Q44", "Status"] == "WARN" and qc.loc["Q04", "Rows"] == 0


def test_ambiguous_dates_follow_the_setting(app, demo):
    vals = ["03/04/2026"] * len(demo[1])
    assert set(run(app, demo, _with_dates(demo[1], vals), dayfirst=False)[0]["loc"]["INCEPTDATE"]) == {"03/04/2026"}
    assert set(run(app, demo, _with_dates(demo[1], vals), dayfirst=True)[0]["loc"]["INCEPTDATE"]) == {"04/03/2026"}


def test_mixed_orders_are_not_guessed(app, demo):
    vals = ["13/04/2026" if i % 2 else "04/13/2026" for i in range(len(demo[1]))]
    res, qc = run(app, demo, _with_dates(demo[1], vals), dayfirst=True)
    assert qc.loc["Q04", "Rows"] == len(vals) // 2 and qc.loc["Q44", "Status"] == "WARN"


def test_iso_and_excel_dates_unaffected(app):
    for v in ("2026-04-03", "20260403", "46115"):
        assert app.parse_date(v, False) == app.parse_date(v, True) == pd.Timestamp(2026, 4, 3)


# ---- every built-in account still builds ------------------------------------------------------------------------------
def test_builtin_accounts_build(app):
    lib = app.Library(tempfile.mkdtemp())
    raw = app.make_demo(200, 3)
    cols = [c for c in raw.columns if c not in ("_row", "_id")]
    for name, prof in lib.profiles().items():
        S = app.apply_profile_settings(dict(app.DEFAULTS), prof)
        mapping = {c: v[0] for c, v in app.suggest_mapping(cols, lib, prof).items() if v[0]}
        res = app.build(raw, mapping, S, dict(app.PROJECT_DEFAULTS), lib, app.profile_overrides(prof), {})
        loc, acc = app.final_frames(res, S)
        assert len(loc.columns) and len(acc.columns), name


# ---- smart matching ---------------------------------------------------------------------------------------------------
def _variants(d):
    w = d.split()
    return [" ".join(reversed(w)), d + " - 2 storey", "Bldg: " + d, d.replace("a", "", 1) if "a" in d else d + "x", d.lower().replace("and", "&")]


def test_smart_matching_uses_what_people_coded(app):
    lib = app.Library(tempfile.mkdtemp())
    pairs = [(d, c) for d, c in app.seed()["con_map"] if len(d.split()) >= 2]
    tot = right = 0
    for d, c in pairs:
        for v in _variants(d):
            tot += 1
            right += app.CodeBook("con", lib, {}, "0").resolve(v)[0] == c
    assert right / tot >= 0.9                                   # 52% before smart matching


def test_account_choice_is_learned_for_similar_wording(app):
    lib = app.Library(tempfile.mkdtemp())
    cb = app.CodeBook("con", lib, {app.norm_desc("Brick veneer over timber frame"): "1"}, "0")
    code, src, conf = cb.resolve("Timber frame, brick veneer")
    assert (code, src) == ("1", "Similar") and conf < 100        # used, and shown for review


def test_everyday_terms_keep_the_curated_rules(app):
    lib = app.Library(tempfile.mkdtemp())
    for t, code in (("Frame", "1"), ("Joisted Masonry", None), ("Fire Resistive", None)):
        r = app.CodeBook("con", lib, {}, "0").resolve(t)
        assert r[1] != "Similar" or r[2] >= 72, t


# ---- repository of fixes ----------------------------------------------------------------------------------------------
def test_fixes_are_remembered_and_follow_the_address(app, demo):
    lib, raw, mapping = demo
    lib.create_profile("Acct")
    S = {**app.DEFAULTS, "profile": "Acct"}
    raw = raw.copy()
    for j in (2, 7, 30):
        raw.loc[j, "Deductible"] = "TBD"
    res = app.build(raw, mapping, S, dict(app.PROJECT_DEFAULTS), lib, {}, {})
    ids = res["work"]["_id"]
    edits = {int(ids[j]): {"Deductible": "2500"} for j in (2, 7, 30)}
    edits[int(ids[5])] = {"Yearbuilt description": "1987"}
    ents = app.fix_entries_from_edits(raw, mapping, edits, "Acct")
    assert {(e["f"], e["s"]) for e in ents} == {("Deductible", "value"), ("Yearbuilt description", "location")}
    lib.remember_fixes(ents)
    ren = raw.sample(frac=1, random_state=4).reset_index(drop=True)          # renewal: new policy numbers, new row order
    ren["_id"] = range(len(ren))
    ren["Policy No"] = ren["Policy No"].str.replace("POL", "REN")
    res2 = app.build(ren, mapping, S, dict(app.PROJECT_DEFAULTS), lib, {}, {})
    qc = res2["qc"].set_index("ID")
    assert qc.loc["Q42", "Status"] == "PASS" and qc.loc["Q45", "Status"] == "INFO"
    w = res2["work"]
    j = w.index[w["Street (SOV)"] == raw.loc[5, "Address 1"]][0]
    assert res2["loc"].at[j, "YEARBUILT"].endswith("1987")
    other = app.build(ren, mapping, {**S, "profile": "General"}, dict(app.PROJECT_DEFAULTS), lib, {}, {})
    assert other["qc"].set_index("ID").loc["Q45", "Status"] == "PASS"         # another account is not touched
    k = next(iter(lib.d["fixes"]))
    assert lib.delete_fixes([k]) == 1 and k not in lib.d["fixes"]


# ---- columns recognised from their values ------------------------------------------------------------------------------
def test_columns_recognised_from_values(app, demo):
    lib, raw, _m = demo
    cols = [c for c in raw.columns if c not in ("_row", "_id")]
    base = app.suggest_mapping(cols, lib)
    ren = {c: f"Field_{i}" for i, c in enumerate(cols)}
    r2 = raw.rename(columns=ren)
    samples = {c: [v for v in r2[c].drop_duplicates().tolist() if v] for c in ren.values()}
    sug = app.suggest_mapping(list(ren.values()), lib, None, samples)
    got = {c: sug[ren[c]][0] for c in cols if sug[ren[c]][0]}
    assert len(got) >= 8
    assert all(base[c][0] == f for c, f in got.items())                         # never a wrong field
    with_headers = app.suggest_mapping(cols, lib, None, {c: [v for v in raw[c].tolist() if v] for c in cols})
    assert with_headers == base                                                 # known headers are unchanged


# ---- safe storage -----------------------------------------------------------------------------------------------------
def test_saves_do_not_overwrite_each_other(app):
    import json
    d = tempfile.mkdtemp()
    a, b = app.Library(d), app.Library(d)                      # two server processes
    a.create_profile("X")
    b.refresh()
    a.d["profiles"]["X"]["settings"]["currency"] = "GBP"
    a.save()
    b.learn_columns({"Some New Header": "Premium"})            # b still holds the old copy of X
    disk = json.loads(a.file.read_text(encoding="utf-8"))
    assert disk["profiles"]["X"]["settings"]["currency"] == "GBP"
    assert any(e.get("o") == "Some New Header" for e in disk["col_map"].values())
    a.refresh()
    b.refresh()
    a.delete_profile("X")
    b.learn_columns({"Other Header": "Premium"})
    assert "X" not in json.loads(a.file.read_text(encoding="utf-8"))["profiles"]   # a deletion is not brought back


def test_threads_saving_at_once(app):
    import json
    import threading
    lib = app.Library(tempfile.mkdtemp())
    bad = []

    def w():
        for i in range(60):
            lib.d["col_map"][f"k{threading.get_ident()}_{i}"] = {"f": "Premium", "o": "x"}
            if not lib.save():
                bad.append(lib.note)
    ts = [threading.Thread(target=w) for _ in range(4)]
    [t.start() for t in ts]
    [t.join() for t in ts]
    disk = json.loads(lib.file.read_text(encoding="utf-8"))
    assert not bad and sum(1 for k in disk["col_map"] if k.startswith("k")) == 240


def test_damaged_file_never_wipes_the_library(app):
    d = tempfile.mkdtemp()
    a = app.Library(d)
    a.create_profile("Keep")
    a.save()
    (Path(d) / "library.json").write_text('{"col_map": {"broken', encoding="utf-8")
    b = app.Library(d)
    assert "Keep" in b.d["profiles"]
    assert any(f.name.startswith("library.damaged-") for f in Path(d).iterdir())


# ---- since last time --------------------------------------------------------------------------------------------------
def test_since_last_time(app, demo):
    import numpy as np
    lib, raw, mapping = demo
    S, P = dict(app.DEFAULTS), dict(app.PROJECT_DEFAULTS)
    last = app.build(raw, mapping, S, P, lib, {}, {})
    snap = app.location_snapshot(last["work"])
    ren = raw.sample(frac=1, random_state=2).reset_index(drop=True)
    ren["Policy No"] = ren["Policy No"].str.replace("POL", "REN")
    ren["_id"] = np.arange(len(ren))
    j = ren.index[ren["Building Limit"].map(lambda v: app.parse_num(v) > 1e6)][0]
    ren.loc[j, "Building Limit"] = str(app.parse_num(ren.loc[j, "Building Limit"]) * 10)
    ren = ren.drop(index=7).reset_index(drop=True)
    res = app.build(ren, mapping, S, P, lib, {}, {}, prior={"df": snap, "label": "last year"})
    rn = res["renewal"]
    b = rn["bridge"]
    assert rn["counts"]["gone"] == 1 and rn["counts"]["changed"] >= 1
    assert abs(b["last"] - b["gone"] + b["new"] + b["change"] - b["now"]) < 1
    assert res["qc"].set_index("ID").loc["Q46", "Status"] == "WARN"
    loc, _acc = app.final_frames(last, S)                              # last year's LOC file gives the same answer
    from_loc = app.loc_file_to_snapshot(app.csv_bytes(loc, "csv"), "loc.csv")
    res2 = app.build(ren, mapping, S, P, lib, {}, {}, prior={"df": from_loc, "label": "LOC"})
    assert res2["renewal"]["counts"] == rn["counts"]
    same = app.build(raw, mapping, S, P, lib, {}, {}, prior={"df": snap, "label": "x"})
    assert same["renewal"]["counts"]["same"] == len(last["work"])


def test_snapshot_store(app, demo):
    lib, raw, mapping = demo
    res = app.build(raw, mapping, dict(app.DEFAULTS), dict(app.PROJECT_DEFAULTS), lib, {}, {})
    snap = app.location_snapshot(res["work"])
    p = lib.save_location_snapshot("Acct", snap, {"file": "a.xlsx"})
    assert lib.save_location_snapshot("Acct", snap, {"file": "a.xlsx"}) == p       # the same export is kept once
    back = app.Library.load_location_snapshot(p)
    assert len(back) == len(snap) and back["tiv"].sum() == pytest.approx(snap["tiv"].sum())
