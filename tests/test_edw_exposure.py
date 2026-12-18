"""
pytest test_edw_exposure.py           (sample = the 39-row extract; set EDW_SAMPLE / EDW_SYNTH to point elsewhere)

The synthetic file is made by make_synthetic_edw.py with known, recorded data-quality problems.
"""
import json
import os
from pathlib import Path

import numpy as np
import pandas as pd
import pytest

import sys

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))       # the repository root, where edw_exposure.py sits
import edw_exposure as ex  # noqa: E402

SAMPLE = os.environ.get("EDW_SAMPLE", "Example_Property_EDW.xlsx")
SYNTH = os.environ.get("EDW_SYNTH", "edw_synth.parquet")


@pytest.fixture(scope="module")
def raw():
    if not Path(SAMPLE).exists():
        pytest.skip("sample extract not found")
    return ex.read_edw(Path(SAMPLE).read_bytes(), SAMPLE, only=None)


@pytest.fixture(scope="module")
def d(raw):
    return ex.prepare(raw)


@pytest.fixture(scope="module")
def big():
    if not Path(SYNTH).exists():
        pytest.skip("synthetic file not found")
    return ex.prepare(pd.read_parquet(SYNTH))


def test_tiv_matches_edw_column(raw, d):
    assert np.allclose(d["TIV"], pd.to_numeric(raw["TIV"]), atol=1)
    assert d["Premium"].sum() == pd.to_numeric(raw["PropertyPremium"]).sum()


def test_policy_premium_is_not_used(raw, d):
    # PolicyPremium is the whole policy, repeated per row: the dashboard premium must be PropertyPremium
    assert ex.totals(d)["premium"] != pd.to_numeric(raw["PolicyPremium"]).sum()


def test_redacted_rollup_fails_loudly(raw):
    r = raw.drop(columns=["BuildingLimit", "ContentsLimit"])
    with pytest.raises(ex.EdwSchemaError):
        ex.prepare(r)
    r2 = r.assign(BuildingAndIBLimit=raw["BuildingLimit"], ContentsAndIBLimit=raw["ContentsLimit"])
    assert abs(ex.prepare(r2)["TIV"].sum() - pd.to_numeric(raw["TIV"]).sum()) < 1


def test_known_sample_issues(d):
    s = ex.dq_summary(d).set_index("ID")
    assert s.at["V06", "Rows"] == 1          # Ordinance or law 209,304,000 against TIV 2,093,040
    assert s.at["V07", "Rows"] >= 2          # BI_Value = 1 placeholders
    assert s.at["R03", "Rows"] >= 1          # stories band turned into a date by Excel
    assert s.at["G03", "Rows"] == 11         # A0000 / A0002 match codes


def test_hazard_status(d):
    # wildfire is only scored in the western states: elsewhere blanks are 'not scored in this state', never low
    st = d.loc[d["State"].astype(str) == "NY", "hz_wildfire_status"].astype(str)
    assert (st == "Not scored in this state").all()
    assert (d["hz_mmi_status"].astype(str) == "Not supplied in this file").all()


def test_coast_distances():
    pts = {"Miami": (25.774, -80.194, 0, 2), "Houston": (29.760, -95.370, 10, 30), "Orlando": (28.538, -81.379, 25, 45), "Honolulu": (21.307, -157.858, 0, 3),
           "Denver": (39.74, -104.99, np.inf, np.inf), "Chicago": (41.878, -87.630, np.inf, np.inf)}
    lat = np.array([v[0] for v in pts.values()])
    lon = np.array([v[1] for v in pts.values()])
    got = ex.distance_to_coast_miles(lat, lon)
    for (name, (_, _, lo, hi)), g in zip(pts.items(), got):
        assert lo <= g <= hi, (name, g)


def test_state_box():
    assert list(ex.outside_state_box(np.array([40.7, 40.7, -74.0]), np.array([-74.0, 74.0, 40.7]), np.array(["NY", "NY", "NY"]))) == [False, True, True]


def test_accumulation_matches_brute_force(big):
    x = big[big["State"].astype(str).isin(["NY", "NJ"])].head(6000)
    r = 0.5
    a = ex.accumulate(x, r, top=5)
    xs = x[x["Has coords"]]
    lat, lon, w = xs["Lat"].to_numpy(), xs["Lon"].to_numpy(), xs["TIV"].to_numpy()
    best = max(w[ex.haversine_km(la, lo, lat, lon) <= r].sum() for la, lo in zip(lat, lon))
    assert abs(a["TIV"].iloc[0] - best) / best < 1e-9
    # circles do not overlap
    for i in range(len(a)):
        for j in range(i + 1, len(a)):
            assert ex.haversine_km(a["lat"].iloc[i], a["lon"].iloc[i], a["lat"].iloc[j], a["lon"].iloc[j]) >= 2 * r - 1e-6


def test_injected_problems_are_found(big):
    inj_path = Path(SYNTH.replace(".parquet", "_injected.json"))
    if not inj_path.exists():
        pytest.skip("no record of injected problems")
    inj = json.loads(inj_path.read_text())
    s = ex.dq_summary(big).set_index("ID")["Rows"]
    assert s["V06"] >= inj["ordlaw_x100"] * 0.95
    assert s["G01"] >= inj["latlon_zero"]
    assert s["G01"] + s["G02"] >= (inj["latlon_zero"] + inj["latlon_swapped"] + inj["lon_sign_flipped"]) * 0.95
    assert s["R01"] >= inj["duplicate_keys"] * 2
    assert s["V01"] >= inj["tiv_zero"]
    assert s["V07"] >= inj["bi_value_placeholder_1"]


def test_hexes_add_up(big):
    located = big.loc[big["Has coords"], "TIV"].sum()
    for res in (4, 7):
        h = ex.hex_cells(big, res)
        assert abs(h["TIV"].sum() - located) < 1


def test_filters_and_summaries(big):
    m = ex.filter_mask(big, {"State": ["CA"], "Construction": ["Frame"]})
    x = big[m]
    assert (x["State"].astype(str) == "CA").all() and (x["Construction"].astype(str) == "Frame").all()
    s = ex.summarize(big, "State")
    assert abs(s["TIV"].sum() - big["TIV"].sum()) < 1
    assert abs(s["% of TIV"].sum() - 100) < 1e-6
    assert len(ex.fix_list(big)) == int(big[[r.col for r in ex.DQ_RULES]].any(axis=1).sum())


def test_money_format_keeps_sign():
    assert ex.fmt_money(-1500) == "-$2k" and ex.fmt_money(2.5e9) == "$2.50bn"


# ---- comparing two files ----------------------------------------------------------------------------------------------
PRIOR = os.environ.get("EDW_PRIOR", "edw_synth_prior.parquet")


@pytest.fixture(scope="module")
def prior():
    if not Path(PRIOR).exists():
        pytest.skip("prior-month file not found (make_prior_month.py)")
    return ex.prepare(pd.read_parquet(PRIOR))


def test_h6_on_every_located_building(big):
    assert (big.loc[big["Has coords"], "H6"] != "").all() and (big.loc[~big["Has coords"], "H6"] == "").all()
    h = ex.hex_cells(big, 6)
    assert set(h["key"]) == set(big.loc[big["Has coords"], "H6"])


def test_policy_root_matches_renewals():
    s = pd.Series(["WPP2012138004", "WPP2012138003", "AB12"])
    assert list(ex.policy_root(s)) == ["WPP20121380", "WPP20121380", "AB12"]


def test_compare_against_known_answer(prior, big):
    exp = json.loads(Path(PRIOR.replace(".parquet", "_expected.json")).read_text())
    sb, sc = ex.match(prior, big)
    t = ex.compare_totals(prior, big, sb, sc)
    assert abs(t["check"]) < 1                                          # baseline + new + lapsed + up + down = current
    assert t["lapsed_n"] == exp["lapsed_n"] and abs(t["lapsed_tiv"] - exp["lapsed_tiv"]) < 1
    assert abs(t["new_n"] - exp["new_n"]) <= 60                         # a few planted duplicate keys blur the count
    by = ex.compare_by(prior, big, "State", sb, sc)
    assert (by[["Baseline TIV", "New business", "Lapsed", "Value change"]].sum(axis=1) - by["Current TIV"]).abs().max() < 1
    assert by.iloc[0]["State"] == "FL" and by.iloc[-1]["State"] == "IL"     # FL values up 25%, lapses weighted to IL
    h = ex.compare_by(prior, big, "H6", sb, sc)
    assert abs(h["Change"].sum() - (big.loc[big["Has coords"], "TIV"].sum() - prior.loc[prior["Has coords"], "TIV"].sum())) < 1


# ---- reading ------------------------------------------------------------------------------------------------------------
def test_used_columns_cover_prepare(raw):
    """Reading only USED_COLUMNS must give exactly the same dashboard as reading every column."""
    full = ex.prepare(raw)
    pruned = ex.prepare(raw[[c for c in raw.columns if c in ex.USED_COLUMNS]])
    assert list(full.columns) == list(pruned.columns)
    for c in full.columns:
        assert full[c].astype(str).equals(pruned[c].astype(str)), c


def test_fast_excel_reader_matches_pandas(raw):
    if not SAMPLE.endswith(".xlsx"):
        pytest.skip("needs the .xlsx sample")
    fast = ex.read_edw(Path(SAMPLE).read_bytes(), SAMPLE)
    slow = pd.read_excel(SAMPLE)[list(fast.columns)]
    a, b = ex.prepare(fast), ex.prepare(slow)
    assert abs(a["TIV"].sum() - b["TIV"].sum()) < 1
    assert (a["DQ score"].to_numpy() == b["DQ score"].to_numpy()).all()
    assert len(fast.columns) < len(raw.columns)


# ---- the condensed CPP rollup -----------------------------------------------------------------------------------------
ROLLUP_PRIOR = os.environ.get("EDW_ROLLUP_PRIOR", "rollup_prior_20261114.csv")


@pytest.fixture(scope="module")
def rollup_prior():
    if not Path(ROLLUP_PRIOR).exists():
        pytest.skip("condensed rollup file not found")
    raw = ex.read_edw(Path(ROLLUP_PRIOR).read_bytes(), ROLLUP_PRIOR)
    return ex.prepare(raw, report_date=ex.report_date_from_name(ROLLUP_PRIOR))


def test_rollup_loads_like_the_full_extract(rollup_prior, prior):
    assert rollup_prior.attrs["layout"] == "condensed" and prior.attrs["layout"] == "full"
    assert abs(rollup_prior["TIV"].sum() - prior["TIV"].sum()) < 1           # same book, same TIV
    assert rollup_prior["Effective"].notna().all()                          # dd/mm/yyyy text read as dates
    assert (rollup_prior["Business"].astype(str) != "Unknown").all()        # new / renewal from the policy term
    assert rollup_prior.attrs["report_date"] == pd.Timestamp(2026, 11, 14)


def test_rollup_checks_not_in_file_are_not_failures(rollup_prior):
    s = ex.dq_summary(rollup_prior).set_index("ID")
    for rid in ("G03", "V02", "V04", "C05"):                                 # GeoCode, ISO360, Sprinklered are not in the rollup
        assert s.at[rid, "Status"] == "Not in this file" and s.at[rid, "Rows"] == 0
    assert s.at["G01", "Status"] == "Fails"                                 # what the rollup can show is still checked


def test_compare_full_against_condensed(rollup_prior, prior, big):
    a = ex.compare_totals(prior, big)
    b = ex.compare_totals(rollup_prior, big)
    for k in ("base_tiv", "new_tiv", "lapsed_tiv", "up_tiv", "down_tiv", "new_n", "lapsed_n"):
        assert abs(a[k] - b[k]) < 1, k


def test_report_date_from_name():
    assert ex.report_date_from_name("rollup_20261214.csv") == pd.Timestamp(2026, 12, 14)
    assert ex.report_date_from_name("EDW 2026-11.xlsx") == pd.Timestamp(2026, 11, 30)
    assert ex.report_date_from_name("CPP Rollup Dec 2026.xlsx") == pd.Timestamp(2026, 12, 31)
    assert ex.report_date_from_name("extract.xlsx") is None


def test_dates_read_as_written():
    s = pd.Series(["05/12/2026", "13/01/2026", ""])
    got = ex._dates(s)
    assert got.iloc[0] == pd.Timestamp(2026, 12, 5) and got.iloc[1] == pd.Timestamp(2026, 1, 13) and pd.isna(got.iloc[2])
