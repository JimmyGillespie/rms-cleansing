"""
A prior-month extract with known movements, made from a current one, for testing the Compare page.

    python make_prior_month.py edw_synth.parquet edw_synth_prior.parquet

* 6% of current buildings are left out (they show as new business);
* 4% extra buildings are added on other policies, weighted to Illinois (they show as lapsed, so IL shrinks);
* renewals carry the previous term (...04 -> ...03), so matching has to ignore the term;
* values are 3% lower everywhere and 20% lower in Florida (so FL grows on continuing buildings);
* 0.5% of buildings sit ~5 km away (a re-geocode), so they move between hexagons.
The expected answer is written to <out>_expected.json.
"""
import json
import sys

import numpy as np
import pandas as pd

src, out = sys.argv[1], sys.argv[2]
rng = np.random.default_rng(1114)
cur = pd.read_parquet(src)
n = len(cur)
keep = rng.random(n) >= 0.06
base = cur[keep].copy()
new_tiv = float(cur.loc[~keep, "TIV"].sum())

# lapsed: copies of other buildings on policies that do not exist any more, weighted to Illinois
w = np.where(cur["RiskState"].eq("IL"), 8.0, 1.0)
idx = rng.choice(n, int(n * 0.04), replace=False, p=w / w.sum())
lap = cur.iloc[idx].copy()
lap["PolicyNumber"] = ["LAP" + str(1000000 + i) + "01" for i in range(len(lap))]
lap["NewRenewFlag"] = "Renewal"

# renewals: previous term
p = base["PolicyNumber"].astype(str)
term = pd.to_numeric(p.str[-2:], errors="coerce")
ren = (base["NewRenewFlag"] == "Renewal") & (term > 0)
base.loc[ren, "PolicyNumber"] = p[ren].str[:-2] + (term[ren] - 1).astype(int).astype(str).str.zfill(2)

# values
f = np.where(base["RiskState"].eq("FL"), 1 / 1.25, 1 / 1.03)
for c in ("BuildingLimit", "ContentsLimit", "BusinessIncomeExposure"):
    base[c] = (base[c] * f).round().astype(np.int64)
base["TIV"] = base["BuildingLimit"] + base["ContentsLimit"] + base["BusinessIncomeExposure"]
lap_tiv = float(lap["TIV"].sum())

# re-geocodes
mv = rng.random(len(base)) < 0.005
base.loc[mv, "Latitude"] = base.loc[mv, "Latitude"] + 0.045
prior = pd.concat([base, lap], ignore_index=True)
prior["ReportDate"] = pd.Timestamp("2026-11-14")
prior.to_parquet(out, index=False)
exp = {"new_tiv": new_tiv, "lapsed_tiv": -lap_tiv, "new_n": int((~keep).sum()), "lapsed_n": len(lap), "moved_n": int(mv.sum()),
       "base_tiv": float(prior["TIV"].sum()), "cur_tiv": float(cur["TIV"].sum())}
json.dump(exp, open(out.replace(".parquet", "_expected.json"), "w"), indent=1)
print(exp)
