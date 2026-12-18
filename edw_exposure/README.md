# EDW Exposure Dashboard

Exposure management dashboard for the **full** Property EDW extract (all 233 columns, one row per building, ~130k rows).
Streamlit front end, with all the calculations in a separate engine that has no Streamlit code and can be tested on its own.

| File | What it is |
|---|---|
| `edw_exposure_app.py` | The Streamlit app (entry point): Overview, Map, Accumulation, Hazards, Data quality, UW actions, Compare, Explore, Definitions |
| `edw_exposure.py` | The engine: reading, `prepare()`, 25 data-quality checks, distance to coast, accumulation, H3 hexagons, summaries |
| `static/` | Barlow fonts (woff2, SIL OFL) used by the theme |
| `edw_geo.npz` | Natural Earth 1:10m ocean coastline (densified to ~0.75 km) and US state bounding boxes, 1.7 MB |
| `test_edw_exposure.py` | pytest suite (22 tests) |
| `make_synthetic_edw.py` | Builds a realistic full-schema test file with known, recorded data problems |
| `make_prior_month.py` | Builds a "last month" file from it with known movements (new, lapsed, renewals, FL up, IL down, re-geocodes), to test Compare |
| `make_geo.py` | Rebuilds `edw_geo.npz` from Natural Earth GeoJSON |
| `make_manifest.py` | Rebuilds `manifest.json` for Posit Connect (run it after any change) |

## Run it

```
pip install -r requirements.txt
streamlit run edw_exposure_app.py
```

Load the extract in the sidebar. Excel, CSV and Parquet all work.
If you can export CSV or Parquet straight from SQL Server, do that: a 130k-row, 116 MB `.xlsx` takes about 30 s to read with calamine (several minutes with openpyxl), while Parquet takes under a second.
After the first load, the prepared file is cached in memory, and also in `STORE_DIR` if you set it, so the next load is instant.

On Posit Connect, deploy this folder (`edw_exposure/`) as its own content item; it has its own `manifest.json`. Variables (optional):
- `EDW_PATH`: a file to load on start, so nobody has to upload it.
- `STORE_DIR`: a folder that survives restarts, used for the cache.

## Loading speed

A 116 MB, 130k-row `.xlsx` with all 233 columns now opens in about **28 s** (previously about 45 s), and uses far less memory:
- Only the 88 columns the dashboard uses are read (`USED_COLUMNS`). The rows are streamed from the Rust `calamine` reader and the other ~145 columns never become Python objects. That cuts the read from 32 s to about 19-22 s and avoids the multi-GB memory spike that `pandas.read_excel` caused.
- Text cleaning runs on each distinct value instead of every row, which takes `prepare()` from 10-11 s down to 5-6 s.
- The loading screen shows each stage with a timer, so a long Excel read never looks stuck.
- Every extract is prepared only once. It is kept in memory for every session and, with `STORE_DIR` set, on disk as well, so reopening it from **Saved extracts** is instant and survives restarts. The open extract is also kept in the address (`?x=...`), so a refresh or a shared link reopens it.
- After an Excel load, the sidebar offers a **fast copy**: a Parquet file of about 13 MB with the columns used. Load that next time and it opens in about a second. Exporting CSV or Parquet straight from SQL Server gives the same speed.

The upload itself (116 MB from the browser to the server) depends on the network. Parquet is about 6x smaller than xlsx, which is another reason to use the fast copy.

## Look and flow

- Flow: landing page (load a file, or reopen a saved extract) → Overview → the analysis pages. The navigation follows the order you would work in: Overview, Map, Hazards, Accumulation, Compare, Data quality, UW actions, Explore, Definitions.
- The Overview opens with one sentence summing up the book, a hexagon map next to it, and a short **Needs attention** list (critical data problems, centroid geocodes, flagged policies) that links straight to the page that deals with each one.
- Every page starts with its title, one line on what it is for, and the current selection.
- Styling: AmTrust navy sidebar, white page, hairline rules instead of card boxes, figures in a ledger. The type is **Barlow** (based on US highway signage lettering) for text and **Barlow Semi Condensed** with tabular numerals for headings and figures. The fonts are bundled in `static/` under the SIL Open Font License, so no internet connection is needed. Chart colours use a colour-blind-checked palette: one blue for magnitude, red / blue for up / down, grey for unknown.

## How the full extract is read

The engine works these out from the file itself. The Definitions page shows all of them.
- **TIV** is BuildingLimit + ContentsLimit + BusinessIncomeExposure. The EDW's own TIV column equals this on every row. If the value columns are missing, the app stops and says so, rather than showing a TIV that is too small. That is the bug the old rollup dashboard has.
- **Premium** is PropertyPremium. PolicyPremium is the whole policy across all lines and repeats on every row, so it is never added up.
- **LocationCount and BuildingCount** are keys (PolicyKey.Location), not counts.
- **ISO360Valuation** gives insurance to value as BuildingLimit / ISO360. Values of -1 or 0 mean there is no valuation.
- **A blank hazard score means "Not scored", never "low risk".** Blanks are split into three groups: "Missing" (in a state that is scored), "Not scored in this state", and "Not supplied in this file" (the column is entirely empty, as MMI and flood are today).
- **GeoCode precision** reads S8 as point / parcel, S5 and below as street interpolated, and A or Z codes as area (ZIP / city centroid). This mapping is an assumption: check `GEOCODE_TIERS` against the geocoder's documentation.
- **Distance to coast** is calculated for every geocoded row. Bays and sounds count as coast (Galveston Bay, Puget Sound); the Great Lakes do not. The EDW DistanceToCoast text is kept next to it for comparison.
- **WildFireDistanceToHighRisk** is read as feet (`WILDFIRE_DISTANCE_UNIT`). Please confirm this with the vendor.

## Accumulation

Every located building is tried as the centre of a circle of the chosen radius, from 100 m up to 25 miles. Points are grouped on a 3D grid on the unit sphere, so there is no projection distortion, Alaska and Hawaii included.
The table lists the largest circles that do not overlap, so no TIV is counted twice. Each circle also shows how much of its TIV comes from area-level geocodes, because centroid pile-ups create false accumulations.
The largest circle is tested against a brute-force calculation. At 130k rows it takes 0.3 s at 250 m and about 2 s at 5 km.

## Two layouts: full extract or condensed rollup

Either file loads, as Excel, CSV or Parquet:
- **Full EDW extract**: all 233 columns. Everything works.
- **Condensed CPP rollup**: about 45 columns, the file the RMS transformation uses. Building = `BuildingAndIBLimit + OtherCoverageLimit`, contents = `ContentsAndIBLimit`, the same as the RMS files. New / renewal comes from the 2-digit policy term, and dd/mm/yyyy dates are read as written. Checks and hazards that need a column the rollup does not have (GeoCode, ISO360, sprinklers, hazard scores) show as "not in this file", never as passed or failed.

Without a `ReportDate` column, the report date is taken from the file name (`20261214`, `2026-12`, `Dec 2026`), so name monthly files that way.
The two layouts can be compared with each other. Buildings match the same way, but the page warns that the rollup's building value includes improvements and betterments and other cover.

## H6 hexagons

Every geocoded building gets its Uber H3 cell at resolution 6 (`H6`, ~36 sq km, ~3 km across). This is the default map grid and the default area for comparisons.
It is also included in every download, so you can join areas to other data, for example RMS output aggregated to H3.
The map slider still goes from resolution 3 (~60 km) to 9 (~175 m).

## Comparing two files (month on month)

The **Compare** page sets any two loaded extracts side by side, for example November against December.
- **Matching:** a building is matched on the policy number without its 2-digit term, plus location and building number, so a renewal (…03 → …04) counts as the same building.
- **Decomposition:** every movement is split into **new business**, **lapsed**, and **value change** on buildings that are in both files. This is shown as a waterfall and adds up exactly: baseline + new + lapsed + value change = current.
- **Map:** H6 hexagons are coloured red for more exposure and blue for less, with grey for no change. You can colour by change, % change, new business, lapsed or value change.
- **Growing and shrinking areas:** you can rank by H6, state, county, city, ZIP, profit centre, segment, distance to coast, wildfire band and more, and download the result.
- **Buildings:** the largest building-level changes, including buildings whose coordinates moved them to a different hexagon.
- **Data quality:** each check's row count and % of TIV in both files, so you can see whether quality is improving.
- **Monthly history:** every file loaded is kept as a snapshot. **Set `STORE_DIR` on Posit Connect** and the monthly history survives restarts: load each month-end once and they all stay available to compare. Without it, snapshots last for the session only. The sidebar filters apply to both files.

## Tests

```
EDW_SAMPLE=Example_Property_EDW.xlsx EDW_SYNTH=edw_synth.parquet EDW_PRIOR=edw_synth_prior.parquet pytest -q test_edw_exposure.py
python make_synthetic_edw.py Example_Property_EDW.xlsx <natural-earth-geojson-dir> edw_synth 130000
python make_prior_month.py edw_synth.parquet edw_synth_prior.parquet
```

Tested on Python 3.11 + pandas 2.3 + Streamlit 1.50 (the Posit image) and on Python 3.13 + pandas 3.0 + Streamlit 1.56.
