"""Build the small geo asset used by the dashboard: US-region coastline vertices (densified) and state bounding boxes."""
import json, sys, numpy as np
src, out = sys.argv[1], sys.argv[2]
R = 6371.0088
def dens(coords, step_km=0.75):
    c = np.asarray(coords, float)
    pts = [c[:1]]
    for a, b in zip(c[:-1], c[1:]):
        dlat = np.radians(b[1]-a[1]); dlon = np.radians(b[0]-a[0])*np.cos(np.radians((a[1]+b[1])/2))
        d = R*np.hypot(dlat, dlon)
        n = max(int(np.ceil(d/step_km)), 1)
        t = np.linspace(0, 1, n+1)[1:, None]
        pts.append(a + (b-a)*t)
    return np.vstack(pts)
coast = json.load(open(f"{src}/ne_10m_coastline.geojson"))
segs = []
for f in coast["features"]:
    g = f["geometry"]; lines = g["coordinates"] if g["type"] == "MultiLineString" else [g["coordinates"]]
    for ln in lines:
        a = np.asarray(ln)
        # North America + Hawaii + Caribbean (PR / USVI) window
        keep = (a[:, 0] > -180) & (a[:, 0] < -60) & (a[:, 1] > 15) & (a[:, 1] < 72)
        if keep.sum() >= 2:
            segs.append(dens(a[keep]))
v = np.vstack(segs)
v = np.unique(np.round(v, 4), axis=0)
states = json.load(open(f"{src}/ne_50m_admin_1_states_provinces.geojson"))
bb = {}
for f in states["features"]:
    p = f["properties"]
    if p.get("iso_a2") != "US":
        continue
    code = (p.get("postal") or p.get("iso_3166_2", "")[-2:]).upper()
    g = f["geometry"]; polys = g["coordinates"] if g["type"] == "MultiPolygon" else [g["coordinates"]]
    xy = np.vstack([np.asarray(r[0]) for r in polys])
    xy = xy[xy[:, 0] < 0] if code == "AK" and (xy[:, 0] < 0).any() else xy     # Aleutians across the dateline: keep the western-hemisphere part
    bb[code] = [round(float(xy[:, 0].min()), 3), round(float(xy[:, 1].min()), 3), round(float(xy[:, 0].max()), 3), round(float(xy[:, 1].max()), 3)]
bb.setdefault("PR", [-67.95, 17.88, -65.22, 18.52]); bb.setdefault("VI", [-65.09, 17.67, -64.56, 18.42]); bb.setdefault("GU", [144.6, 13.2, 145.0, 13.7])
np.savez_compressed(out, coast_lon=v[:, 0].astype("float32"), coast_lat=v[:, 1].astype("float32"), state_codes=np.array(sorted(bb)), state_bbox=np.array([bb[k] for k in sorted(bb)], dtype="float32"))
print(len(v), "coast vertices;", len(bb), "states")
