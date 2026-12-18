"""
Rebuilds manifest.json for RMS Cleansing (Posit Connect, Streamlit).
Nothing to install - it only uses what comes with Python.

    py make_manifest.py

Run it in the folder that holds app.py. Re-run it every time you change app.py, the edw_*.py modules,
requirements.txt or .streamlit/config.toml (the manifest stores a fingerprint of each file),
then paste the new manifest.json into GitHub over the old one.
"""
import hashlib
import json
from pathlib import Path

HERE = Path(__file__).resolve().parent
FILES = [".streamlit/config.toml", "app.py", "requirements.txt", "edw_transform_v3_1_0.py", "edw_dashboard_v3_1_0.py",   # the EDW page needs both modules
         "edw_exposure.py", "edw_exposure_ui.py", "edw_geo.npz"] + sorted(                                                    # the Exposure page
    "static/" + p.name for p in (HERE / "static").glob("*") if p.is_file())                                                  # its fonts
IMAGE = "amtprdacrk8s01.azurecr.io/content-pro-krb-r4.3.1-p3.11.9-q1.5.57-ubuntu2204:posit-connect-pkg-resources-fix.latest"

missing = [f for f in FILES if not (HERE / f).exists()]
if missing:
    raise SystemExit("Missing from this folder: " + ", ".join(missing))

manifest = {
    "version": 1,
    "locale": "en_US.UTF-8",
    "metadata": {"appmode": "python-streamlit", "entrypoint": "app.py"},
    "python": {"version": "3.11.9", "package_manager": {"name": "pip", "version": "25.3", "package_file": "requirements.txt"}},
    "files": {f: {"checksum": hashlib.md5((HERE / f).read_bytes()).hexdigest()} for f in FILES},
    "environment": {"image": IMAGE},
}
(HERE / "manifest.json").write_text(json.dumps(manifest, indent=2) + "\n", encoding="utf-8")
print("Wrote manifest.json")
