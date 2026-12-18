"""
Rebuilds manifest.json for the EDW Exposure dashboard (Posit Connect, Streamlit). Standard library only.

    py make_manifest.py

Run it in this folder after any change to the files below, then commit the new manifest.json.
"""
import hashlib
import json
from pathlib import Path

HERE = Path(__file__).resolve().parent
ENTRY = "edw_exposure_app.py"
FILES = [ENTRY, "edw_exposure.py", "edw_geo.npz", "requirements.txt", ".streamlit/config.toml"] + sorted(
    str(p.relative_to(HERE)).replace("\\", "/") for p in (HERE / "static").glob("*") if p.is_file())
IMAGE = "amtprdacrk8s01.azurecr.io/content-pro-krb-r4.3.1-p3.11.9-q1.5.57-ubuntu2204:posit-connect-pkg-resources-fix.latest"

missing = [f for f in FILES if not (HERE / f).exists()]
if missing:
    raise SystemExit("Missing from this folder: " + ", ".join(missing))
manifest = {
    "version": 1,
    "locale": "en_US.UTF-8",
    "metadata": {"appmode": "python-streamlit", "entrypoint": ENTRY},
    "python": {"version": "3.11.9", "package_manager": {"name": "pip", "version": "25.3", "package_file": "requirements.txt"}},
    "files": {f: {"checksum": hashlib.md5((HERE / f).read_bytes()).hexdigest()} for f in FILES},
    "environment": {"image": IMAGE},
}
(HERE / "manifest.json").write_text(json.dumps(manifest, indent=2) + "\n", encoding="utf-8")
print("Wrote manifest.json for", ", ".join(FILES))
