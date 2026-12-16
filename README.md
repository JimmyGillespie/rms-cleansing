# rms-cleansingSOV Cleansing Desk
Raw SOV -> column mapping -> cleansed, RMS-ready LOC and ACC files.
Rebuild of the Excel/VBA "Cleansing Tool v1.3". One app file, no other modules.
Run it
Put `app.py`, `requirements.txt` and `.streamlit/config.toml` in one folder.
`pip install -r requirements.txt`
`streamlit run app.py`
Deploy on Posit Connect (same pattern as the other apps)
Upload the changed files to the GitHub repo (replace if they exist).
Rebuild `manifest.json` with `python make_manifest.py` (entrypoint `app.py`; the manifest stores a checksum, so it must be rebuilt after any change to the app file).
Optional Vars on the content: `STORE_DIR` (a folder that survives restarts), `LI_API_KEY`, `RMS_HOST`, `SSL_VERIFY=0`.
Where things are kept
Everything the app learns (column mappings, construction / occupancy / roof codes, geocodes, profiles) is in `library.json` in STORE_DIR.
Saves take turns (a lock), write only what each person changed (so colleagues never overwrite each other), are atomic and read back, keep a `.bak` and a daily copy in `backups/` (14 days). A damaged file is kept aside, never overwritten. The Library page has Backup / Restore and can merge your
existing Repository workbook.
Tests
`pip install pytest` then `pytest tests` - checks the cleansing engine (deductibles, dates, every built-in account) without opening the app.
Each export also keeps a small copy of its locations in `snapshots/` (20 per account) for the 'Since last time' comparison.
