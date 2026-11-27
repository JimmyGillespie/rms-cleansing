# rms-cleansingSOV Cleansing Desk
Raw SOV -> column mapping -> cleansed, RMS-ready LOC and ACC files.
Rebuild of the Excel/VBA "Cleansing Tool v1.3". One app file, no other modules.
Run it
Put `streamlit_app.py` and `requirements.txt` in one folder.
`pip install -r requirements.txt`
`streamlit run streamlit_app.py`
Deploy on Posit Connect (same pattern as the other apps)
Upload both files to the GitHub repo (replace if they exist).
Rebuild `manifest.json` for entrypoint `streamlit_app` (the manifest stores a checksum, so it must be rebuilt after any change to the app file).
Optional Vars on the content: `STORE_DIR` (a folder that survives restarts), `LI_API_KEY`, `RMS_HOST`, `SSL_VERIFY=0`.
Where things are kept
Everything the app learns (column mappings, construction / occupancy / roof codes, geocodes, profiles) is in `library.json` in STORE_DIR.
Writes are atomic, read back and checked, merge with other users' saves, and keep a `.bak`. The Library page has Backup / Restore and can merge your
existing Repository workbook.
