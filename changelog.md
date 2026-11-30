# Changelog

Current version: **2.1.0** (2026-11-30)

## 2.1.0 - 2026-11-30

- Check & fix: every error and warning now has a plain-English explanation, one-click fixes and an editable table of the affected rows.
- Corrections you make are kept, listed, can be undone one by one, and are written to the review workbook.
- Warnings can be accepted with a note; accepted warnings no longer count against the account and are recorded in the workbook.
- Line-of-business presets: 'Commercial Auto (APD)' applies the default construction 44 / occupancy 0, fixed 25,000 value, 750 deductible, year-built cap, SS/FF copies and the other rules found in the APD examples. 'Property / general' is unchanged. Save your own presets.
- Instructions page (quick start, how each page works, every check explained) and a Version history tab.
- Export history in the Library, plus an automatic comparison with the last export of the same account.
- Fixed: Premium is no longer summed across look-alike columns (Colprem, PolicyPrem). Fill blanks down for merged-cell SOVs. ZIP 99999 treated as blank. Canadian postcodes set the country to CA. USERID1 limited to 29 characters. DESIGNCODE and USERDEF3 main/SS/FF on SS/FF copies.

## 2.0.0 - 2026-11-30

- New flow: Upload, Review, Results, Export. Review is the working screen and shows only what needs attention.
- Mapping by exception, header matching that ignores case, punctuation and years, and learning from last year's cleansed file.
- Totals rows left out automatically. Blanket amount spreading. 35 checks ported from the Excel tool's sanity rules.
- Data Assumptions sheet in the same layout as the Excel template.

## 1.0.0 - 2026-11-27

- First version: upload, column mapping, construction and occupancy codes, LOC and ACC export, optional RMS geocoder.
