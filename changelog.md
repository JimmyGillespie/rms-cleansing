
# Changelog

Current version: **2.4.0** (2026-11-30)

## 2.4.0 - 2026-11-30

- Avant account built from your 202512 workbook and final files (11,225 vehicles, 160 policies): value = the SOV value (25,000 where it is zero or '-'), deductible looked up from the policy suffix (PD1 1,000 / PD2 2,500 / PD5 5,000 / PDX 10,000 ...), construction 45 / occupancy 0, location number = record number, location name = VIN (policy + number where the VIN contains *), account name = the first location's name, ACC policy number cut to 17 characters, dd/mm/yyyy dates, no LOC currencies, no building details, site limit = value, 87-column LOC and 28-column ACC layouts.
- DESIGNCODE and the SS / FF copies now follow your engine exactly: main rows get 1 when the account has both wind (2) and flood (4), otherwise 0; the _SS and _FF copies get 0. SS copies keep the flood terms as windstorm, FF copies keep the fire terms as earthquake, SS for the policies that have flood cover (as in your DOL and Affordable files). This replaces the DESIGNCODE rule in 2.3.0, which had it the wrong way round.
- New assumptions (stored in the account's mapping file): deductible by policy suffix, default value when zero, location name fallback for VINs with *, blank city when it starts with a number, blank LOC columns, blank LOC currencies, no contents / BI columns, ACC policy number length, account name from the first location.
- New check Q36: every policy suffix has a deductible in the account's table.

## 2.3.0 - 2026-11-30

- Affordable Homes account built from your 202603 workbook and final files: construction and occupancy from the construction text (Frame 1 / Masonry 2 / mobile home and N/A 5A), building / contents / time element values, wind deductible separate from the other perils, earthquake and flood for IM policies only, wind and tornado from the wind column, location number AUI + sequence, expiry = inception + 365 days, unknown year built = latest policy year - 3, your 143-column LOC and 31-column ACC layouts, dd/mm/yyyy dates.
- Decisions applied: DOL construction 44, DOL location number sequential and location / account name = insured name, DESIGNCODE 0 on the main rows and 1 on the separate SS copies (DOL, APD and Affordable).
- New assumptions (all stored in the account mapping file): peril cover by line of business, extra exclusion words, wind deductible, location number prefix, text copied from another field, occupancy from the construction text, unknown year offset, default expiry, minimum number of buildings and the SS DESIGNCODE.
- Fixed: premium on the ACC is always summed from the SOV, so the stale pivot totals seen in the Affordable final (12 policies short) cannot recur.

## 2.2.0 - 2026-11-30

- Account profiles: every account (APD, DOL, Affordable Homes, Avant, General) has its own mapping file holding its column mappings, assumptions (every setting), construction / occupancy / roof code choices and a version history. Create a new one from any SOV, duplicate, edit, export to / import from Excel (.xlsx) or .json, and reset a built-in back to its original.
- The app picks the account automatically when the SOV's headers match a profile, and the Review page shows exactly what has changed since the profile was last saved, with one button to save it (version and change note recorded).
- New account rules, tested against your DOL final files: location number and name = policy number, USERID1 built from named SOV columns, DESIGNCODE 1 on every location of a policy with flood, storm-surge copies only for flood policies, zero-filled uncovered perils, premium as absolute values, account name = policy number, fixed ACC columns, per-account file names and the 82-column DOL / 31-column ACC layouts, and the option to switch individual checks off for an account.
- Replaces the line-of-business presets. Existing saved presets are converted to account profiles automatically.

## 2.1.0 - 2026-11-30

- Check & fix: every error and warning has a plain-English explanation, one-click fixes and an editable table of the affected rows.
- Corrections are kept, listed, can be undone one by one, and are written to the review workbook. Warnings can be accepted with a note.
- Commercial Auto (APD) rules from your APD files: default construction 44 / occupancy 0, fixed value and deductible, SS / FF copies, compact layout, tab-delimited files.
- Instructions page, Version history, export history in the Library and a comparison with the last export of the same account.

## 2.0.0 - 2026-11-30

- New flow: Upload, Review, Results, Export. Mapping by exception, header matching that ignores case, punctuation and years, learning from last year's cleansed file.
- Totals rows left out automatically. Blanket amount spreading. 35 checks ported from the Excel tool's sanity rules. Data Assumptions sheet.

## 1.0.0 - 2026-11-27

- First version: upload, column mapping, construction and occupancy codes, LOC and ACC export, optional RMS geocoder.
