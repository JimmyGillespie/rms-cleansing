#!/usr/bin/env python
"""
RMS Cleansing
=============
Raw SOV in  ->  RMS-ready LOC and ACC files out.

Flow:  Upload -> Review -> Check & fix -> Export.   Each account (APD, DOL, Affordable Homes, Avant, ...) has an ACCOUNT PROFILE:
a mapping file holding its column mappings, its assumptions (every setting), its construction / occupancy / roof code choices and a version history.
Everything the app learns is kept in the Library, a small JSON file in STORE_DIR.

Environment variables (all optional):
    STORE_DIR     folder that survives restarts (library, account profiles, geocode cache, export history)
    LI_API_KEY    Moody's RMS Location Intelligence key (only for the optional geocoder)
    RMS_HOST      default api-euw1.rms.com
    SSL_VERIFY    set to 0 behind a corporate proxy that breaks certificates
"""
from __future__ import annotations

import base64
import copy
import datetime as dt
import difflib
import hashlib
import io
import json
import os
import re
import struct
import tempfile
import time
import unicodedata
import uuid
import zipfile
import zlib
from pathlib import Path

import numpy as np
import pandas as pd
import streamlit as st

try:                                           # the AmTrust EDW engine and dashboard live next to this file; the SOV pages work without them
    import edw_transform_v3_1_0 as edw_mod
    EDW_IMPORT_ERROR = ""
except Exception as _edw_err:                  # pragma: no cover
    edw_mod, EDW_IMPORT_ERROR = None, f"{type(_edw_err).__name__}: {_edw_err}"
try:
    import edw_dashboard_v3_1_0 as dash_mod
    DASH_IMPORT_ERROR = ""
except Exception as _dash_err:                 # pragma: no cover
    dash_mod, DASH_IMPORT_ERROR = None, f"{type(_dash_err).__name__}: {_dash_err}"
try:                                             # the Property exposure dashboard (edw_exposure.py + edw_exposure_ui.py): page "Exposure"
    import edw_exposure_ui as xui
    XUI_IMPORT_ERROR = ""
except Exception as _xui_err:                    # pragma: no cover
    xui, XUI_IMPORT_ERROR = None, f"{type(_xui_err).__name__}: {_xui_err}"

# ----------------------------------------------------------------------------------------------------------------------
# Version control - keep APP_VERSION and CHANGELOG up to date with every change (newest first).
# The Instructions page, the review workbook, the export history and CHANGELOG.md are all fed from here.
# ----------------------------------------------------------------------------------------------------------------------
APP_VERSION = "3.3.0"
APP_DATE = "2026-12-18"
CHANGELOG = [
    ("3.3.0", "2026-12-18", [
        "New page: Exposure - the Property exposure dashboard is now part of this app (one app, one deployment). Overview, Map (Uber H3 hexagons), Hazards, Accumulation, "
        "Compare (month on month), Data quality, UW actions, Explore and Definitions, for the full EDW extract or the condensed CPP rollup.",
        "The file loaded on AmTrust EDW can be opened in Exposure with one click; AmTrust EDW > Dashboard now points there.",
        "Every extract opened in Exposure is kept in STORE_DIR, so earlier months can be compared after a restart.",
    ]),
    ("3.2.0", "2026-12-18", [
        "AmTrust EDW > Export: choose the file format in step 1 - tab-delimited .txt (as the script writes today) or comma-separated .csv. The LOC, ACC and summary files, the RMS package and the quarterly QA workbook all follow the choice.",
        "New summary file with the LOC and ACC files (SUMMARY_EDW_<quarter>.txt / .csv, also in the RMS package and as a Summary sheet in the reconciliation workbook): quarter, report date, EDW file, "
        "rows used and deleted, policies, LOC and ACC row counts (main, _SS, _FF), ACC policy lines by peril, EDW TIV and LOC TIV by peril, premium, inception and expiry date ranges, reconciliation and check counts, "
        "and each file's size and MD5 checksum, so what was loaded into RMS can be proved later.",
        "Quarterly QA workbook: dates written as dd/mm/yyyy or mm/dd/yyyy are now read the way they were written (05/12/2026 was read as 12 May when the files used dd/mm/yyyy).",
    ]),
    ("3.1.0", "2026-12-18", [
        "AmTrust EDW > Dashboard: the loaded EDW rollup as an exposure dashboard, with no lookups needed. A map of every located location (3D equal-area hexagons, a heat map, or one point per location coloured by profit centre, product, new / renewal ...), "
        "then the profile of the buildings (year built, stories, floor area, roof age, location size, construction, occupancy, deductible), the mix of the book (profit centre x product, term, company, state, region), "
        "perils and terms, the written and renewal pipeline, concentrations (largest policies, locations, ZIPs, cities, counties) and an Explorer that pivots any field by any other.",
        "Filters across the whole dashboard: profit centre, product, new or renewal, region, state, company, line, construction, year built, stories, location size, cover, policy dates, text. Every chart can be split by profit centre, product, new / renewal or region. "
        "New or renewal is read from the policy number (the last two digits are the term: 00 is new, 01 and above are renewals) - the rollup has no flag of its own.",
        "The Data view downloads the filtered rows (the EDW file's own columns) as CSV and every dashboard table as one Excel workbook.",
        "AmTrust EDW > Review & fix now lets you act on every problem: skip a check (mark it as looked at), give / skip an occupancy code or delete its locations, delete rows one by one, by check, "
        "'keep the first / the largest of each duplicate', or by rule (a policy, a state, a product, rows with no value ...), with the option to take the whole policy. Deleted rows can be restored and are listed in the reconciliation workbook with the TIV left out.",
        "The six EDW steps are a step selector (not tabs), so only the step you are on is worked out - the map is not rebuilt every time something is clicked elsewhere.",
        "New file next to app.py: edw_dashboard.py (the dashboard maths). The app still starts without it; the dashboard says what to do.",
    ]),
    ("3.0.0", "2026-12-18", [
        "New page: AmTrust EDW. The quarterly EDW rollup goes in and RMS LOC and ACC files come out - the whole of EDW_Data_Cleansing.py (earthquake, windstorm, tornado, flood, fire, terrorism, the lookups, the _SS storm-surge and _FF fire-following copies and DESIGNCODE) as an engine, edw_transform.py, "
        "which sits next to app.py. On the July 2026 rollup the LOC (287,901 rows) and the ACC (340,538 rows) are byte-for-byte identical to what the script writes. YEARBUILT is a date (01/01/yyyy), as in the script - not a four-digit year.",
        "Lookups: loc_file_lookups.xlsx and acc_file_lookups.xlsx are loaded once and kept in the store. A key repeated with different answers stops the run. Occupancies with no code are listed with their locations and TIV and get a suggested code; the merged workbook can be downloaded to keep Excel as the master.",
        "Checks on the EDW itself, a reconciliation worked out from the EDW file independently of the transformation (TIV by peril, policy lines by peril, SS and FF copies, premium, integrity), and the edw_quarterly_checks.py report built in.",
    ]),
    ("2.9.0", "2026-12-03", [
        "Fix all at once. Every issue on Check & fix has 'Fix all N affected rows at once': set a value, clear it, trim it, keep the first N characters or cut a ZIP to 5 digits - on EVERY affected row, not only the first 300 shown in the table. "
        "Above the list, 'Fix everything at once' shows every one-click fix with a tick box and applies the ticked ones together, and 'Accept all open warnings' accepts the rest in one go.",
        "ZIP codes: the one-click ZIP fix did nothing for ZIP codes with a trailing hyphen (72012-), which is how the Affordable Homes bordereau holds 1,043 of its ZIP codes. The fix only switched on 'ZIP codes cut to 5 digits', "
        "which was already on, and that rule did not know a stray hyphen. It does now (72012- becomes 72012, a lone hyphen becomes blank). A one-click fix that is already switched on now says so instead of looking like a button that does nothing.",
        "Add columns to a field. Review > Columns has 'Fields fed by more than one column': pick a field (for example Premium) and add any number of SOV columns to it. It shows how the columns combine (values and premium are added, text is the first non-blank column), "
        "the total of the added columns, and saves the choice to the account.",
        "Affordable Homes: the raw bordereau column names are now part of the account - premium = buildprem1 + bppprem1 + olotprem1 + bincprem1, building = build1 + openlot1, contents = bpp1 + inlmar1, BI = businc1, stated TIV = section1 - "
        "checked row by row against your 202606 workbook (premium 1,877,491, TIV 373,932,448). The 'deductible' column (all 0) no longer overrides ded1. "
        "New assumption 'Windstorm deductible from a % in the wind column': 5% in wind1 is the windstorm and tornado deductible (0.05), as in the workbook (155 rows). A saved Affordable Homes is offered these with one button; nothing is changed silently.",
        "An SOV is matched to an account by comparing fields, not header names, so an account that knows several header names for one field (the Affordable Homes pivot names and the raw bordereau names) is still recognised.",
    ]),
    ("2.8.0", "2026-12-03", [
        "Text cleaning (new group of assumptions, saved with the account), built from the Excel Cleansing Tool's AutoClean_AddressData. One rule per field - location name, street address, city, county, account / insured name - sets: "
        "which characters stay (leave as is / remove commas / as the Excel tool / letters, numbers, spaces and hyphens / letters, numbers and spaces only), words to remove (Suite, Unit, Floor, Building, County ... any list), accents, "
        "a maximum length (cut at a whole word, or at the exact length like the Excel tool's Left$) and case. Quick-add presets give the common ones in one click.",
        "Policy numbers and location numbers are never touched. A name that is built from the policy number (location name = policy number, the VIN fallback policy + number, an account name that falls back to the policy number) keeps it exactly. "
        "PO Box addresses are kept as they are and are still flagged by check Q15.",
        "'Letters, numbers and spaces only' turns hyphens into spaces (Smith-Jones becomes Smith Jones), drops apostrophes and full stops (O'Brien becomes OBrien, Co. becomes Co) and writes & as 'and'. "
        "A comma inside a number is deleted (1,200 Main St becomes 1200 Main St); any other comma becomes a space, so words never glue together. Line breaks, tabs and non-breaking spaces become single spaces.",
        "What was changed is reported on Review, in the Data Assumptions sheet and in the Rules file: for each field how many values changed and which step changed them. A field with a text rule uses it instead of the 'Address text' / 'Suite / Unit / Floor' settings.",
        "New checks: Q40 (info) names and addresses with characters other than letters, numbers and spaces, and Q41 account / insured name longer than 60 characters, both from the Excel tool's sanity rules, each with a one-click fix that saves the matching text rule.",
        "Accounts, built-in accounts and Rules files made before 2.8.0 give exactly the same files as before (the new assumption defaults to no rules).",
    ]),
    ("2.7.1", "2026-12-02", [
        "Dates: there were two date settings and the wrong-sounding one looked like the right one. 'Dates are day first' only changes how the app READS dates typed as text in the SOV; it never changed the files. "
        "The files are written in the format of 'Date format in the files', which stayed mm/dd/yyyy, so ticking the first one gave US dates. Now: the file setting is named clearly (dd/mm/yyyy (UK), mm/dd/yyyy (US), yyyy-mm-dd), "
        "the reading setting says what it is for, and the Dates group shows a live example from your own SOV (for example 2026-01-09 written as 09/01/2026), warns when the two disagree and has a one-click 'Write UK dates' button.",
        "DOL now writes UK dates (dd/mm/yyyy) in the LOC and ACC. A DOL you saved earlier keeps its rules; the Rules page offers the change with one button (nothing is changed silently). Replays of older Rules files still reproduce byte for byte.",
        "The Working sheet of the review workbook shows dates in the account's date format as well (it showed yyyy-mm-dd).",
        "Fixed: after the rules changed underneath an open assumptions group (apply a built-in update, a one-click fix, discard, restore) the group could keep showing the OLD value in a dropdown while the rules already had the new one - "
        "and pressing 'Apply and save' there would have put the old value back. Those fields now start from the new values.",
        "Fixed: the DOL report (and any workbook produced by a reporting tool that does not record the size of its sheets) was opened on its Cover Page - 4 rows - instead of the data sheet. The app now measures such sheets by reading them, "
        "and no longer prefers sheets called Cover, Notes, Readme, Summary and the like. The sheet list shows the real row counts.",
    ]),
    ("2.7.0", "2026-12-02", [
        "Row rules (new group of assumptions, saved with the account): delete a row, or change a value, when a test is true. Fields: any mapped field, plus 'Policy suffix' (the text after the second hyphen, e.g. PD5 in CIC1006608-00-PD5). "
        "Tests: equals, contains, starts / ends with, is blank, matches a pattern, less / more than, and their opposites. They run first, in the order listed. The counts, the Excel rows and the reason appear in the reconciliation, the control totals, "
        "the review workbook and the Rules file. A quick-add list gives the common rules in one click.",
        "Avant: a built-in row rule removes every row whose policy suffix does not start with PD (physical damage) - CIC1006608-00-PD5 stays, -NT / -EX / -MI go. Avant now also cuts ZIP codes to 5 digits and fills every currency column "
        "on the LOC. A saved Avant keeps your rules: the Rules page offers the new built-in rules with one button.",
        "ZIP codes: US ZIP+4 such as 77521-2291 (or 775212291, or 77521 2291) is cut to 77521. It is the assumption 'ZIP codes cut to 5 digits', and the ZIP check now has a one-click fix for it.",
        "Negative premium (check Q27): two one-click fixes that save a row rule with the account - set the negative premium to 0, or delete those rows. The Excel rows and the premium difference are explained in the control totals.",
        "Currency: new field 'Currency' (map a SOV column such as Currency / CCY). Symbols and names are understood ($, £, EUR, Pounds ...); blank uses the account's currency. It fills every currency column of the LOC and the ACC (per policy). "
        "The Working sheet and the control totals show the currency, and a new check (Q38) flags a currency that is not recognised.",
        "Accepting a warning is now one click: a big 'Accept this warning' button at the top of the issue (an optional note beside it), and the next issue opens by itself.",
        "Rules Used / Mapping / Working sheets and the plain-English description cover the new rules. Replays of Rules files made by 2.6.x still reproduce byte for byte (the new assumptions default to off).",
        "Fixed (2.6.1): 2.6.0 would not start on Posit Connect (Python 3.11) because of a backslash inside an f-string expression in the FAQ text.",
    ]),
    ("2.6.0", "2026-12-02", [
        "Rules rebuilt from the ground up. An account is its rules: mapping, every assumption and the codes. They are saved the moment you change them - there is no Save button - and a numbered version is frozen automatically "
        "the first time you download, so every output names the exact rules that made it. Edit, see the result, download: nothing to remember.",
        "A Rules file (Rules_Used.json) is written with every output, and the review workbook has a Rules Used sheet. They hold the full mapping (every SOV column, where each mapping came from), all 76 assumptions as used, the code chosen for every "
        "construction / occupancy description, your run decisions (rows excluded, corrections, accepted warnings), a fingerprint of the input file and a fingerprint of each output file. An Excel mapping file of the same rules is in the ZIP too.",
        "Replay: load the SOV, load the Rules file, and the app rebuilds the files and proves they are byte-for-byte the same as the originals. A Rules file also restores an account, and applies to a renewal SOV.",
        "Clear: every assumption is in one place, grouped by what it does, each with its meaning and its default, with a mark on those changed since the last version, and a plain-English description of how the account is processed. "
        "The editor is generated from one registry, so the screen, the workbook and the mapping file can never disagree.",
        "Accounts now store every assumption explicitly, not only those that differ from the app's defaults, so a later change to a default can never alter an old account. Versions can be compared, restored, or downloaded as an Excel mapping file.",
        "The shared 'Remember for all accounts' buttons are gone: rules belong to the account, and the shared library only suggests. The Accounts page is now Rules.",
    ]),
    ("2.5.0", "2026-12-01", [
        "Excel binary workbooks (.xlsb) can be uploaded. The app reads them itself - nothing new to install - and a 104,000-row bordereau loads in about 6 seconds. Sheet list, header detection and row numbers work as for .xlsx.",
        "File format fixed: choosing CSV now gives a .csv file name whatever the account's file-name pattern says (the patterns had .txt written into them). Existing saved accounts are converted to the {ext} pattern automatically.",
        "The review workbook now holds the complete final LOC and ACC exactly as exported - every row, including the storm-surge and fire-following copies - however large (a 163,000-row APD LOC builds in about 20 seconds). "
        "Previously the LOC was left out above about 4 million cells and sheets stopped at 40-60 thousand rows. Numbers are stored as numbers; postcodes, dates and anything with leading zeros stay text. Tick box to leave them out.",
        "Control totals: locations, accounts, TIV and premium compared across the SOV as received, the cleansed data and the final LOC / ACC files, with differences explained or flagged. Also shows file row counts, TIV by peril, "
        "storm-surge / fire-following totals and integrity checks (every LOC account has an ACC line, no duplicate location numbers). Shown on the Export page, as a new tab on Check & fix, as the first sheet of the review workbook, "
        "as Control_Totals.csv in the ZIP and in the export history.",
        "Reasons for differences are now complete: they also cover default values used for zero / blank / '-' values and premium taken from the first row. The SOV figures are now always the SOV as received - "
        "they no longer change when you correct a value on the Check page.",
        "Fixed: the Export controls (file format, columns, SS / FF copies) and the Upload fields (account name, period, line of business, prepared / checked by, notes) dropped every second change, because their default "
        "moved with the value being edited. This is the other half of 'CSV stays TXT'. They now keep their value.",
        "New check Q37: a policy whose premium, added up over its rows, is bigger than the total value of its locations (typically a policy-level premium repeated on every row). One-click fix: count the premium once per policy.",
        "A damaged upload now shows a clear message instead of an error page.",
        "Fixed: every download used to throw away the computed result and the built workbook (a full recompute, and the ZIP button then pointed at a file that no longer existed). Downloads no longer disturb anything.",
    ]),
    ("2.4.0", "2026-11-30", [
        "Avant account built from your 202512 workbook and final files (11,225 vehicles, 160 policies): value = the SOV value (25,000 where it is zero or '-'), deductible looked up from the policy suffix "
        "(PD1 1,000 / PD2 2,500 / PD5 5,000 / PDX 10,000 ...), construction 45 / occupancy 0, location number = record number, location name = VIN (policy + number where the VIN contains *), "
        "account name = the first location's name, ACC policy number cut to 17 characters, dd/mm/yyyy dates, no LOC currencies, no building details, site limit = value, 87-column LOC and 28-column ACC layouts.",
        "DESIGNCODE and the SS / FF copies now follow your engine exactly: main rows get 1 when the account has both wind (2) and flood (4), otherwise 0; the _SS and _FF copies get 0. "
        "SS copies keep the flood terms as windstorm, FF copies keep the fire terms as earthquake, SS for the policies that have flood cover (as in your DOL and Affordable files). This replaces the DESIGNCODE rule in 2.3.0, which had it the wrong way round.",
        "New assumptions (stored in the account's mapping file): deductible by policy suffix, default value when zero, location name fallback for VINs with *, blank city when it starts with a number, "
        "blank LOC columns, blank LOC currencies, no contents / BI columns, ACC policy number length, account name from the first location.",
        "New check Q36: every policy suffix has a deductible in the account's table.",
    ]),
    ("2.3.0", "2026-11-30", [
        "Affordable Homes account built from your 202603 workbook and final files: construction and occupancy from the construction text (Frame 1 / Masonry 2 / mobile home and N/A 5A), "
        "building / contents / time element values, wind deductible separate from the other perils, earthquake and flood for IM policies only, wind and tornado from the wind column, "
        "location number AUI + sequence, expiry = inception + 365 days, unknown year built = latest policy year - 3, your 143-column LOC and 31-column ACC layouts, dd/mm/yyyy dates.",
        "Decisions applied: DOL construction 44, DOL location number sequential and location / account name = insured name, DESIGNCODE 0 on the main rows and 1 on the separate SS copies (DOL, APD and Affordable).",
        "New assumptions (all stored in the account mapping file): peril cover by line of business, extra exclusion words, wind deductible, location number prefix, text copied from another field, "
        "occupancy from the construction text, unknown year offset, default expiry, minimum number of buildings and the SS DESIGNCODE.",
        "Fixed: premium on the ACC is always summed from the SOV, so the stale pivot totals seen in the Affordable final (12 policies short) cannot recur.",
    ]),
    ("2.2.0", "2026-11-30", [
        "Account profiles: every account (APD, DOL, Affordable Homes, Avant, General) has its own mapping file holding its column mappings, "
        "assumptions (every setting), construction / occupancy / roof code choices and a version history. Create a new one from any SOV, duplicate, edit, "
        "export to / import from Excel (.xlsx) or .json, and reset a built-in back to its original.",
        "The app picks the account automatically when the SOV's headers match a profile, and the Review page shows exactly what has changed since the profile was last saved, "
        "with one button to save it (version and change note recorded).",
        "New account rules, tested against your DOL final files: location number and name = policy number, USERID1 built from named SOV columns, DESIGNCODE 1 on every location of a policy with flood, "
        "storm-surge copies only for flood policies, zero-filled uncovered perils, premium as absolute values, account name = policy number, fixed ACC columns, "
        "per-account file names and the 82-column DOL / 31-column ACC layouts, and the option to switch individual checks off for an account.",
        "Replaces the line-of-business presets. Existing saved presets are converted to account profiles automatically.",
    ]),
    ("2.1.0", "2026-11-30", [
        "Check & fix: every error and warning has a plain-English explanation, one-click fixes and an editable table of the affected rows.",
        "Corrections are kept, listed, can be undone one by one, and are written to the review workbook. Warnings can be accepted with a note.",
        "Commercial Auto (APD) rules from your APD files: default construction 44 / occupancy 0, fixed value and deductible, SS / FF copies, compact layout, tab-delimited files.",
        "Instructions page, Version history, export history in the Library and a comparison with the last export of the same account.",
    ]),
    ("2.0.0", "2026-11-30", [
        "New flow: Upload, Review, Results, Export. Mapping by exception, header matching that ignores case, punctuation and years, learning from last year's cleansed file.",
        "Totals rows left out automatically. Blanket amount spreading. 35 checks ported from the Excel tool's sanity rules. Data Assumptions sheet.",
    ]),
    ("1.0.0", "2026-11-27", ["First version: upload, column mapping, construction and occupancy codes, LOC and ACC export, optional RMS geocoder."]),
]
BUILD = f"rms-cleansing-v{APP_VERSION}-{APP_DATE.replace('-', '')}"
APP_TITLE = "RMS Cleansing"
NOW_YEAR = dt.date.today().year
LOCNAME_MAX = 100

# ----------------------------------------------------------------------------------------------------------------------
# Field catalogue (what an SOV column can map to): key, label, group, kind, combine, help
#   combine: first = first non-blank across mapped columns | join = joined with a space | sum = added up | list = tried in order
# ----------------------------------------------------------------------------------------------------------------------
FIELDS = [
    ("ACCNTNUM", "Policy / account number", "Policy", "text", "first", "Drives the ACC file - one ACC row per policy."),
    ("ACCNTNAME", "Insured / account name", "Policy", "text", "first", "Optional. Defaults to the policy number."),
    ("Incep_Description", "Policy effective date", "Policy", "date", "first", ""),
    ("Exp_Description", "Policy expiry date", "Policy", "date", "first", ""),
    ("LOB", "Line of business", "Policy", "text", "first", "Written to LOBNAME / USERDEF1 in the ACC file."),
    ("Premium", "Premium", "Policy", "num", "sum", "Summed per policy into BLANPREAMT."),
    ("LOCNUM", "Location number", "Location", "text", "first", "Generated if not in the SOV."),
    ("Location Name description", "Location name", "Location", "text", "join", ""),
    ("Street_Description", "Street address", "Address", "text", "join", ""),
    ("City_Description", "City", "Address", "text", "first", ""),
    ("County_Description", "County", "Address", "text", "first", ""),
    ("State_Description", "State (code or name)", "Address", "text", "first", "Either CA or California works."),
    ("Postalcode_Original", "ZIP / postal code", "Address", "text", "first", ""),
    ("Country Description", "Country", "Address", "text", "first", "Defaults to the country in Settings."),
    ("Lat", "Latitude", "Address", "num", "first", "Used as supplied; blanks can be geocoded."),
    ("Long", "Longitude", "Address", "num", "first", ""),
    ("Building Value", "Building value", "Values", "num", "sum", "Several columns can map here - they are added."),
    ("Content Value", "Contents value", "Values", "num", "sum", ""),
    ("BI Value", "Business income value", "Values", "num", "sum", ""),
    ("TIV_Description", "Total TIV per SOV (check only)", "Values", "num", "first", "Used only to reconcile."),
    ("Currency", "Currency", "Values", "text", "first", "ISO code such as USD or GBP (a symbol or a name such as $ or Pounds is understood). Blank = the account's currency."),
    ("No of Buildings description", "Number of buildings", "Building", "text", "first", ""),
    ("Construction Description", "Construction", "Building", "text", "list", "Several columns are tried in order."),
    ("Occupancy Description", "Occupancy", "Building", "text", "list", "Several columns are tried in order."),
    ("Yearbuilt description", "Year built", "Building", "text", "first", ""),
    ("YearUpgrade description", "Year upgraded", "Building", "text", "first", ""),
    ("No of stories description", "Number of stories", "Building", "text", "first", ""),
    ("FloorArea_Description", "Floor area", "Building", "text", "first", "Acres and m2 are converted to sq ft."),
    ("Fire Sprinklers_Description", "Sprinklers", "Secondary", "text", "first", "Y / N / Partial."),
    ("RoofGeometry_Description", "Roof shape", "Secondary", "text", "first", ""),
    ("RoofPitch_Description", "Roof pitch / slope", "Secondary", "text", "first", ""),
    ("RoofAge_Description", "Roof age / year", "Secondary", "text", "first", ""),
    ("RoofFrame_Description", "Roof frame", "Secondary", "text", "first", ""),
    ("RoofSys_Description", "Roof cover / system", "Secondary", "text", "first", ""),
    ("Limit", "Limit", "Terms", "num", "first", "Optional site limit."),
    ("Deductible", "Deductible", "Terms", "text", "first", "5% or 5,000 or 1,000/2,500 (last part is used)."),
    ("Earthquake Exclusion", "Earthquake excluded? (Y/N)", "Terms", "text", "first", "Y = excluded."),
    ("Flood Exclusion", "Flood excluded? (Y/N)", "Terms", "text", "first", "Y = excluded."),
    ("Wind Hail Exclusion", "Wind / hail excluded? (Y/N)", "Terms", "text", "first", "Y = excluded."),
    ("Wind Deductible", "Wind / tornado deductible", "Terms", "text", "first", "Used for windstorm and tornado when mapped; other perils use Deductible."),
    ("USERID1", "User ID 1", "Other", "text", "first", "Passed through."),
    ("USERID2", "User ID 2", "Other", "text", "first", "Passed through."),
    ("USERTXT1", "User text 1", "Other", "text", "first", "Passed through."),
    ("USERTXT2", "User text 2", "Other", "text", "first", "Passed through."),
    ("Firm", "Firm", "Other", "text", "first", "Used to build USERID1."),
    ("UwOfc", "Underwriting office", "Other", "text", "first", "Used to build USERID1 and by the LOB rule."),
    ("ProgName", "Program", "Other", "text", "first", "Used to build USERID1."),
]
FIELD_BY_KEY = {f[0]: f for f in FIELDS}
NOT_USED = "- not used -"


def field_option(key):
    f = FIELD_BY_KEY[key]
    return f"{f[2]} | {f[1]}"


OPTION_TO_KEY = {field_option(f[0]): f[0] for f in FIELDS}
KEY_TO_OPTION = {k: v for v, k in OPTION_TO_KEY.items()}
FIELD_OPTIONS = [NOT_USED] + [field_option(f[0]) for f in FIELDS]
LABEL_TO_KEY = {f[1].lower(): f[0] for f in FIELDS}
ALIASES = {"GrossArea Description": "FloorArea_Description", "FloorArea Description": "FloorArea_Description",
           "Location Name": "Location Name description", "LocationName": "Location Name description"}
_NUM_SUFFIX = re.compile(r"^(Building Value|Content Value|BI Value|Construction Description|Occupancy Description)\s*\d+$")


def to_field_key(legacy):
    legacy = (legacy or "").strip()
    if legacy in FIELD_BY_KEY:
        return legacy
    if legacy in ALIASES:
        return ALIASES[legacy]
    m = _NUM_SUFFIX.match(legacy)
    if m:
        return m.group(1)
    return LABEL_TO_KEY.get(legacy.lower(), "")


def any_to_field_key(text):
    """Field key from a key, a label or a 'Group | Label' option. '-' for not used, '' if not recognised."""
    t = str(text or "").strip()
    if t in ("", "-") or t.lower() in ("- not used -", "not used", "none"):
        return "-"
    return OPTION_TO_KEY.get(t) or to_field_key(t) or LABEL_TO_KEY.get(t.split("|")[-1].strip().lower(), "")


# Headers of the Auto / dealer SOVs that the library knows are "not needed" so these SOVs map with no clicks
KNOWN_UNUSED_HEADERS = ["Policyid", "DateCanc", "Make", "Model", "CollDed", "CompDed", "CostNewStatedAmt", "Colprem", "PolicyPrem", "producttype",
                        "VehicleType", "transcode", "InsZip", "UwOfcName", "ProgId", "FacRe", "PolicySource", "ReportDate", "EOMDate", "megaregion",
                        "region", "RenewalFlag", "agtid", "unitnum"]

# ----------------------------------------------------------------------------------------------------------------------
# RMS layouts.  'full' = the Excel template; 'apd' and 'dol' = the compact layouts of your existing files.
# ----------------------------------------------------------------------------------------------------------------------
LOC_COLUMNS = ("ACCNTNUM ADDRMATCH LOCNUM LOCNAME ADDRESSNUM STREETNAME POSTALCODE CITYCODE CITY COUNTYCODE COUNTY STATECODE STATE "
               "CRESTA CNTRYSCHEME CNTRYCODE BLDGSCHEME BLDGCLASS OCCSCHEME OCCTYPE INCEPTDATE EXPIREDATE LATITUDE LONGITUDE "
               "NUMBLDGS NUMSTORIES YEARBUILT YEARUPGRAD EQSLINS FRSPRINKLERSYS EQCV2PCTSP ROOFSYS ROOFGEOM ROOFAGE ROOFFRAME SLOPE "
               "FLOORAREA AREAUNIT USERID1 USERID2 USERTXT1 USERTXT2 FLZONE HUZONE OTHERZONE").split()
PERILS = [("EQ", "Earthquake", 1), ("WS", "Windstorm", 2), ("TO", "Tornado / hail", 3), ("FL", "Flood", 4), ("FR", "Fire", 5)]
PERIL_SUFFIXES = ("CV1VAL CV2VAL CV2CVM CV9VAL CV9CVM CV3VAL CV3POI SITEDED COMBINEDDED CV1VCUR CV2VCUR CV9VCUR CV3VCUR "
                  "SITEDCUR COMBINEDDCUR").split()
for _p, _n, _i in PERILS:
    LOC_COLUMNS += [_p + s for s in PERIL_SUFFIXES]
LOC_COLUMNS += ["DESIGNCODE"] + [p + "SITELIM" for p, _, _ in PERILS]
EXTRA_LOC = ["WSCV1DCUR", "TOCV1DCUR"]                 # internal extras (only the Affordable layout uses them)
LOC_ALL = LOC_COLUMNS + EXTRA_LOC
PERIL_COLS = [p + s for p, _, _ in PERILS for s in PERIL_SUFFIXES] + [p + "SITELIM" for p, _, _ in PERILS]

ACC_COLUMNS = ("ACCNTNUM ACCNTNAME USERDEF1 USERDEF2 USERDEF3 USERTXT1 USERTXT2 LOBNAME CEDANTID CEDANTNAME UWRITRNAME BRANCHNAME "
               "POLICYNUM POLICYTYPE POLICYSTAT INCEPTDATE EXPIREDATE BLANPREAMT BLANPRECUR UNDCOVAMT UNDCOVCUR PARTOF PARTOFCUR "
               "BLANLIMAMT BLANLIMCUR BLANDEDAMT BLANDEDCUR MINDEDAMT MINDEDCUR MAXDEDAMT MAXDEDCUR").split()

ACC_ALL = ACC_COLUMNS + ["USERDEF4"]            # internal ACC frame: the template columns plus USERDEF4 (layouts pick what they need)
AFF_LOC_COLUMNS = "ACCNTNUM LOCNUM LOCNAME USERID1 USERID2 USERTXT1 USERTXT2 INCEPTDATE EXPIREDATE STREETNAME POSTALCODE CITY STATECODE COUNTY CNTRYSCHEME CNTRYCODE NUMBLDGS NUMSTORIES FLOORAREA BLDGSCHEME BLDGCLASS OCCSCHEME OCCTYPE YEARBUILT EQCV1VAL EQCV2VAL EQCV2CVM EQCV9VAL EQCV9CVM EQCV3VAL EQCV3POI EQSITEDED EQCOMBINEDDED EQCV1LIMIT EQCV2LIMIT EQCV3LIMIT WSCV1VAL WSCV1DED WSCV1DCUR WSCV2VAL WSCV2CVM WSCV2DED WSCV2DCUR WSCV9VAL WSCV9CVM WSCV3VAL WSCV3DED WSCV3DCUR WSCV3POI WSSITEDED WSCOMBINEDDED WSCV1LIMIT WSCV2LIMIT WSCV3LIMIT TOCV1VAL TOCV1DED TOCV1DCUR TOCV2VAL TOCV2CVM TOCV2DED TOCV2DCUR TOCV9VAL TOCV9CVM TOCV3VAL TOCV3DED TOCV3DCUR TOCV3POI TOSITEDED TOCOMBINEDDED TOCV1LIMIT TOCV2LIMIT TOCV3LIMIT FLCV1VAL FLCV2VAL FLCV2CVM FLCV9VAL FLCV9CVM FLCV3VAL FLCV3POI FLSITEDED FLCOMBINEDDED FLCV1LIMIT FLCV2LIMIT FLCV3LIMIT FRCV1VAL FRCV2VAL FRCV2CVM FRCV9VAL FRCV9CVM FRCV3VAL FRCV3POI FRSITEDED FRCOMBINEDDED FRCV1LIMIT FRCV2LIMIT FRCV3LIMIT EQCV1VCUR EQCV2VCUR EQCV9VCUR EQCV3VCUR EQSITEDCUR EQCOMBINEDDCUR WSCV1VCUR WSCV2VCUR WSCV9VCUR WSCV3VCUR WSSITEDCUR WSCOMBINEDDCUR TOCV1VCUR TOCV2VCUR TOCV9VCUR TOCV3VCUR TOSITEDCUR TOCOMBINEDDCUR FLCV1VCUR FLCV2VCUR FLCV9VCUR FLCV3VCUR FLSITEDCUR FLCOMBINEDDCUR FRCV1VCUR FRCV2VCUR FRCV9VCUR FRCV3VCUR FRSITEDCUR FRCOMBINEDDCUR EQCV1LCUR EQCV2LCUR EQCV3LCUR WSCV1LCUR WSCV2LCUR WSCV3LCUR TOCV1LCUR TOCV2LCUR TOCV3LCUR FLCV1LCUR FLCV2LCUR FLCV3LCUR FRCV1LCUR FRCV2LCUR FRCV3LCUR DESIGNCODE EQSLINS".split()
AVANT_LOC_COLUMNS = "ACCNTNUM LOCNUM LOCNAME STREETNAME CITY COUNTY STATE POSTALCODE CNTRYSCHEME CNTRYCODE LATITUDE LONGITUDE INCEPTDATE EXPIREDATE NUMBLDGS NUMSTORIES FLOORAREA BLDGSCHEME BLDGCLASS OCCSCHEME OCCTYPE YEARBUILT USERID1 USERID2 USERTXT1 USERTXT2 EQCV1VAL EQCV2VAL EQCV3VAL EQCV3POI EQSITEDED EQCOMBINEDDED EQCV1VCUR EQCV2VCUR EQCV3VCUR EQSITEDCUR EQCOMBINEDDCUR WSCV1VAL WSCV2VAL WSCV3VAL WSCV3POI WSSITEDED WSCOMBINEDDED WSCV1VCUR WSCV2VCUR WSCV3VCUR WSSITEDCUR WSCOMBINEDDCUR TOCV1VAL TOCV2VAL TOCV3VAL TOCV3POI TOSITEDED TOCOMBINEDDED TOCV1VCUR TOCV2VCUR TOCV3VCUR TOSITEDCUR TOCOMBINEDDCUR FLCV1VAL FLCV2VAL FLCV3VAL FLCV3POI FLSITEDED FLCOMBINEDDED FLCV1VCUR FLCV2VCUR FLCV3VCUR FLSITEDCUR FLCOMBINEDDCUR FRCV1VAL FRCV2VAL FRCV3VAL FRCV3POI FRSITEDED FRCOMBINEDDED FRCV1VCUR FRCV2VCUR FRCV3VCUR FRSITEDCUR FRCOMBINEDDCUR DESIGNCODE EQSITELIM WSSITELIM TOSITELIM FLSITELIM FRSITELIM".split()
AVANT_ACC_COLUMNS = "ACCNTNUM INCEPTDATE EXPIREDATE POLICYTYPE BLANPREAMT ACCNTNAME POLICYNUM POLICYSTAT UWRITRNAME BRANCHNAME LOBNAME CEDANTNAME USERDEF1 USERDEF2 USERDEF3 USERTXT1 USERTXT2 BLANPRECUR BLANLIMAMT BLANLIMCUR PARTOF PARTOFCUR UNDCOVAMT UNDCOVCUR BLANDEDAMT BLANDEDCUR MINDEDAMT MINDEDCUR".split()
AFF_ACC_COLUMNS = "ACCNTNUM ACCNTNAME USERDEF1 USERDEF2 USERDEF3 USERDEF4 USERTXT1 USERTXT2 UWRITRNAME BRANCHNAME LOBNAME CEDANTID POLICYNUM POLICYTYPE POLICYSTAT INCEPTDATE EXPIREDATE BLANPREAMT BLANPRECUR UNDCOVAMT UNDCOVCUR PARTOF PARTOFCUR BLANLIMAMT BLANLIMCUR BLANDEDAMT BLANDEDCUR MINDEDAMT MINDEDCUR MAXDEDAMT MAXDEDCUR".split()
_COMPACT_HEAD = ("ACCNTNUM LOCNUM LOCNAME INCEPTDATE EXPIREDATE STREETNAME CITY STATE COUNTY POSTALCODE LATITUDE LONGITUDE CNTRYSCHEME CNTRYCODE "
                 "NUMBLDGS NUMSTORIES FLOORAREA USERID1 USERID2 USERTXT1 USERTXT2 BLDGSCHEME BLDGCLASS OCCSCHEME OCCTYPE YEARBUILT").split()
_COMPACT_PERIL = "CV1VAL CV2VAL CV3VAL CV3POI SITEDED COMBINEDDED CV1VCUR CV2VCUR CV3VCUR SITEDCUR COMBINEDDCUR".split()
_COMPACT_PERILS = [p + s for p, _, _ in PERILS for s in _COMPACT_PERIL]
_ACC_TAIL = ("UWRITRNAME BRANCHNAME LOBNAME CEDANTID CEDANTNAME POLICYNUM POLICYTYPE POLICYSTAT INCEPTDATE EXPIREDATE BLANPREAMT BLANPRECUR UNDCOVAMT UNDCOVCUR "
             "PARTOF PARTOFCUR BLANLIMAMT BLANLIMCUR BLANDEDAMT BLANDEDCUR MINDEDAMT MINDEDCUR MAXDEDAMT MAXDEDCUR").split()
LOC_LAYOUTS = {"full": LOC_COLUMNS, "avant": AVANT_LOC_COLUMNS, "aff": AFF_LOC_COLUMNS, "apd": _COMPACT_HEAD + _COMPACT_PERILS + ["EQSLINS", "DESIGNCODE"], "dol": _COMPACT_HEAD + _COMPACT_PERILS + ["DESIGNCODE"]}
ACC_LAYOUTS = {"full": ACC_COLUMNS, "avant": AVANT_ACC_COLUMNS, "aff": AFF_ACC_COLUMNS, "apd": "ACCNTNUM ACCNTNAME USERDEF1 USERDEF2 USERDEF3 USERTXT2".split() + _ACC_TAIL,
               "dol": "ACCNTNUM ACCNTNAME USERDEF1 USERDEF2 USERDEF3 USERTXT1 USERTXT2".split() + _ACC_TAIL}
LAYOUT_LABELS = {"full": "Full template (126 LOC / 31 ACC columns)", "avant": "Avant layout (87 LOC / 28 ACC columns)", "aff": "Affordable layout (143 LOC / 31 ACC columns)", "apd": "APD layout (83 LOC / 30 ACC columns)", "dol": "DOL layout (82 LOC / 31 ACC columns)"}

# ----------------------------------------------------------------------------------------------------------------------
# Settings ("assumptions").  Everything an account profile stores lives here.
# ----------------------------------------------------------------------------------------------------------------------
DEFAULTS = {
    "profile": "General",
    "currency": "USD", "country_default": "US", "dayfirst": False, "date_out": "%m/%d/%Y",
    "year_format": "year", "unknown_year": "0", "year_cap": 0, "strip_unit_words": True, "address_clean": "full", "zip5": True,
    "peril_EQ": True, "peril_WS": True, "peril_TO": True, "peril_FL": True, "peril_FR": True,
    "blank_means_covered": True, "bi_months": 12, "uncovered_zeros": False,
    "ded_mode": "column", "ded_fixed": 0.0, "wind_pct_ded": False, "sitelim_mode": "none", "limit_as_building": True,
    "value_mode": "sov", "fixed_value": 0.0,
    "use_default_codes": False, "default_con": "0", "default_occ": "0", "unknown_con": "0", "unknown_occ": "0",
    "premium_basis": "sum", "premium_abs": False,
    "locnum_mode": "auto", "locnum_prefix": "", "locname_mode": "sov", "userid1_from_extras": True, "userid1_max": 29, "userid1_parts": [],
    "loc_constants": {}, "acc_constants": {}, "lob_rule": {}, "acc_usertxt2_chars": 0, "acc_name_mode": "insured",
    "designcode_mode": "constant", "fill_down": [], "fix_territories": False,
    "cedant_name": "AmTrust", "cedant_id": "1", "blanket_limit": "1",
    "ss_ff": False, "ss_scope": "all", "copies_designcode": "0", "skip_checks": [], "row_rules": [], "text_rules": [],
    "lob_perils": {}, "excl_tokens": [], "bldgs_min": 1, "loc_text_copy": {}, "occ_from_con": False, "unknown_year_offset": 0,
    "exp_default_days": 0, "eqslins_mode": "constant", "acc_usertxt1_lob": False, "combined_ded": "0", "cv_extras": False,
    "ded_suffix_table": {}, "value_zero_default": 0.0, "locname_star_fallback": False, "city_digit_blank": False, "loc_blank_cols": [], "loc_currency_blank": False,
    "omit_cv23": False, "policynum_chars": 0, "copies_sitelim_zero": False,
    "export_format": "csv", "export_layout": "full", "file_loc": "{base}_LOC.{ext}", "file_acc": "{base}_ACC.{ext}",
    # per-account working choices: never part of a profile or of your saved defaults
    "drop_duplicates": False, "prorate": False, "exclude_rows": "", "blanket_amt": 0.0, "blanket_on": "Building", "blanket_basis": "Building",
    "auto_totals": True,
}
PER_ACCOUNT_KEYS = ("exclude_rows", "drop_duplicates", "prorate", "blanket_amt", "blanket_on", "blanket_basis", "auto_totals")
PROFILE_KEYS = [k for k in DEFAULTS if k not in PER_ACCOUNT_KEYS and k != "profile"]
PROJECT_DEFAULTS = {"name": "", "period": "", "lob": "", "prepared_by": "", "checked_by": "", "inception": "", "expiry": "", "notes": ""}

# label and plain-English meaning of every assumption (used by the Accounts page and the mapping file)
SETTING_INFO = {
    "currency": ("Currency when the SOV has none", "Written in every currency column unless a Currency column is mapped (symbols and names such as $ or Pounds are understood)."), "country_default": ("Country when blank", "ISO2 country used when the SOV has none."),
    "dayfirst": ("Read SOV text dates day first (dd/mm/yyyy)", "Only for dates typed as TEXT in the SOV, such as 03/04/2026 (is that 3 April or 4 March?). Real Excel dates are never ambiguous. This does NOT change the format of the files - use 'Date format in the files' for that."),
    "date_out": ("Date format in the files", "How every date in the LOC and ACC (and the Working sheet) is written: dd/mm/yyyy (UK), mm/dd/yyyy (US) or yyyy-mm-dd."),
    "year_format": ("Year built written as", "'year' = 4-digit year, 'legacy' = 01/01/yyyy."), "unknown_year": ("Unknown year written as", "Used when year format is 'year'."),
    "year_cap": ("Cap year built at", "0 = no cap."), "strip_unit_words": ("Remove Suite / Unit / Floor words", "Only when address text is cleaned."),
    "address_clean": ("Address text", "'full' removes punctuation, 'light' keeps the text as it is."), "zip5": ("ZIP codes cut to 5 digits", "US ZIP codes: 77521-2291 becomes 77521, and 2108 becomes 02108. Off = kept exactly as in the SOV."),
    "peril_EQ": ("Model earthquake", ""), "peril_WS": ("Model windstorm", ""), "peril_TO": ("Model tornado / hail", ""), "peril_FL": ("Model flood", ""), "peril_FR": ("Model fire", ""),
    "blank_means_covered": ("Blank exclusion flag = covered", "If an exclusion column is blank the peril is covered."), "bi_months": ("BI period of indemnity (months)", ""),
    "uncovered_zeros": ("Zero-fill uncovered perils", "Uncovered perils still get CV2 / CV3 = 0, POI and combined deductible filled (as in the DOL files)."),
    "ded_mode": ("Site deductible from", "'column' = SOV deductible, 'fixed' = a fixed amount, 'none' = 0."), "ded_fixed": ("Fixed deductible", "Under 1 = a percentage."),
    "wind_pct_ded": ("Windstorm deductible from a % in the wind column", "A percentage in the wind / hail column (for example 5% in the Affordable Homes wind1 column) is the windstorm and tornado deductible (0.05). "
                     "Rows with no % there use the site deductible; the other perils always use the site deductible."),
    "sitelim_mode": ("Site limit", "'none', 'tiv' or 'column'."), "limit_as_building": ("Limit is the building value", "When a row has no values the Limit is used as building value."),
    "value_mode": ("Location values", "'sov' = from the SOV, 'fixed' = one fixed value per location."), "fixed_value": ("Fixed value per location", ""),
    "use_default_codes": ("Use default construction and occupancy", "One construction and one occupancy code for every location."),
    "default_con": ("Default construction code", ""), "default_occ": ("Default occupancy code", ""), "unknown_con": ("Unknown construction code", ""), "unknown_occ": ("Unknown occupancy code", ""),
    "premium_basis": ("Premium per policy", "'sum' adds the location premiums, 'first' takes the first row."), "premium_abs": ("Premium as absolute value", "Negative premiums are made positive before summing."),
    "locnum_mode": ("Location numbers", "'auto' = the SOV's, 'sequential' = 1,2,3 per policy, 'global' = 1,2,3 across the file, 'policy' = the policy number."),
    "locnum_prefix": ("Location number prefix", "Text put in front of every location number, e.g. AUI gives AUI1, AUI2."),
    "locname_mode": ("Location name", "'sov' = the SOV's, 'prefix' = number_name, 'locnum' = the location number, 'policy' = the policy number, 'insured' = the insured name."),
    "userid1_from_extras": ("USERID1 from Firm / Office / Program", ""), "userid1_max": ("USERID1 maximum length", "0 = no limit."),
    "userid1_parts": ("USERID1 built from SOV columns", "List of columns joined with _ ; 'first_word' keeps only the first word."),
    "loc_constants": ("Fixed LOC columns", "Written wherever the SOV leaves a LOC column blank."), "acc_constants": ("Fixed ACC columns", "Written on every ACC row."),
    "lob_rule": ("Line-of-business rule", "If the field is in the list the LOB is 'yes', otherwise 'no'."), "acc_usertxt2_chars": ("ACC USERTXT2 = first N characters of the policy", "0 = off."),
    "acc_name_mode": ("ACC account name", "'insured' = the insured name, 'policy' = the policy number, 'first_locname' = the name of the policy's first location."),
    "designcode_mode": ("DESIGNCODE on the main rows", "'constant' = from the fixed LOC columns, 'wind_flood_policy' = 1 on every location of an account that has both wind and flood cover (ACC policy types 2 and 4), otherwise 0."),
    "fill_down": ("Fields filled down", "Blank cells take the value from the row above."), "fix_territories": ("PR / VI country", "Set the country to PR / VI for those states."),
    "cedant_name": ("Cedant name", ""), "cedant_id": ("Cedant id", ""), "blanket_limit": ("Blanket limit placeholder (ACC)", ""),
    "ss_ff": ("Storm-surge and fire-following copies", "Add _SS and _FF copies on export."),
    "copies_designcode": ("DESIGNCODE on the SS and FF copies", "Written on every _SS and _FF row. The main rows follow the DESIGNCODE setting (1 when the account has wind and flood)."),
    "lob_perils": ("Perils covered only for some lines", "e.g. {\"EQ\": [\"IM\"], \"FL\": [\"IM\"]} - earthquake and flood only where the LOB is IM."),
    "excl_tokens": ("Extra exclusion words", "Upper-case words in the exclusion columns that mean 'excluded', e.g. [\"WIND EXCL.\"]."),
    "bldgs_min": ("Minimum number of buildings", "1 = a blank or 0 becomes 1. 0 = keep 0."),
    "loc_text_copy": ("Text copied into LOC columns", "e.g. {\"USERTXT1\": \"Construction Description\"} - the SOV text (N/A left blank) is written to the column."),
    "occ_from_con": ("Occupancy from the construction text", "The occupancy code is looked up from the construction description (see the account's occupancy codes)."),
    "unknown_year_offset": ("Unknown year built = latest policy year minus N", "0 = off. Written as 01/01/yyyy."),
    "exp_default_days": ("Expiry = inception + N days when the SOV has none", "0 = off."),
    "eqslins_mode": ("EQSLINS", "'constant' = from the fixed LOC columns, 'occ_residential' = 0 when occupancy is 1, otherwise 1."),
    "acc_usertxt1_lob": ("ACC USERTXT1 = the policy's line of business", ""),
    "ded_suffix_table": ("Deductible by policy suffix", "e.g. {\"PD1\": 1000, \"PD2\": 2500}. The suffix is the text after the second '-' of the policy number. Empty = off."),
    "value_zero_default": ("Value when the SOV value is zero, blank or '-'", "e.g. 25000. 0 = off."),
    "locname_star_fallback": ("Location name = policy + number when the name has *", "Used for VINs masked with asterisks."),
    "city_digit_blank": ("City left blank when it starts with a number", ""),
    "loc_blank_cols": ("LOC columns always left blank", "e.g. [\"NUMBLDGS\", \"NUMSTORIES\", \"FLOORAREA\"]."),
    "loc_currency_blank": ("No currencies on the LOC file", "Leaves every LOC currency column blank (the ACC file still has them)."),
    "omit_cv23": ("No contents / BI / POI / combined deductible columns", "Leaves CV2, CV3, POI and COMBINEDDED blank on every peril."),
    "copies_sitelim_zero": ("Site limits cleared on the SS / FF copies are written as 0", "As the Avant workbook formulas do. Off = left blank (the SS / FF engine)."),
    "policynum_chars": ("ACC POLICYNUM uses the first N characters of the policy", "0 = the whole policy number. Avant uses 17."),
    "combined_ded": ("Combined deductible written", "The value in every COMBINEDDED column ('0' or blank)."),
    "cv_extras": ("Extra cover columns", "Contents valuation method 3 on EQ / WS / TO / FL and the wind deductible currency, as in the Affordable files."), "ss_scope": ("Storm-surge copies for", "'all' policies, 'flood_policies' (flood cover) or 'wind_flood_policies' (wind and flood cover - as the SS engine)."),
    "skip_checks": ("Checks switched off", "Check ids that do not apply to this account."),
      "row_rules": ("Row rules", "Delete a row, or change a value, when a test is true - for example delete rows whose policy suffix does not start with PD, or set a negative premium to 0. Applied first, in the order listed."),
      "text_rules": ("Text cleaning", "Clean names and addresses: which characters stay, words to remove, accents, a maximum length and case - one rule per field (location name, street, city, county, account name). "
                     "Policy numbers and location numbers are never changed. A field with a rule uses it instead of the 'Address text' setting."),
    "export_format": ("File format", "'csv' (comma separated) or 'txt' (tab separated). The file extension always follows the format chosen on Export."), "export_layout": ("File layout", "'full', 'apd' or 'dol'."),
    "file_loc": ("LOC file name", "Tokens: {name} {period} {base} {ext}. The extension is set by the file format, so .txt / .csv in a pattern is replaced."), "file_acc": ("ACC file name", "Tokens: {name} {period} {base} {ext}. The extension is set by the file format."),
}


def fmt_value(v):
    if isinstance(v, bool):
        return "Yes" if v else "No"
    if isinstance(v, list) and v and all(isinstance(x, dict) and "test" in x for x in v):
        return " | ".join(describe_row_rule(x) for x in v)
    if isinstance(v, list) and v and all(isinstance(x, dict) and "chars" in x for x in v):
        return " | ".join(describe_text_rule(x) for x in v)
    if isinstance(v, (dict, list)):
        return json.dumps(v, ensure_ascii=False) if v else "-"
    return str(v)


# ----------------------------------------------------------------------------------------------------------------------
# Row rules: account-level rules that delete a row, or change a value, before anything else happens.
#   A rule = (field, test, value, action).  Fields: any mapped field, or POLICY_SUFFIX (the text after the second hyphen of the policy number).
# ----------------------------------------------------------------------------------------------------------------------
SUFFIX_FIELD = "POLICY_SUFFIX"
SUFFIX_LABEL = "Policy suffix (after the 2nd hyphen, e.g. PD5)"
ROW_RULE_TESTS = {"eq": "equals", "ne": "does not equal", "contains": "contains", "not_contains": "does not contain", "starts": "starts with", "not_starts": "does not start with",
                  "ends": "ends with", "not_ends": "does not end with", "blank": "is blank", "notblank": "is not blank", "regex": "matches the pattern", "not_regex": "does not match the pattern",
                  "lt": "is less than (number)", "le": "is at most (number)", "gt": "is more than (number)", "ge": "is at least (number)"}
ROW_RULE_ACTIONS = {"delete": "Delete the row", "set": "Set the field to"}
_NO_VALUE_TESTS = {"blank", "notblank"}
_NUMERIC_TESTS = {"lt", "le", "gt", "ge"}
_RULE_SCOPE = {"Premium": ("premium",), "Building Value": ("tiv",), "Content Value": ("tiv",), "BI Value": ("tiv",), "Limit": ("tiv",), "ACCNTNUM": ("accounts",)}


def row_field_label(k):
    return SUFFIX_LABEL if k == SUFFIX_FIELD else (FIELD_BY_KEY[k][1] if k in FIELD_BY_KEY else str(k))


ROW_FIELD_OPTIONS = ["Policy | " + SUFFIX_LABEL] + [field_option(f[0]) for f in FIELDS]
ROW_FIELD_OPTION_TO_KEY = {"Policy | " + SUFFIX_LABEL: SUFFIX_FIELD, **{field_option(f[0]): f[0] for f in FIELDS}}
ROW_FIELD_KEY_TO_OPTION = {v: k for k, v in ROW_FIELD_OPTION_TO_KEY.items()}


def normalize_rule(r) -> dict:
    """Every rule has the same six text keys, so it compares, saves and replays the same way wherever it came from."""
    r = dict(r or {})
    t = lambda k: "" if r.get(k) is None else str(r.get(k)).strip()
    out = {"name": t("name"), "field": t("field"), "test": t("test"), "value": t("value"), "action": t("action") or "delete", "set_to": t("set_to")}
    if not out["name"]:
        base = f"{row_field_label(out['field'])} {ROW_RULE_TESTS.get(out['test'], out['test'])}" + ("" if out["test"] in _NO_VALUE_TESTS else f" {out['value']}")
        out["name"] = ("Delete rows where " if out["action"] == "delete" else f"Set to {out['set_to']} where ") + base
    return out


def describe_row_rule(r) -> str:
    r = normalize_rule(r)
    cond = f"{row_field_label(r['field'])} {ROW_RULE_TESTS.get(r['test'], r['test']).replace(' (number)', '')}" + ("" if r["test"] in _NO_VALUE_TESTS else f" '{r['value']}'")
    act = "the row is deleted" if r["action"] == "delete" else f"{row_field_label(r['field'])} is set to '{r['set_to']}'"
    return f"{r['name']}: where {cond}, {act}."


def validate_row_rules(rules) -> list:
    """Plain-English problems with a list of rules ([] = fine)."""
    out = []
    for i, r0 in enumerate(rules or [], 1):
        r = normalize_rule(r0)
        who = f"Rule {i} ({r['name']})"
        if r["field"] != SUFFIX_FIELD and r["field"] not in FIELD_BY_KEY:
            out.append(f"{who}: choose a field")
            continue
        if r["test"] not in ROW_RULE_TESTS:
            out.append(f"{who}: choose a test (When)")
            continue
        if r["action"] not in ROW_RULE_ACTIONS:
            out.append(f"{who}: choose Delete the row or Set the field to")
            continue
        if r["test"] not in _NO_VALUE_TESTS and r["value"] == "":
            out.append(f"{who}: the test needs a value")
        if r["test"] in _NUMERIC_TESTS and parse_num(r["value"]) != parse_num(r["value"]):
            out.append(f"{who}: '{r['value']}' is not a number")
        if r["test"] in ("regex", "not_regex"):
            try:
                re.compile(r["value"])
            except re.error as e:
                out.append(f"{who}: the pattern is not valid ({e})")
        if r["action"] == "set" and r["field"] == SUFFIX_FIELD:
            out.append(f"{who}: the policy suffix cannot be changed, only used to delete rows")
    return out


RULE_NONPD = normalize_rule({"name": "Remove non-PD policies", "field": SUFFIX_FIELD, "test": "not_starts", "value": "PD", "action": "delete"})
RULE_NEG_ZERO = normalize_rule({"name": "Negative premium set to 0", "field": "Premium", "test": "lt", "value": "0", "action": "set", "set_to": "0"})
RULE_NEG_DELETE = normalize_rule({"name": "Delete rows with a negative premium", "field": "Premium", "test": "lt", "value": "0", "action": "delete"})
RULE_NO_POLICY = normalize_rule({"name": "Delete rows with no policy number", "field": "ACCNTNUM", "test": "blank", "action": "delete"})
ROW_RULE_PRESETS = {"Delete rows whose policy suffix is not PD (physical damage)": RULE_NONPD, "Set a negative premium to 0": RULE_NEG_ZERO,
                    "Delete rows with a negative premium": RULE_NEG_DELETE, "Delete rows with no policy number": RULE_NO_POLICY}
_RULE_COLS = ["Rule name", "Field", "When", "Value", "Then", "Set to"]
_TEST_LABEL_TO_KEY = {v: k for k, v in ROW_RULE_TESTS.items()}
_ACTION_LABEL_TO_KEY = {v: k for k, v in ROW_RULE_ACTIONS.items()}


def row_rules_to_df(rules) -> "pd.DataFrame":
    rows = []
    for r0 in rules or []:
        r = normalize_rule(r0)
        rows.append({"Rule name": r["name"], "Field": ROW_FIELD_KEY_TO_OPTION.get(r["field"], ""), "When": ROW_RULE_TESTS.get(r["test"], ""), "Value": r["value"],
                     "Then": ROW_RULE_ACTIONS.get(r["action"], ""), "Set to": r["set_to"]})
    return pd.DataFrame(rows, columns=_RULE_COLS)


def row_rules_from_df(df) -> list:
    out = []
    for _, r in df.iterrows():
        cell = lambda k: "" if (k not in r.index or pd.isna(r[k])) else str(r[k]).strip()
        if not any(cell(k) for k in _RULE_COLS):
            continue
        out.append(normalize_rule({"name": cell("Rule name"), "field": ROW_FIELD_OPTION_TO_KEY.get(cell("Field"), ""), "test": _TEST_LABEL_TO_KEY.get(cell("When"), ""), "value": cell("Value"),
                                   "action": _ACTION_LABEL_TO_KEY.get(cell("Then"), "delete"), "set_to": cell("Set to")}))
    return out


def _row_rule_diff(a, b) -> list:
    na, nb = [normalize_rule(x) for x in (a or [])], [normalize_rule(x) for x in (b or [])]
    return [f"Row rule added: {describe_row_rule(x)}" for x in nb if x not in na] + [f"Row rule removed: {describe_row_rule(x)}" for x in na if x not in nb]


_CCY = {"$": "USD", "US$": "USD", "USD$": "USD", "US DOLLAR": "USD", "US DOLLARS": "USD", "DOLLAR": "USD", "DOLLARS": "USD", "£": "GBP", "POUND": "GBP", "POUNDS": "GBP", "STERLING": "GBP",
        "POUND STERLING": "GBP", "€": "EUR", "EURO": "EUR", "EUROS": "EUR", "C$": "CAD", "CA$": "CAD", "CDN": "CAD", "CDN$": "CAD", "CANADIAN DOLLAR": "CAD", "CANADIAN DOLLARS": "CAD",
        "A$": "AUD", "AU$": "AUD", "AUSTRALIAN DOLLAR": "AUD", "AUSTRALIAN DOLLARS": "AUD", "¥": "JPY", "YEN": "JPY", "CHF": "CHF", "SWISS FRANC": "CHF", "SWISS FRANCS": "CHF"}


def norm_currency(x: str) -> str:
    """'' for blank, an ISO-style 3-letter code, or '?text' when it cannot be understood."""
    s = re.sub(r"\s+", " ", str(x or "").strip()).upper()
    if not s:
        return ""
    if s in _CCY:
        return _CCY[s]
    return s if re.fullmatch(r"[A-Z]{3}", s) else "?" + str(x).strip()


# ----------------------------------------------------------------------------------------------------------------------
# Text cleaning: account-level rules for names and addresses.
#   Built from the Excel Cleansing Tool (AutoClean_AddressData, TransliterateAll, SpecialChars, check_InsuredName_SC, check_Insured_Name).
#   A rule = one row per field:  field | characters allowed | words removed | accents | maximum length | how to cut | case
#   Fields: LOCNAME, STREETNAME, CITY, COUNTY, ACCNTNAME.  The policy number and the location number are NEVER touched.
#   Steps always run in this order: accents > words > characters > spaces > length > case.
#   No rule = the field is processed exactly as before, so accounts without rules, and Rules files made before this version, give the same files.
# ----------------------------------------------------------------------------------------------------------------------
TEXT_FIELDS = {"LOCNAME": "Location name", "STREETNAME": "Street address", "CITY": "City", "COUNTY": "County", "ACCNTNAME": "Account / insured name"}
TEXT_RULE_FIELD_OF = {"LOCNAME": "Location Name description", "STREETNAME": "Street_Description", "CITY": "City_Description", "COUNTY": "County_Description", "ACCNTNAME": "ACCNTNAME"}
EXCEL_SPECIAL = "~`!@#$%^*()+=|\\}]{[:;\"'<>,/?.&"               # the Excel tool's list (Mod_Constants.SpecialChars), character for character

CHARS_CHOICES = {
    "none": "Leave the characters as they are",
    "commas": "Remove commas only",
    "excel": "As the Excel tool: remove " + EXCEL_SPECIAL,
    "alnum_hyphen": "Letters, numbers, spaces and hyphens only",
    "alnum": "Letters, numbers and spaces only",
}
CASE_CHOICES = {"none": "Leave as it is", "upper": "UPPER CASE", "title": "Title Case"}
CUT_CHOICES = {"word": "At the last whole word that fits", "char": "At the exact length"}
UNIT_WORDS = "Suite, Unit, Floor, Building, Bldg, Blgd"            # the Excel tool's words (its pattern misspells Bldg as BLGD, so both spellings are covered)
TEXT_STEPS = ("accents", "words", "chars", "spaces", "length", "case")
TEXT_STEP_LABEL = {"accents": "accents removed", "words": "words removed", "chars": "characters removed", "spaces": "spaces tidied", "length": "cut to the maximum length", "case": "case changed"}
_TX_FORCE_ACCENTS = {"excel", "alnum", "alnum_hyphen"}              # these modes need plain letters to work


def default_text_rule(field: str) -> dict:
    return {"field": field, "chars": "none", "words": "", "accents": False, "max_len": 0, "cut": "word", "case": "none"}


def _tx_words_list(x) -> list:
    items = x if isinstance(x, (list, tuple)) else re.split(r"[,;|\n]+", str(x or ""))
    out, seen = [], set()
    for w in items:
        w = re.sub(r"\s+", " ", str(w).strip())
        if w and w.lower() not in seen:
            seen.add(w.lower())
            out.append(w)
    return out


def normalize_text_rule(r) -> dict:
    """The one shape every rule has, wherever it came from (editor table, Rules file, preset)."""
    r = dict(r or {})
    try:
        ml = int(float(str(r.get("max_len") or 0).replace(",", "").strip() or 0))
    except ValueError:
        ml = -1
    acc = r.get("accents")
    if isinstance(acc, str):
        acc = acc.strip().lower() in ("1", "true", "yes", "y")
    return {"field": str(r.get("field") or "").strip().upper(), "chars": str(r.get("chars") or "none").strip(), "words": ", ".join(_tx_words_list(r.get("words"))),
            "accents": bool(acc), "max_len": ml, "cut": str(r.get("cut") or "word").strip(), "case": str(r.get("case") or "none").strip()}


def validate_text_rules(rules) -> list:
    """Plain-English problems with a list of text rules ([] = fine)."""
    out, seen = [], {}
    for i, r0 in enumerate(rules or [], 1):
        r = normalize_text_rule(r0)
        who = f"Text rule {i} ({TEXT_FIELDS.get(r['field'], r['field'] or 'no field')})"
        if r["field"] not in TEXT_FIELDS:
            out.append(f"{who}: choose a field")
            continue
        if r["field"] in seen:
            out.append(f"{who}: there is already a rule for {TEXT_FIELDS[r['field']]} (rule {seen[r['field']]}) - keep one rule per field")
        seen.setdefault(r["field"], i)
        if r["chars"] not in CHARS_CHOICES:
            out.append(f"{who}: choose which characters are allowed")
        if r["case"] not in CASE_CHOICES:
            out.append(f"{who}: choose a case")
        if r["cut"] not in CUT_CHOICES:
            out.append(f"{who}: choose how to shorten a long text")
        if r["max_len"] < 0:
            out.append(f"{who}: the maximum length must be a whole number, or 0 for no limit")
    return out


def describe_text_rule(r) -> str:
    r = normalize_text_rule(r)
    bits = []
    if r["accents"] or r["chars"] in _TX_FORCE_ACCENTS:
        bits.append("accented letters become plain letters")
    if r["words"]:
        bits.append("the words " + r["words"] + " are removed")
    bits.append({"none": "characters are left as they are", "commas": "commas are removed", "excel": "the Excel tool's special characters (" + EXCEL_SPECIAL + ") are removed",
                 "alnum_hyphen": "only letters, numbers, spaces and hyphens are kept", "alnum": "only letters, numbers and spaces are kept"}.get(r["chars"], "characters are left as they are"))
    bits.append("extra spaces are trimmed")
    if r["max_len"] > 0:
        bits.append(f"the text is cut to at most {r['max_len']} characters" + (" at a whole word" if r["cut"] == "word" else " at the exact length"))
    if r["case"] != "none":
        bits.append("written in " + CASE_CHOICES[r["case"]])
    return f"{TEXT_FIELDS.get(r['field'], r['field'])}: " + "; ".join(bits) + "."


_TX_TRANSLIT = {"ß": "ss", "æ": "ae", "Æ": "AE", "ø": "o", "Ø": "O", "œ": "oe", "Œ": "OE", "đ": "d", "Đ": "D", "ł": "l", "Ł": "L",
                "þ": "th", "Þ": "TH", "ð": "d", "Ð": "D", "ı": "i", "ñ": "n", "Ñ": "N"}                   # letters; accents themselves come off through NFKD
_TX_SMART = str.maketrans({"–": "-", "—": "-", "’": "'", "‘": "'", "“": '"', "”": '"'})                    # smart punctuation -> plain, before characters are removed
_TX_EXCEL_TABLE = {ord(c): None for c in EXCEL_SPECIAL}
_TX_DROP = re.compile(r"['`.]")                                      # apostrophes and full stops vanish: O'Brien -> OBrien, St. -> St
_TX_NOT_ALNUM = re.compile(r"[^A-Za-z0-9 ]")
_TX_NOT_ALNUM_HYPHEN = re.compile(r"[^A-Za-z0-9 \-]")
_TX_ZERO_WIDTH = re.compile(r"[\u200b-\u200d\u2060\ufeff]")           # invisible characters: removed, not turned into a space
_TX_SPACEY = re.compile(r"[\x00-\x20\x7f-\x9f\u00a0\u1680\u2000-\u200a\u2028\u2029\u202f\u205f\u3000]+")   # tabs, line breaks, other control characters and odd spaces -> one space
_TX_DIGIT_COMMA = re.compile(r"(?<=\d),(?=\d)")                      # 1,200 Main St: the comma of a number is just deleted
_TX_KEEP_UPPER = {"LLC", "INC", "LP", "LLP", "PLLC", "PC", "PO", "US", "USA", "NE", "NW", "SE", "SW", "II", "III", "IV", "DBA", "NA", "RV", "ATV", "BMW", "KIA", "GMC", "AAA"}
_TX_TOKEN = re.compile(r"[A-Za-z0-9']+")
_TX_ORDINAL = re.compile(r"(\d+)(ST|ND|RD|TH)$")


def tx_strip_accents(s: str) -> str:
    """Accented / special letters -> plain letters (Ñ -> N, é -> e, ß -> ss). Punctuation is not touched here."""
    s = "".join(_TX_TRANSLIT.get(c, c) for c in s)
    s = unicodedata.normalize("NFKD", s)
    return "".join(c for c in s if not unicodedata.combining(c))


def _tx_tidy(x: str) -> str:
    """Trim, and collapse every run of spaces, tabs, line breaks and odd space characters into one space (a line break becomes a space instead of gluing two words)."""
    return re.sub(r" {2,}", " ", _TX_SPACEY.sub(" ", _TX_ZERO_WIDTH.sub("", x)).strip())


def text_words_regex(words):
    """Whole-word, case-insensitive regular expression for a list / text of words and phrases. 'PO Box' also finds P.O. Box and P O BOX."""
    parts = []
    for w in _tx_words_list(words):
        if re.sub(r"[^a-z]", "", w.lower()) == "pobox":
            parts.append(r"P\s*\.?\s*O\s*\.?\s*BOX")
        else:
            parts.append(r"\s+".join(re.escape(t) for t in w.split()))
    return re.compile(r"\b(?:" + "|".join(parts) + r")\b", re.I) if parts else None


def _tx_title(s: str) -> str:
    def fn(m):
        t = m.group(0)
        u = t.upper()
        if u in _TX_KEEP_UPPER:
            return u
        o = _TX_ORDINAL.match(u)
        if o:
            return o.group(1) + o.group(2).lower()
        if t[0].isdigit():
            return u
        return t.capitalize()
    return _TX_TOKEN.sub(fn, s.lower())


class TextRule:
    """A rule ready to run. Build once, apply to every distinct value."""
    __slots__ = ("rule", "accents", "wrx", "chars", "max_len", "cut", "case")

    def __init__(self, rule):
        self.rule = normalize_text_rule(rule)
        r = self.rule
        self.accents = bool(r["accents"] or r["chars"] in _TX_FORCE_ACCENTS)
        self.wrx = text_words_regex(r["words"])
        self.chars, self.max_len, self.cut, self.case = r["chars"], r["max_len"], r["cut"], r["case"]

    def run(self, s: str):
        """-> (cleaned text, tuple of the step names that changed it)"""
        hit = []
        t = s
        if self.accents:
            n = tx_strip_accents(t)
            if n != t:
                hit.append("accents")
            t = n
        if self.wrx is not None:
            n = self.wrx.sub(" ", t)
            if n != t:
                hit.append("words")
            t = n
        if self.chars != "none":
            before = t
            if self.chars == "commas":
                n = _TX_DIGIT_COMMA.sub("", t).replace(",", " ")
            else:
                t2 = t.translate(_TX_SMART)
                if self.chars == "excel":
                    n = t2.translate(_TX_EXCEL_TABLE)
                else:
                    n = _TX_DROP.sub("", _TX_DIGIT_COMMA.sub("", t2)).replace("&", " and ")
                    n = (_TX_NOT_ALNUM_HYPHEN if self.chars == "alnum_hyphen" else _TX_NOT_ALNUM).sub(" ", _TX_ZERO_WIDTH.sub("", n))
            if n != before:
                hit.append("chars")
            t = n
        if _tx_tidy(s) != s:                                         # the spaces step is reported only when the ORIGINAL text needed tidying
            hit.append("spaces")
        t = _tx_tidy(t)
        if self.max_len > 0 and len(t) > self.max_len:
            head = t[:self.max_len]
            if self.cut == "word" and t[self.max_len] != " " and " " in head:
                head = head[:head.rfind(" ")]                        # back to the last whole word that fits (one very long word is cut hard)
            t = head.rstrip()
            hit.append("length")
        n = t.upper() if self.case == "upper" else (_tx_title(t) if self.case == "title" else t)
        if n != t:
            hit.append("case")
        return n, tuple(hit)


def clean_text_value(s, rule) -> str:
    """One value through one rule (blank stays blank)."""
    if s is None or (isinstance(s, float) and s != s):
        return ""
    return TextRule(rule).run(str(s))[0]


def clean_text_series(s: pd.Series, rule) -> tuple:
    """-> (cleaned series, report dict). Each distinct value is cleaned once, so 160,000 rows cost about the same as 20,000."""
    c = TextRule(rule)
    s = s.fillna("").astype(str)
    uniq = s.unique()
    res = {u: c.run(u) if u != "" else ("", ()) for u in uniq}
    out = s.map({u: v[0] for u, v in res.items()})
    counts = s.value_counts()
    by_step = {k: 0 for k in TEXT_STEPS}
    changed, examples = 0, []
    for u in uniq:
        if u == "":
            continue
        new, hit = res[u]
        if new != u:
            n = int(counts[u])
            changed += n
            for h in hit:
                by_step[h] += n
            if len(examples) < 8:
                examples.append([u, new])
    rep = {"field": c.rule["field"], "rows": int((s != "").sum()), "changed": int(changed), "by_step": {k: v for k, v in by_step.items() if v}, "examples": examples,
           "emptied": int(((s != "") & (out == "")).sum())}
    return out, rep


def text_report_sentence(rep: dict) -> str:
    """'City: 3 of 152 values changed (2 characters removed, 1 spaces tidied)'"""
    f = TEXT_FIELDS.get(rep["field"], rep["field"])
    if not rep["changed"]:
        return f"{f}: no value needed changing ({rep['rows']:,} checked)."
    bits = ", ".join(f"{n:,} {TEXT_STEP_LABEL[k]}" for k, n in rep["by_step"].items())
    return f"{f}: {rep['changed']:,} of {rep['rows']:,} values changed ({bits})."


# Quick-add presets: each says what to set on the listed fields. Adding one changes only those settings and leaves the rest of the rule alone.
TEXT_PRESETS = {
    "Letters, numbers and spaces only (names and addresses)": {f: {"chars": "alnum", "accents": True} for f in TEXT_FIELDS},
    "Remove commas (names and addresses)": {f: {"chars": "commas"} for f in TEXT_FIELDS},
    "As the Excel tool's address clean, keeping PO Box (location name, street, city, county)": {f: {"chars": "excel", "accents": True, "words": UNIT_WORDS} for f in ("LOCNAME", "STREETNAME", "CITY", "COUNTY")},
    "Remove Suite / Unit / Floor / Building from the street": {"STREETNAME": {"words": UNIT_WORDS}},
    "Remove the word County from county names": {"COUNTY": {"words": "County"}},
    "Location name at most 100 characters": {"LOCNAME": {"max_len": 100}},
    "Insured / account name at most 60 characters": {"ACCNTNAME": {"max_len": 60}},
}


def add_text_preset(rules, name: str) -> list:
    """Rules after adding a preset. Existing settings on the same field are kept unless the preset sets them; word lists are added together."""
    by, order = {}, []
    for r0 in rules or []:
        r = normalize_text_rule(r0)
        by[r["field"]] = r
        order.append(r["field"])
    for field, patch in TEXT_PRESETS[name].items():
        r = dict(by.get(field) or default_text_rule(field))
        for k, v in patch.items():
            if k == "words":
                r["words"] = ", ".join(_tx_words_list(_tx_words_list(r["words"]) + _tx_words_list(v)))
            else:
                r[k] = v
        if field not in by:
            order.append(field)
        by[field] = normalize_text_rule(r)
    return [by[f] for f in order]


def _text_rule_diff(a, b) -> list:
    na, nb = [normalize_text_rule(x) for x in (a or [])], [normalize_text_rule(x) for x in (b or [])]
    return [f"Text rule added: {describe_text_rule(x)}" for x in nb if x not in na] + [f"Text rule removed: {describe_text_rule(x)}" for x in na if x not in nb]


_TEXT_RULE_COLS = ["Field", "Characters", "Remove words", "Accents", "Max chars", "Cut at", "Case"]
_TX_FIELD_TO_KEY = {v: k for k, v in TEXT_FIELDS.items()}
_TX_CHARS_TO_KEY = {v: k for k, v in CHARS_CHOICES.items()}
_TX_CASE_TO_KEY = {v: k for k, v in CASE_CHOICES.items()}
_TX_CUT_TO_KEY = {v: k for k, v in CUT_CHOICES.items()}


def text_rules_to_df(rules) -> "pd.DataFrame":
    rows = []
    for r0 in rules or []:
        r = normalize_text_rule(r0)
        rows.append({"Field": TEXT_FIELDS.get(r["field"], ""), "Characters": CHARS_CHOICES.get(r["chars"], ""), "Remove words": r["words"], "Accents": bool(r["accents"]),
                     "Max chars": int(max(r["max_len"], 0)), "Cut at": CUT_CHOICES.get(r["cut"], ""), "Case": CASE_CHOICES.get(r["case"], "")})
    return pd.DataFrame(rows, columns=_TEXT_RULE_COLS)


def text_rules_from_df(df) -> list:
    out = []
    for _, r in df.iterrows():
        cell = lambda k: "" if (k not in r.index or pd.isna(r[k])) else str(r[k]).strip()
        if not any(cell(k) for k in ("Field", "Characters", "Remove words", "Max chars")):
            continue
        ml = cell("Max chars")
        out.append(normalize_text_rule({"field": _TX_FIELD_TO_KEY.get(cell("Field"), ""), "chars": _TX_CHARS_TO_KEY.get(cell("Characters"), "none"), "words": cell("Remove words"),
                                        "accents": (r["Accents"] if "Accents" in r.index and not pd.isna(r["Accents"]) else False), "max_len": ml if ml not in ("", "nan") else 0,
                                        "cut": _TX_CUT_TO_KEY.get(cell("Cut at"), "word"), "case": _TX_CASE_TO_KEY.get(cell("Case"), "none")}))
    return out


def not_alnum_space_mask(s: pd.Series) -> pd.Series:
    """True where the text holds a character other than a letter, number or space (the Excel tool's check_InsuredName_SC: Like "*[!A-Za-z0-9 ]*")."""
    return s.fillna("").astype(str).str.contains(r"[^A-Za-z0-9 ]", regex=True)


def too_long_mask(s: pd.Series, limit: int) -> pd.Series:
    """True where the text is longer than limit (the Excel tool's check_Insured_Name: Len > 60)."""
    return s.fillna("").astype(str).str.len() > int(limit)


# ----------------------------------------------------------------------------------------------------------------------
# Built-in account profiles.  A saved profile with the same name replaces the built-in until you press Reset.
# ----------------------------------------------------------------------------------------------------------------------
_DOL_COLS = [("Master Account ID", "-"), ("policyid", "-"), ("Policy", "ACCNTNUM"), ("Policy Eff Date", "Incep_Description"), ("Policy Exp Date", "Exp_Description"),
             ("Insured Name", "-"), ("Uw Ofc", "UwOfc"), ("Uw Ofc Name", "-"), ("Agt Group", "-"), ("Agt Group Name", "-"), ("Agt Id", "-"), ("Agt Name", "-"),
             ("Product Type", "-"), ("Location Num", "-"), ("Unit Num", "-"), ("Address1", "Street_Description"), ("Address2", "-"), ("City", "City_Description"),
             ("State", "State_Description"), ("Postal Code", "Postalcode_Original"), ("Coverage", "-"), ("Class Code", "-"), ("Class Code Desc", "-"), ("Limit", "Limit"),
             ("Deductible", "Deductible"), ("Deductible2", "-"), ("Deductible Type2", "-"), ("Flood Deductible", "-"), ("Earthquake Deductible", "-"),
             ("Wind Hail Deductible", "-"), ("Type Of Facility", "-"), ("Type Of Specified Cause Of Loss", "-"), ("Earthquake Exclusion", "Earthquake Exclusion"),
             ("Flood Exclusion", "Flood Exclusion"), ("Wind Hail Exclusion", "Wind Hail Exclusion"), ("Coverage Premium", "Premium")]
_APD_COLS = [("PolicyNbr", "ACCNTNUM"), ("Firm", "Firm"), ("PolicyEffectiveDate", "Incep_Description"), ("PolicyExpirationDate", "Exp_Description"), ("VIN", "Location Name description"),
             ("ModelYr", "Yearbuilt description"), ("zipcode", "Postalcode_Original"), ("InsAdr", "Street_Description"), ("InsCity", "City_Description"), ("InsSt", "State_Description"),
             ("State", "-"), ("county", "County_Description"), ("UwOfc", "UwOfc"), ("ProgName", "ProgName"), ("Compprem", "Premium")] + [(h, "-") for h in KNOWN_UNUSED_HEADERS]
_AUTO_COMMON = {"use_default_codes": True, "default_con": "44", "default_occ": "0", "cedant_name": "Amtrust", "year_format": "legacy", "strip_unit_words": False, "address_clean": "light",
                "export_format": "txt", "ss_ff": True, "acc_usertxt2_chars": 3,
                "lob_rule": {"field": "UwOfc", "values": ["10", "23"], "yes": "ComAuto_Programs", "no": "ComAuto"},
                "loc_constants": {"USERID2": "Amt_auto", "USERTXT1": "Auto", "USERTXT2": "Auto", "NUMSTORIES": "0", "FLOORAREA": "0"}}
# the raw bordereau (exposuredetail) column names, checked row by row against the 202606 workbook:
#   building = build1 + openlot1, contents = bpp1 + inlmar1, BI = businc1, premium = buildprem1 + bppprem1 + olotprem1 + bincprem1, stated TIV = section1
_AFF_RAW_COLS = [("build1", "Building Value"), ("openlot1", "Building Value"), ("bpp1", "Content Value"), ("inlmar1", "Content Value"), ("businc1", "BI Value"),
                 ("buildprem1", "Premium"), ("bppprem1", "Premium"), ("olotprem1", "Premium"), ("bincprem1", "Premium"), ("section1", "TIV_Description"), ("description", "ACCNTNAME"),
                 ("deductible", "-"), ("use", "-"), ("location", "-"), ("buildno1", "-"), ("loc1", "-"), ("olcnt1", "-"), ("form", "-"), ("protection", "-")]
_AFF_COLS = [("policynbr", "ACCNTNUM"), ("lob", "LOB"), ("effdate", "Incep_Description"), ("Clean address", "Street_Description"), ("city", "City_Description"), ("county", "County_Description"),
             ("state", "State_Description"), ("Clean Zip", "Postalcode_Original"), ("wind1", "Wind Hail Exclusion"), ("yearbuilt", "Yearbuilt description"),
             ("construction", "Construction Description"), ("WS Y/N", "-"), ("WS Ded", "Wind Deductible"), ("ded1", "Deductible"), ("buildcnt1", "No of Buildings description"),
             ("TIV", "TIV_Description"), ("Sum of BuildingValue", "Building Value"), ("Sum of ContentsValue", "Content Value"), ("Sum of TimeElementValue", "BI Value"),
             ("Sum of Prem", "Premium"), ("RecordID", "-"), ("LocationID", "-"), ("Year", "-"), ("BLDGSCHEME", "-"), ("BLDGCLASS", "-"), ("OCCSCHEME", "-"), ("OCCTYPE", "-"),
             ("effdate_USA", "-"), ("Expdate_USA", "-"), ("DESIGNCODE", "-"), ("EQSLINS", "-"),
             ("EQCV1VAL", "-"), ("EQCV2VAL", "-"), ("EQCV3VAL", "-"), ("EQSITEDED", "-"), ("WS/TO_CV1VAL", "-"), ("WS_TO_CV2VAL", "-"), ("WS_TO_CV3VAL", "-"), ("WS_TO_SITEDED", "-"),
             ("FLCV1VAL", "-"), ("FLCV2VAL", "-"), ("FLV3VAL", "-"), ("FLSITEDED", "-"), ("EQ_POLICYTYPE", "-"), ("WS_POLICYTYPE", "-"), ("SC_POLICYTYPE", "-"), ("FL_POLICYTYPE", "-"),
             ("FR_POLICYTYPE", "-"),
             ("address", "Street_Description"), ("zip", "Postalcode_Original")]            # the last two are the raw bordereau names
_AFF_COLS = _AFF_COLS + _AFF_RAW_COLS
_DOL_COLS = [(h, ("ACCNTNAME" if h == "Insured Name" else f)) for h, f in _DOL_COLS]
_AVANT_COLS = [("Customer Number", "-"), ("Policy Number", "ACCNTNUM"), ("Effective Date", "Incep_Description"), ("Expiration Date", "Exp_Description"), ("Unit Number", "-"),
               ("Active Date", "-"), ("Inactive Date", "-"), ("VIN", "Location Name description"), ("Year", "Yearbuilt description"), ("Make", "-"), ("Value", "Building Value"),
               ("Address", "Street_Description"), ("City", "City_Description"), ("St", "State_Description"), ("Zip", "Postalcode_Original"), ("Premium", "Premium"), ("RecordID", "-"),
               ("Suffix", "-"), ("Deductible", "-"), ("LOB", "-"), ("CEDANT", "-"), ("USERDEF1", "-"), ("USERDEF2", "-"), ("USERDEF3", "-"), ("USERTXT2", "-"),
               ("POLICYTYPE_1", "-"), ("POLICYTYPE_2", "-"), ("POLICYTYPE_3", "-"), ("POLICYTYPE_4", "-"), ("POLICYTYPE_5", "-")]
BUILTIN_PROFILES = {
    "General": {"description": "Everything comes from the SOV. Construction and occupancy are matched to RMS codes and reviewed. The starting point for any new account.",
                "lob": "", "settings": {}, "columns": []},
    "APD": {"description": "Auto Physical Damage (Commercial Auto). Every vehicle is a location: fixed value 25,000, deductible 750, construction 44 / occupancy 0, year = model year, "
                           "LOCNUM runs across the file, LOCNAME = number_VIN, LOB ComAuto (ComAuto_Programs for offices 10 and 23), USERID1 = Firm_Office_Program, SS and FF copies "
                           "(DESIGNCODE 1 on the main rows where the account has wind and flood, 0 on the copies). Tab-delimited locexp_ / accexp_ files. Verified against your APD exports.",
            "lob": "ComAuto", "columns": _APD_COLS,
            "settings": {**_AUTO_COMMON, "value_mode": "fixed", "fixed_value": 25000.0, "ded_mode": "fixed", "ded_fixed": 750.0, "locnum_mode": "global", "locname_mode": "prefix",
                         "export_layout": "apd", "file_loc": "locexp_{base}.{ext}", "file_acc": "accexp_{base}.{ext}", "designcode_mode": "wind_flood_policy", "ss_scope": "flood_policies",
                         "loc_constants": {**_AUTO_COMMON["loc_constants"], "EQSLINS": "1"}}},
    "DOL": {"description": "Dealers Open Lots (garage / dealer physical damage). One location per lot, value = the SOV limit in every peril, deductible = the last number of 'x/y', "
                           "cover from the Y/N exclusion columns, construction 44 / occupancy 0, location number = 1, 2, 3 across the file, location and account name = the insured name, "
                           "USERID1 = office_product_agent, dates dd/mm/yyyy (UK), DESIGNCODE 1 on the main rows of accounts with wind and flood and 0 on the copies, SS copies for policies with flood cover, FF copies for all.",
            "lob": "ComAuto_Programs", "columns": _DOL_COLS,
            "settings": {**_AUTO_COMMON, "limit_as_building": True, "ded_mode": "column", "locnum_mode": "global", "locname_mode": "insured", "designcode_mode": "wind_flood_policy",
                         "uncovered_zeros": True, "premium_abs": True, "acc_name_mode": "insured", "ss_scope": "flood_policies", "export_layout": "dol",
                         "acc_constants": {"USERDEF2": "AUI", "USERTXT1": "ASP_OpenLots"}, "skip_checks": ["Q35"],
                         "loc_constants": {**_AUTO_COMMON["loc_constants"]},
                         "userid1_parts": [{"col": "Uw Ofc"}, {"col": "Product Type"}, {"col": "Agt Group Name", "first_word": True}],
                         "date_out": "%d/%m/%Y", "file_loc": "LOC_{name}_FINAL.{ext}", "file_acc": "ACC_{name}_FINAL.{ext}"}},
    "Affordable Homes": {"description": "Affordable Homes (property programs). Built from your 202603 workbook and final files: values are building / contents / time element, earthquake and flood only for IM policies, "
                                        "wind and tornado where the wind column says included, fire always; construction text gives the RMS class (Frame 1, Masonry 2, mobile home and N/A 5A) and the occupancy; "
                                        "location number AUI + sequence; expiry = inception + 365 days; dd/mm/yyyy dates; 143-column LOC and 31-column ACC layouts. "
                                        "Maps both the cleaned 'Source Data and Calcs' tab and the raw bordereau (premium is the four premium columns added, a % in the wind column is the windstorm deductible).",
                         "lob": "Property_Programs", "columns": _AFF_COLS,
                         "settings": {"use_default_codes": False, "limit_as_building": False, "ded_mode": "column", "locnum_mode": "global",
                                      "locnum_prefix": "AUI", "locname_mode": "locnum", "acc_name_mode": "policy", "address_clean": "light", "strip_unit_words": False,
                                      "year_format": "legacy", "unknown_year_offset": 3, "exp_default_days": 365, "bldgs_min": 0, "date_out": "%d/%m/%Y",
                                      "lob_perils": {"EQ": ["IM"], "FL": ["IM"]}, "excl_tokens": ["WIND EXCL."], "occ_from_con": True, "eqslins_mode": "occ_residential",
                                      "loc_text_copy": {"USERTXT1": "Construction Description"}, "ss_ff": True, "ss_scope": "flood_policies", "designcode_mode": "wind_flood_policy",
                                      "export_format": "txt", "export_layout": "aff", "file_loc": "loc_{base}_FINAL.{ext}", "file_acc": "acc_{base}_FINAL.{ext}", "skip_checks": ["Q29", "Q35"], "wind_pct_ded": True,
                                      "acc_usertxt1_lob": True, "cedant_name": "", "premium_basis": "sum", "combined_ded": "", "cv_extras": True, "acc_usertxt2_chars": 3,
                                      "loc_constants": {"USERID1": "10_RVIC_Affordable", "USERID2": "AMT_monoProp", "NUMSTORIES": "0", "FLOORAREA": "0"},
                                      "acc_constants": {"USERDEF1": "Property_Programs", "USERDEF2": "AUI", "USERDEF4": "Affordable", "LOBNAME": "Property_Programs"}},
                         "codes": {"con": {"n a": {"c": "5A", "d": "N/A"}, "frame": {"c": "1", "d": "Frame"}, "masonry": {"c": "2", "d": "Masonry"}, "mobilehome": {"c": "5A", "d": "MobileHome"},
                                           "other": {"c": "5A", "d": "Other"}, "joint masonry": {"c": "2", "d": "Joint Masonry"}},
                                   "occ": {"n a": {"c": "1", "d": "N/A"}, "frame": {"c": "6", "d": "Frame"}, "masonry": {"c": "6", "d": "Masonry"}, "mobilehome": {"c": "1", "d": "MobileHome"},
                                           "other": {"c": "1", "d": "Other"}, "joint masonry": {"c": "6", "d": "Joint Masonry"}}, "sec": {}}},
    "Avant": {"description": "Avant (Commercial Auto, PD policies). Built from your 202512 workbook and final files: every vehicle is a location, value = the SOV value (25,000 where zero or '-'), deductible looked up from the policy suffix "
                             "(PD1 1,000, PD2 2,500, PD5 5,000, PDX 10,000, -NY 1,000), all five perils, construction 45 / occupancy 0, year = model year (01/01/yyyy), location number = record number, "
                             "location name = VIN (policy + number where the VIN has *), account name = the first location's name, ACC policy number cut to 17 characters, dd/mm/yyyy dates, "
                             "every currency column filled, ZIP codes cut to 5 digits, non-PD policies removed (policy suffix not starting PD), site limit = value, SS and FF copies for every policy (all have flood). 87-column LOC and 28-column ACC layouts.",
              "lob": "ComAuto_Programs", "columns": _AVANT_COLS,
              "settings": {"use_default_codes": True, "default_con": "45", "default_occ": "0", "value_zero_default": 25000.0, "limit_as_building": False, "ded_mode": "column",
                           "ded_suffix_table": {"PD1": 1000, "PD2": 2500, "PD5": 5000, "PDX": 10000, "PD1-NY": 1000, "PD-NY": 1000, "PD2-NY": 1000, "NT": 1000, "EX": 1000, "MI": 1000, "NT-NY": 1000, "EX-NY": 1000},
                           "locnum_mode": "global", "locname_mode": "sov", "locname_star_fallback": True, "acc_name_mode": "first_locname", "city_digit_blank": True,
                           "address_clean": "light", "strip_unit_words": False, "year_format": "legacy", "date_out": "%d/%m/%Y", "sitelim_mode": "tiv", "omit_cv23": True,
                           "row_rules": [RULE_NONPD], "loc_blank_cols": ["NUMBLDGS", "NUMSTORIES", "FLOORAREA"], "policynum_chars": 17, "copies_sitelim_zero": True, "acc_usertxt2_chars": 3, "blanket_limit": "",
                           "cedant_name": "Amtrust", "premium_basis": "sum", "designcode_mode": "wind_flood_policy", "ss_ff": True, "ss_scope": "flood_policies", "export_layout": "avant",
                           "export_format": "csv", "file_loc": "locexp_{base}.{ext}", "file_acc": "accexp_{base}.{ext}", "skip_checks": ["Q35"],
                           "loc_constants": {"USERID1": "AUI_10_Avant", "USERID2": "AMT_Auto", "USERTXT1": "Auto", "USERTXT2": "Auto"},
                           "acc_constants": {"USERDEF1": "ComAuto_Programs", "USERDEF2": "AUI", "USERTXT1": "Avant", "LOBNAME": "ComAuto_Programs"}}},
}


# What changed in a built-in account since the app last shipped it. A SAVED copy of the account is never changed silently: the Rules page offers these once, with a button.
BUILTIN_UPDATES = {"Avant": {"rev": "2.7.0", "settings": {"zip5": True, "loc_currency_blank": False, "row_rules": [RULE_NONPD]},
                             "text": "ZIP codes cut to 5 digits (77521-2291 becomes 77521), every currency column filled, and a row rule that removes policies whose suffix is not PD (physical damage).",
                             "note": "Built-in Avant rules updated in 2.7.0"},
                   "DOL": {"rev": "2.7.1", "settings": {"date_out": "%d/%m/%Y"},
                           "text": "Dates in the LOC and ACC are written dd/mm/yyyy (UK) instead of mm/dd/yyyy.",
                           "note": "Built-in DOL rules updated in 2.7.1: UK dates"},
                   "Affordable Homes": {"rev": "2.9.0", "settings": {"wind_pct_ded": True}, "columns": _AFF_RAW_COLS,
                                        "text": "The raw bordereau columns are mapped (premium = buildprem1 + bppprem1 + olotprem1 + bincprem1, building = build1 + openlot1, contents = bpp1 + inlmar1, BI = businc1, the all-zero deductible column is ignored), "
                                                "and a % in the wind column (5%) is the windstorm deductible. Columns you have already mapped are never changed.",
                                        "note": "Built-in Affordable Homes rules updated in 2.9.0: raw bordereau columns, premium from four columns, wind % deductible"}}


def new_profile(name: str, spec: dict | None = None, builtin: bool = False) -> dict:
    spec = spec or {}
    cols = {}
    for h, f in spec.get("columns", []) if isinstance(spec.get("columns"), list) else []:
        cols[canon_key(h)] = {"o": h, "f": f}
    if isinstance(spec.get("columns"), dict):
        cols = copy.deepcopy(spec["columns"])
    return {"name": name, "description": spec.get("description", ""), "lob": spec.get("lob", ""), "version": int(spec.get("version", 1)), "columns": cols,
            "settings": copy.deepcopy(spec.get("settings", {})), "codes": copy.deepcopy(spec.get("codes", {"con": {}, "occ": {}, "sec": {}})),
            "history": copy.deepcopy(spec.get("history", [])) or [{"v": 1, "on": _now() if not builtin else "built-in", "by": "app" if builtin else _who(),
                                                                    "note": "Built-in starting point" if builtin else "Created", "summary": []}],
            "by": spec.get("by", "app" if builtin else _who()), "on": spec.get("on", "built-in" if builtin else _now()), "builtin": builtin}


def apply_profile_settings(S: dict, profile: dict | None) -> dict:
    """Reset every profile-controlled setting to its default, then lay the profile on top. Per-account working choices are kept."""
    for k in PROFILE_KEYS:
        S[k] = copy.deepcopy(DEFAULTS[k])
    for k, v in ((profile or {}).get("settings") or {}).items():
        if k in PROFILE_KEYS:
            S[k] = copy.deepcopy(v)
    S["profile"] = (profile or {}).get("name", "General")
    return S


def profile_effective_settings(profile: dict) -> dict:
    s = {k: copy.deepcopy(DEFAULTS[k]) for k in PROFILE_KEYS}
    for k, v in (profile.get("settings") or {}).items():
        if k in s:
            s[k] = copy.deepcopy(v)
    return s


def profile_overrides(profile: dict | None) -> dict:
    """Code choices stored in a profile -> the overrides dict used by build()."""
    c = (profile or {}).get("codes") or {}
    return {"con": {k: v["c"] for k, v in (c.get("con") or {}).items()}, "occ": {k: v["c"] for k, v in (c.get("occ") or {}).items()},
            "sec": {col: dict(d) for col, d in (c.get("sec") or {}).items()}}


def merge_overrides(base: dict, extra: dict) -> dict:
    out = {"con": dict(base.get("con", {})), "occ": dict(base.get("occ", {})), "sec": {k: dict(v) for k, v in base.get("sec", {}).items()}}
    out["con"].update(extra.get("con", {}))
    out["occ"].update(extra.get("occ", {}))
    for k, v in extra.get("sec", {}).items():
        out["sec"].setdefault(k, {}).update(v)
    return out


def us_zip5(x) -> str:
    """US ZIP -> 5 digits: 77521-2291, 775212291, 77521 2291 and a stray 77521- all become 77521; 2108 becomes 02108; a lone hyphen is blank. Anything else comes back unchanged (without spaces)."""
    d = re.sub(r"\s", "", str(x if x is not None else ""))
    t = d.strip("-.,;:/")
    if not t:
        return ""
    if re.fullmatch(r"\d{9}", t):
        return t[:5]
    m = re.fullmatch(r"(\d{5})-?\d{4}", t)
    if m:
        return m.group(1)
    if re.fullmatch(r"\d{5}", t):
        return t
    if re.fullmatch(r"\d{1,4}", t):
        return t.zfill(5)
    return d


def detect_profile(columns, profiles: dict):
    """Which account does this SOV look like? -> (name, score): the share of the account's FIELDS that the SOV has a column for (an account may know several header names for one field)."""
    have = {canon_key(c) for c in columns}
    best, score = "General", 0.0
    for name, p in profiles.items():
        by_field = {}
        for k, e in p.get("columns", {}).items():
            if e.get("f") not in ("-", "", None):
                by_field.setdefault(e["f"], []).append(k)
        if len(by_field) < 4:
            continue
        sc = sum(1 for ks in by_field.values() if any(k in have for k in ks)) / len(by_field)
        if sc > score:
            best, score = name, sc
    return (best, score) if score >= 0.6 else ("General", score)


def session_diff(profile: dict, mapping: dict, S: dict, ov: dict) -> dict:
    """What would change if the current session were saved into the profile? -> {'columns': [...], 'settings': [...], 'codes': [...], 'new_unused': n}"""
    out = {"columns": [], "settings": [], "codes": [], "new_unused": 0}
    for c, f in mapping.items():
        cur = f or "-"
        e = profile.get("columns", {}).get(canon_key(c))
        if e is None:
            if cur == "-":
                out["new_unused"] += 1
            else:
                out["columns"].append(f"'{c}' now maps to {FIELD_BY_KEY[cur][1]}")
        elif (e.get("f") or "-") != cur:
            out["columns"].append(f"'{c}': {FIELD_BY_KEY[e['f']][1] if e.get('f') in FIELD_BY_KEY else 'not used'} -> {FIELD_BY_KEY[cur][1] if cur in FIELD_BY_KEY else 'not used'}")
    eff = profile_effective_settings(profile)
    for k in PROFILE_KEYS:
        if k in S and S[k] != eff[k]:
            out["settings"].append(f"{SETTING_INFO.get(k, (k,))[0]}: {fmt_value(eff[k])} -> {fmt_value(S[k])}")
    for kind, lab in (("con", "construction"), ("occ", "occupancy")):
        for nd, code in (ov.get(kind) or {}).items():
            out["codes"].append(f"{lab} '{nd}' -> {code}")
    for col, d in (ov.get("sec") or {}).items():
        for desc, code in d.items():
            out["codes"].append(f"{col} '{desc}' -> {code}")
    return out


def diff_count(d: dict) -> int:
    return len(d["columns"]) + len(d["settings"]) + len(d["codes"]) + (1 if d["new_unused"] else 0)


# ----------------------------------------------------------------------------------------------------------------------
# Text helpers
# ----------------------------------------------------------------------------------------------------------------------
BLANK_TOKENS = {"", "null", "none", "nan", "nat", "#n/a", "<na>"}
SPECIAL_REMOVE = "~`!@#$%^*()+=|\\}]{[:;\"'<>,?."
_SPECIAL_TABLE = {ord(c): None for c in SPECIAL_REMOVE}
_SPECIAL_TABLE[ord("/")] = " "
_SPECIAL_TABLE[ord("&")] = " and "
_TRANSLIT = {"ß": "ss", "æ": "ae", "Æ": "AE", "ø": "o", "Ø": "O", "œ": "oe", "Œ": "OE", "đ": "d", "Đ": "D", "ł": "l", "Ł": "L",
             "þ": "th", "Þ": "TH", "ð": "d", "Ð": "D", "ı": "i", "ñ": "n", "Ñ": "N", "–": "-", "—": "-", "’": "'", "‘": "'",
             "“": '"', "”": '"', "\u00a0": " "}
_UNIT_WORDS = re.compile(r"\b(SUITE|UNIT|FLOOR|BUILDING|BLDG|BLGD)\b", re.I)
_PO_BOX = re.compile(r"\bP\s*\.?\s*O\s*\.?\s*BOX\b", re.I)
_WS = re.compile(r"\s+")
_YEAR = re.compile(r"(19|20)\d{2}")


def strip_accents(s: str) -> str:
    s = "".join(_TRANSLIT.get(c, c) for c in s)
    s = unicodedata.normalize("NFKD", s)
    return "".join(c for c in s if not unicodedata.combining(c))


def cell_str(v) -> str:
    """Anything a spreadsheet cell can hold -> clean string ('' for blank / NULL)."""
    if v is None:
        return ""
    if isinstance(v, float):
        if v != v:
            return ""
        if v.is_integer() and abs(v) < 1e15:
            return str(int(v))
        return repr(v)
    if isinstance(v, (pd.Timestamp, dt.datetime)):
        return v.strftime("%Y-%m-%d") if (v.hour, v.minute, v.second) == (0, 0, 0) else v.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(v, dt.date):
        return v.strftime("%Y-%m-%d")
    s = str(v).replace("\u00a0", " ").strip()
    if s.lower() in BLANK_TOKENS:
        return ""
    return s


def clean_text(s: str, strip_units: bool = False) -> str:
    if not s:
        return ""
    s = strip_accents(s)
    s = "".join(ch for ch in s if ch.isprintable())
    if strip_units:
        s = _UNIT_WORDS.sub(" ", s)
    s = s.translate(_SPECIAL_TABLE)
    return _WS.sub(" ", s).strip()


def clean_header(h: str) -> str:
    h = strip_accents(str(h)).replace("\n", " ")
    h = "".join(ch for ch in h if ch.isprintable())
    for c in SPECIAL_REMOVE + "&/":
        h = h.replace(c, "")
    return _WS.sub(" ", h).strip()


def canon_key(h: str) -> str:
    """Header key that ignores case, spaces and punctuation."""
    return re.sub(r"[^a-z0-9]+", "", strip_accents(str(h)).lower())


def uniq_map(series: pd.Series, fn) -> pd.Series:
    """Apply fn once per distinct value (fast on big, repetitive columns)."""
    d = {x: fn(x) for x in series.unique()}
    return series.map(d)


def first_nonblank(cols: list) -> pd.Series:
    if not cols:
        return None
    out = cols[0].copy()
    for c in cols[1:]:
        out = out.where(out != "", c)
    return out


# ----------------------------------------------------------------------------------------------------------------------
# Embedded seed (reference lookups from the Repository workbook) - see bottom of file
# ----------------------------------------------------------------------------------------------------------------------
_SEED_CACHE = {}


def seed():
    if not _SEED_CACHE:
        _SEED_CACHE.update(json.loads(zlib.decompress(base64.b64decode(_SEED_B64.replace("\n", "")))))
        _SEED_CACHE["abbrev_d"] = {a: b for a, b in _SEED_CACHE["abbrev"]}
        _SEED_CACHE["country_name"] = {strip_accents(n).lower(): c for n, c in _SEED_CACHE["countries"]}
        for k_, v_ in (("usa", "US"), ("u s a", "US"), ("united states of america", "US"), ("uk", "GB"), ("great britain", "GB"), ("england", "GB")):
            _SEED_CACHE["country_name"][k_] = v_
        _SEED_CACHE["country_iso"] = {c.upper() for _, c in _SEED_CACHE["countries"]}
        _SEED_CACHE["state_name"] = {n.lower(): c for n, c in _SEED_CACHE["states"]}
        _SEED_CACHE["state_name"]["district of columbia"] = "DC"
        _SEED_CACHE["state_name"]["washington dc"] = "DC"
        _SEED_CACHE["state_code"] = {c.upper() for _, c in _SEED_CACHE["states"]}
        _SEED_CACHE["state_label"] = {c.upper(): n for n, c in _SEED_CACHE["states"]}
    return _SEED_CACHE


def norm_desc(s: str) -> str:
    """Normalised form of a free-text description used as the lookup key."""
    s = strip_accents(str(s)).lower().replace("w/o", " without ").replace("w/", " with ")
    s = re.sub(r"[^a-z0-9]+", " ", s)
    ab = seed()["abbrev_d"]
    toks = []
    for t in s.split():
        toks.extend(ab.get(t, t).split())
    return " ".join(toks)


# ----------------------------------------------------------------------------------------------------------------------
# Library: everything the app learns, stored as JSON with atomic, verified writes
# ----------------------------------------------------------------------------------------------------------------------
def _who():
    for k in ("USERNAME", "USER", "LOGNAME"):
        if os.environ.get(k):
            return os.environ[k]
    return "user"


def _now():
    return dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")


SECTIONS = ("col_map", "con", "occ", "sec", "geo", "prefs", "profiles", "history")
HISTORY_MAX = 500


NEW_KEYS_270 = ("row_rules",)
NEW_KEYS_280 = ("text_rules",)
NEW_KEYS_290 = ("wind_pct_ded",)


class Library:
    VERSION = 7
    FUZZY_HEADER = 0.9

    def __init__(self, folder: str | None = None):
        self.dir, self.persistent, self.note = self._pick_dir(folder)
        self.file = self.dir / "library.json"
        self.rev = 0
        self._canon = None
        self.d = self._load()

    # -- storage ---------------------------------------------------------------------------------------------------
    @staticmethod
    def _writable(p: Path) -> bool:
        try:
            p.mkdir(parents=True, exist_ok=True)
            t = p / ".w"
            t.write_text("ok")
            t.unlink()
            return True
        except Exception:
            return False

    def _pick_dir(self, folder):
        cands = []
        if folder:
            cands.append((Path(folder), True, "Using the folder you chose."))
        if os.environ.get("STORE_DIR"):
            cands.append((Path(os.environ["STORE_DIR"]), True, "STORE_DIR"))
        cands.append((Path.home() / ".rms_cleansing", True, "Home folder"))
        cands.append((Path.cwd() / ".rms_store", True, "App folder"))
        for p, persistent, note in cands:
            if self._writable(p):
                sp = str(p).replace("\\", "/")
                tmp_home = (sp.startswith(tempfile.gettempdir().replace("\\", "/")) or sp.startswith("/tmp") or sp.startswith("/opt/rstudio-connect/mnt/app"))
                if tmp_home and note != "STORE_DIR":
                    return p, False, ("This folder sits inside the app or a temporary area and is wiped when the app restarts or is "
                                      "redeployed. Set STORE_DIR to a permanent folder.")
                return p, persistent, note
        p = Path(tempfile.gettempdir()) / "rms_cleansing"
        p.mkdir(parents=True, exist_ok=True)
        return p, False, "Temporary folder - library will not survive a restart. Use Backup on the Library page."

    def _fresh(self):
        s = seed()
        on = "seed"
        d = {"v": self.VERSION, "created": _now(), "col_map": {}, "con": {}, "occ": {}, "sec": {}, "geo": {}, "prefs": {}, "profiles": {}, "history": {}}
        for orig, tpl in s["col_map"]:
            k = to_field_key(tpl)
            if k:
                d["col_map"][canon_key(orig)] = {"f": k, "o": orig, "by": on, "on": on}
        for h in KNOWN_UNUSED_HEADERS:
            d["col_map"].setdefault(canon_key(h), {"f": "-", "o": h, "by": on, "on": on})
        for desc, code in s["con_map"]:
            d["con"][norm_desc(desc)] = {"c": code, "d": desc, "by": on, "on": on}
        for desc, code in s["occ_map"]:
            d["occ"][norm_desc(desc)] = {"c": code, "d": desc, "by": on, "on": on}
        for mod, desc, code in s["sec_map"]:
            d["sec"][f"{mod}|{desc.upper()}"] = {"m": mod, "d": desc, "c": code, "by": on, "on": on}
        return d

    def _load(self):
        d = None
        for f in (self.file, self.dir / "library.bak.json"):
            try:
                if f.exists():
                    d = json.loads(f.read_text(encoding="utf-8"))
                    if isinstance(d, dict) and "col_map" in d:
                        break
                    d = None
            except Exception:
                d = None
        if d is None:
            d = self._fresh()
            self.d = d
            self.save(merge=False)
        return self._upgrade(d)

    @staticmethod
    def _upgrade(d):
        for k in SECTIONS + ("presets",):
            d.setdefault(k, {})
        if d.get("v", 1) < 2:           # v1 keyed headers by clean_header().lower() - re-key by canon_key
            d["col_map"] = {canon_key(e.get("o", k)): e for k, e in d["col_map"].items()}
        for name, v in list(d.get("presets", {}).items()):          # v2.1 presets -> account profiles
            if name not in d["profiles"]:
                d["profiles"][name] = new_profile(name, {"settings": v.get("settings", {}), "description": "Converted from a saved preset."})
                d["profiles"][name].update({"by": v.get("by", "user"), "on": v.get("on", _now())})
        d["presets"] = {}
        for p_ in d.get("profiles", {}).values():          # v2.3 -> v2.4 setting changes
            st_ = p_.get("settings") or {}
            if st_.pop("ss_designcode", None) is not None:
                st_.setdefault("copies_designcode", "0")
            if st_.get("designcode_mode") == "flood_policy":
                st_["designcode_mode"] = "wind_flood_policy"
        for p_ in d.get("profiles", {}).values():          # v2.4 -> v2.5: file name patterns take their extension from the chosen file format
            st_ = p_.get("settings") or {}
            for k_ in ("file_loc", "file_acc"):
                if isinstance(st_.get(k_), str):
                    st_[k_] = re.sub(r"\.(txt|csv)$", ".{ext}", st_[k_], flags=re.I)
        if d.get("v", 1) < 4:                              # repair, once: 2.4 and 2.5 rewrote 'flood policies' as 'wind and flood policies' in saved accounts every time the app started
            for nm_, p_ in d.get("profiles", {}).items():
                spec_ = BUILTIN_PROFILES.get(nm_)
                st_ = p_.get("settings") or {}
                if spec_ and st_.get("ss_scope") == "wind_flood_policies" and (spec_.get("settings") or {}).get("ss_scope") == "flood_policies":
                    st_["ss_scope"] = "flood_policies"
                    p_.setdefault("history", []).append({"v": p_.get("version", 1), "on": _now(), "by": "app", "note": "Repaired on upgrade to 2.6.0: storm-surge copies put back to 'policies with flood cover'. "
                                                         "An upgrade rule in 2.4 / 2.5 had changed it every time the app started. Change it back on the Rules page if you chose it on purpose.", "summary": []})
        for p_ in d.get("profiles", {}).values():          # v2.6: every saved account knows which content is its current version, and stores every assumption explicitly
            Library.ensure_frozen(p_)
        if d.get("v", 1) < 7:                              # v2.7 / v2.8 added assumptions: a saved account with no unsaved changes must not look changed because of them
            new_keys = (NEW_KEYS_270 + NEW_KEYS_280 + NEW_KEYS_290) if d.get("v", 1) < 5 else ((NEW_KEYS_280 + NEW_KEYS_290) if d.get("v", 1) < 6 else NEW_KEYS_290)
            for p_ in d.get("profiles", {}).values():
                if p_.get("frozen_hash") is None:
                    continue
                c_ = rules_content(p_)
                old_c = copy.deepcopy(c_)
                for k_ in new_keys:
                    old_c["settings"].pop(k_, None)
                if rules_hash(old_c) == p_["frozen_hash"]:
                    p_["frozen_hash"] = rules_hash(c_)
                    snap_ = (p_.get("snapshots") or {}).get(str(p_.get("version", 1)))
                    if snap_:
                        snap_["content"], snap_["hash"] = c_, p_["frozen_hash"]
        d["v"] = Library.VERSION
        for h in KNOWN_UNUSED_HEADERS:  # libraries created earlier gain the known Auto headers without touching your own entries
            d["col_map"].setdefault(canon_key(h), {"f": "-", "o": h, "by": "seed", "on": "seed"})
        return d

    def _merge_from_disk(self):
        """Pick up entries another session saved since we loaded (never overwrites ours)."""
        try:
            if self.file.exists():
                disk = json.loads(self.file.read_text(encoding="utf-8"))
                if disk.get("v", 1) < 2:
                    return
                for sec in SECTIONS:
                    mine = self.d.setdefault(sec, {})
                    for k, v in disk.get(sec, {}).items():
                        mine.setdefault(k, v)
        except Exception:
            pass

    def save(self, merge: bool = True, bump: bool = True) -> bool:
        """Atomic write + read-back check. True only if the file on disk matches memory."""
        try:
            if merge:
                self._merge_from_disk()
            hist = self.d.get("history", {})
            if len(hist) > HISTORY_MAX:
                for k in sorted(hist)[:len(hist) - HISTORY_MAX]:
                    hist.pop(k, None)
            payload = json.dumps(self.d, ensure_ascii=False, separators=(",", ":"))
            tmp = self.file.with_suffix(".tmp")
            with open(tmp, "w", encoding="utf-8") as fh:
                fh.write(payload)
                fh.flush()
                os.fsync(fh.fileno())
            if self.file.exists():
                try:
                    (self.dir / "library.bak.json").write_bytes(self.file.read_bytes())
                except Exception:
                    pass
            os.replace(tmp, self.file)
            back = json.loads(self.file.read_text(encoding="utf-8"))
            ok = all(len(back.get(k, {})) == len(self.d.get(k, {})) for k in SECTIONS)
            if bump:                                       # rev tells the app its cached results are out of date (new codes / mappings); logging an export must not
                self.rev += 1
            self._canon = None
            return ok
        except Exception as e:  # pragma: no cover
            self.note = f"Could not save: {e}"
            return False

    # -- learn (global, all accounts) -----------------------------------------------------------------------------------
    def learn_columns(self, mapping: dict, ignore: list | None = None) -> int:
        """Remember header -> field for every account. Headers in `ignore` are remembered as 'not used' ('-')."""
        n = 0
        for src, key in mapping.items():
            if key and not str(src).startswith("UNNAMED"):
                self.d["col_map"][canon_key(src)] = {"f": key, "o": src, "by": _who(), "on": _now()}
                n += 1
        for src in ignore or []:
            if not str(src).startswith("UNNAMED") and canon_key(src):
                self.d["col_map"][canon_key(src)] = {"f": "-", "o": src, "by": _who(), "on": _now()}
        self.save()
        return n

    def learn_codes(self, kind: str, items: dict, descs: dict | None = None) -> int:
        n = 0
        for nd, code in items.items():
            if nd and str(code).strip() != "":
                self.d[kind][nd] = {"c": str(code), "d": (descs or {}).get(nd, nd), "by": _who(), "on": _now()}
                n += 1
        self.save()
        return n

    def learn_sec(self, items: list) -> int:
        n = 0
        for mod, desc, code in items:
            if desc and str(code).strip() != "":
                self.d["sec"][f"{mod}|{desc.upper()}"] = {"m": mod, "d": desc, "c": str(code), "by": _who(), "on": _now()}
                n += 1
        self.save()
        return n

    def save_prefs(self, S: dict):
        self.d["prefs"] = {k: S[k] for k in PROFILE_KEYS if k in S}
        self.save()

    # -- account profiles ---------------------------------------------------------------------------------------------
    def profiles(self) -> dict:
        """All account profiles by name: built-ins first (unless you saved your own version), then the rest."""
        out = {}
        for name, spec in BUILTIN_PROFILES.items():
            saved = self.d["profiles"].get(name)
            if saved:
                p = copy.deepcopy(saved)
                p["builtin"] = True
                p["edited"] = True
            else:
                p = new_profile(name, spec, builtin=True)
                p["edited"] = False
            out[name] = p
        for name, p in self.d["profiles"].items():
            if name not in out:
                q = copy.deepcopy(p)
                q["builtin"] = False
                q["edited"] = True
                out[name] = q
        return out

    def get_profile(self, name: str) -> dict | None:
        return self.profiles().get(name)

    def put_profile(self, profile: dict):
        p = copy.deepcopy(profile)
        p.pop("builtin", None)
        p.pop("edited", None)
        self.d["profiles"][p["name"]] = p
        self.save()

    def create_profile(self, name: str, description: str = "", copy_from: str | None = None, lob: str = "") -> dict:
        name = name.strip()
        if copy_from and self.get_profile(copy_from):
            src = self.get_profile(copy_from)
            p = new_profile(name, {"description": description or f"Copy of {copy_from}", "lob": lob or src.get("lob", ""), "columns": src["columns"], "settings": src["settings"],
                                   "codes": src["codes"]})
            p["history"][0]["note"] = f"Copied from {copy_from}"
        else:
            p = new_profile(name, {"description": description, "lob": lob})
        self.put_profile(p)
        self._set_frozen(name)
        return self.get_profile(name)

    def delete_profile(self, name: str):
        self.d["profiles"].pop(name, None)
        self.save(merge=False)

    def commit_profile(self, name: str, mapping: dict, S: dict, ov: dict, note: str = "", description: str | None = None, lob: str | None = None, bump: bool = True) -> dict:
        """Save the current session into an account profile: columns, assumptions and code choices. Raises the version and records what changed."""
        cur = self.get_profile(name) or new_profile(name)
        summary = session_diff(cur, mapping, S, ov)
        p = copy.deepcopy(cur)
        p.pop("builtin", None)
        p.pop("edited", None)
        for c, f in mapping.items():
            if not str(c).startswith("UNNAMED"):
                p["columns"][canon_key(c)] = {"o": c, "f": f or "-"}
        p["settings"] = {k: copy.deepcopy(S[k]) for k in PROFILE_KEYS if k in S and S[k] != DEFAULTS[k]}
        for kind in ("con", "occ"):
            for nd, code in (ov.get(kind) or {}).items():
                p["codes"].setdefault(kind, {})[nd] = {"c": str(code), "d": nd}
        for col, d in (ov.get("sec") or {}).items():
            p["codes"].setdefault("sec", {}).setdefault(col, {}).update(d)
        p["version"] = int(cur.get("version", 1)) + (1 if bump else 0)
        p["by"], p["on"] = _who(), _now()
        if description is not None:
            p["description"] = description
        if lob is not None:
            p["lob"] = lob
        lines = summary["columns"] + summary["settings"] + summary["codes"] + ([f"{summary['new_unused']} new column(s) marked not used"] if summary["new_unused"] else [])
        p["history"].append({"v": p["version"], "on": p["on"], "by": p["by"], "note": note or "Saved", "summary": lines[:60]})
        self.put_profile(p)
        self._set_frozen(name)
        return self.get_profile(name)

    # -- rule versions ------------------------------------------------------------------------------------------------
    @staticmethod
    def ensure_frozen(p: dict) -> dict:
        """Give a profile a frozen reference - the content of its current version - and store every assumption explicitly (not only those that differ from the defaults)."""
        p["settings"] = profile_effective_settings(p)
        if p.get("frozen_hash") is None:
            c = rules_content(p)
            p["frozen_hash"] = rules_hash(c)
            p.setdefault("snapshots", {})[str(p.get("version", 1))] = {"content": c, "hash": p["frozen_hash"], "on": p.get("on", ""), "by": p.get("by", ""), "note": "Starting point"}
        return p

    def _stored_or_new(self, name: str):
        p = self.get_profile(name)
        if p is None:
            return None
        q = copy.deepcopy(p)
        q.pop("builtin", None)
        q.pop("edited", None)
        return q

    def _store(self, p: dict):
        self.d["profiles"][p["name"]] = p
        self.save(bump=False)             # saving rules must not make the app recompute what is on screen: the values did not change

    def is_dirty(self, name: str) -> bool:
        p = self._stored_or_new(name)
        return bool(p and p.get("frozen_hash") is not None and rules_hash(rules_content(p)) != p["frozen_hash"])

    def frozen_content(self, name: str):
        p = self._stored_or_new(name)
        if p is None:
            return None
        snap = (p.get("snapshots") or {}).get(str(p.get("version", 1)))
        return snap["content"] if snap else rules_content(p)

    def current_content(self, name: str):
        p = self._stored_or_new(name)
        return rules_content(p) if p else None

    def preview_version(self, name: str) -> int:
        p = self._stored_or_new(name)
        return int(p.get("version", 1)) + (1 if self.is_dirty(name) else 0) if p else 0

    def working_update(self, name: str, columns: dict | None = None, settings: dict | None = None, codes: dict | None = None, descs: dict | None = None,
                       replace_columns: bool = False, note: str | None = None):
        """Write a change to the account's working copy straight away. The version number does not move - it moves when an output is downloaded."""
        p = self._stored_or_new(name)
        if p is None:
            return None
        self.ensure_frozen(p)                                   # the state before this edit becomes the reference for 'what changed'
        if columns is not None:
            new = {k: {"o": e.get("o", k), "f": (e.get("f") or "-")} for k, e in columns.items()}
            if replace_columns:
                p["columns"] = new
            else:
                p["columns"].update(new)
        if settings is not None:
            p["settings"] = {k: copy.deepcopy(settings[k]) for k in PROFILE_KEYS if k in settings}
            for k in PROFILE_KEYS:
                p["settings"].setdefault(k, copy.deepcopy(DEFAULTS[k]))
        if codes:
            for kind in ("con", "occ"):
                for nd, code in (codes.get(kind) or {}).items():
                    p["codes"].setdefault(kind, {})[nd] = {"c": str(code), "d": (descs or {}).get(nd, nd)}
            for col, d in (codes.get("sec") or {}).items():
                p["codes"].setdefault("sec", {}).setdefault(col, {}).update(d)
        p["by"], p["on"] = _who(), _now()
        if note:
            p["pending_note"] = note
        self._store(p)
        return p

    def freeze(self, name: str, note: str = ""):
        """Freeze the working copy as the next version if (and only if) it differs from the current one. -> (version, created)."""
        p = self._stored_or_new(name)
        if p is None:
            return 0, False
        self.ensure_frozen(p)
        c = rules_content(p)
        h = rules_hash(c)
        if h == p["frozen_hash"]:
            return int(p["version"]), False
        old = (p.get("snapshots") or {}).get(str(p["version"]), {}).get("content") or {"columns": {}, "settings": {}, "codes": {"con": {}, "occ": {}, "sec": {}}}
        lines = content_diff(old, c)
        p["version"] = int(p["version"]) + 1
        text = p.pop("pending_note", "") or note or "Saved"
        p.setdefault("history", []).append({"v": p["version"], "on": _now(), "by": _who(), "note": text, "summary": lines[:80]})
        p["frozen_hash"] = h
        snaps = p.setdefault("snapshots", {})
        snaps[str(p["version"])] = {"content": c, "hash": h, "on": _now(), "by": _who(), "note": text}
        for k in sorted(snaps, key=int)[:-KEEP_SNAPSHOTS]:
            snaps.pop(k)
        p["by"], p["on"] = _who(), _now()
        self._store(p)
        return int(p["version"]), True

    def _apply_content(self, p: dict, c: dict):
        p["columns"] = copy.deepcopy(c["columns"])
        p["settings"] = copy.deepcopy(c["settings"])
        p["codes"] = copy.deepcopy(c["codes"])

    def discard_changes(self, name: str) -> bool:
        """Back to the current version: forget the changes made since it was frozen."""
        p = self._stored_or_new(name)
        snap = (p.get("snapshots") or {}).get(str(p.get("version", 1))) if p else None
        if not snap:
            return False
        self._apply_content(p, snap["content"])
        p.pop("pending_note", None)
        self._store(p)
        return True

    def restore_version(self, name: str, v: int) -> bool:
        """Make an earlier version's rules the working copy. It becomes a new version when next used."""
        p = self._stored_or_new(name)
        snap = (p.get("snapshots") or {}).get(str(v)) if p else None
        if not snap:
            return False
        self.ensure_frozen(p)
        self._apply_content(p, snap["content"])
        p["pending_note"] = f"Restored the rules of v{v}"
        self._store(p)
        return True

    def profile_at(self, name: str, v: int):
        """The account as it was at version v (for downloading an earlier version)."""
        p = self._stored_or_new(name)
        snap = (p.get("snapshots") or {}).get(str(v)) if p else None
        if not snap:
            return None
        q = copy.deepcopy(p)
        self._apply_content(q, snap["content"])
        q["version"] = int(v)
        q["history"] = [h for h in q.get("history", []) if int(h.get("v", 0)) <= int(v)]
        return q

    def _set_frozen(self, name: str):
        """An explicit save (new account, import, copy) is a version in itself."""
        p = self._stored_or_new(name)
        if p is None:
            return
        p["settings"] = profile_effective_settings(p)
        c = rules_content(p)
        p["frozen_hash"] = rules_hash(c)
        p.setdefault("snapshots", {})[str(p.get("version", 1))] = {"content": c, "hash": p["frozen_hash"], "on": _now(), "by": _who(), "note": (p.get("history") or [{}])[-1].get("note", "")}
        self._store(p)

    # -- built-in updates ----------------------------------------------------------------------------------------------
    def builtin_update_pending(self, name: str):
        """-> {"settings": {...}, "columns": {...}} when a SAVED copy of a built-in account lacks rules the app now ships; None otherwise."""
        up, stored = BUILTIN_UPDATES.get(name), self.d["profiles"].get(name)
        if not up or not stored or stored.get("builtin_rev") == up["rev"]:
            return None
        eff = profile_effective_settings(stored)
        sett = {k: v for k, v in (up.get("settings") or {}).items() if eff.get(k) != v}
        have = stored.get("columns") or {}
        cols = {canon_key(h): {"o": h, "f": f} for h, f in (up.get("columns") or []) if canon_key(h) not in have}          # only columns the account does not know yet: yours are never changed
        return {"settings": sett, "columns": cols} if (sett or cols) else None

    def resolve_builtin_update(self, name: str, apply: bool):
        up = BUILTIN_UPDATES[name]
        diff = self.builtin_update_pending(name)
        if apply and diff:
            eff = profile_effective_settings(self.d["profiles"][name])
            self.working_update(name, columns=(diff["columns"] or None), settings=({**eff, **diff["settings"]} if diff["settings"] else None), note=up["note"])
        p = self._stored_or_new(name)
        p["builtin_rev"] = up["rev"]
        self._store(p)

    # -- lookups ---------------------------------------------------------------------------------------------------
    def col_match(self, header: str):
        """-> (field_key, 'Library' | 'Similar' | '')   Exact (ignoring case/punctuation) first, then a close spelling."""
        ck = canon_key(header)
        e = self.d["col_map"].get(ck)
        if e:
            return e["f"], "Library"
        fk = _YEAR.sub("", ck)                      # a year added or changed in a header (renewals) should not matter
        if len(fk) >= 8:
            if self._canon is None:
                self._canon = {}
                for k_ in self.d["col_map"]:
                    self._canon.setdefault(_YEAR.sub("", k_), k_)
            hit = self._canon.get(fk)
            if hit is None:
                m = difflib.get_close_matches(fk, list(self._canon), n=1, cutoff=self.FUZZY_HEADER)
                hit = self._canon[m[0]] if m else None
            if hit is not None:
                return self.d["col_map"][hit]["f"], "Similar"
        return "", ""

    def col_lookup(self, header: str):
        return self.col_match(header)[0]

    def sec_lookup(self, mod: str) -> dict:
        pre = mod + "|"
        return {k[len(pre):]: v["c"] for k, v in self.d["sec"].items() if k.startswith(pre)}

    def counts(self) -> dict:
        return {k: len(self.d[k]) for k in SECTIONS}

    def log_export(self, entry: dict):
        key = dt.datetime.now().strftime("%Y%m%d%H%M%S") + "-" + uuid.uuid4().hex[:6]
        self.d["history"][key] = {**entry, "on": _now(), "by": _who(), "app": APP_VERSION}
        self.save(bump=False)

    def history(self) -> list:
        return [dict(v, id=k) for k, v in sorted(self.d["history"].items(), reverse=True)]

    # -- import / export (Repository workbook layout) ----------------------------------------------------------------
    def export_repository(self) -> bytes:
        from openpyxl import Workbook
        wb = Workbook()
        ws = wb.active
        ws.title = "SOVColumns"
        ws.append(["OriginalColumn", "TemplateColumn", "UpdatedBy", "UpdatedOn"])
        for e in self.d["col_map"].values():
            if e["f"] != "-":
                ws.append([e["o"], e["f"], e["by"], e["on"]])
        for title, kind, h in (("ConstructionCodes", "con", ["OriginalDescription", "ConsType", "ConsCode", "UpdatedBy", "UpdatedOn"]),
                               ("OccupancyCodes", "occ", ["OriginalDescription", "OccType", "OccCode", "UpdatedBy", "UpdatedOn"])):
            w = wb.create_sheet(title)
            w.append(h)
            for e in self.d[kind].values():
                w.append([e["d"], "RMS" if kind == "con" else "ATC", e["c"], e["by"], e["on"]])
        w = wb.create_sheet("SecondaryModifierCodes")
        w.append(["SecondaryModifier", "OriginalDescription", "Code", "UpdatedBy", "UpdatedOn"])
        for e in self.d["sec"].values():
            w.append([e["m"], e["d"], e["c"], e["by"], e["on"]])
        bio = io.BytesIO()
        wb.save(bio)
        return bio.getvalue()

    def import_repository(self, data: bytes) -> dict:
        from openpyxl import load_workbook
        wb = load_workbook(io.BytesIO(data), read_only=True, data_only=True)
        out = {"columns": 0, "construction": 0, "occupancy": 0, "roof/other": 0}

        def rows(name):
            if name not in wb.sheetnames:
                return []
            return [r for r in list(wb[name].iter_rows(values_only=True))[1:] if r and r[0] is not None]

        for r in rows("SOVColumns"):
            k = to_field_key(str(r[1]) if len(r) > 1 and r[1] else "")
            if k:
                self.d["col_map"][canon_key(str(r[0]))] = {"f": k, "o": str(r[0]).strip(), "by": "import", "on": _now()}
                out["columns"] += 1
        for name, kind, label in (("ConstructionCodes", "con", "construction"), ("OccupancyCodes", "occ", "occupancy")):
            for r in rows(name):
                if len(r) > 2 and r[2] is not None:
                    c = str(r[2]).strip()
                    c = c[:-2] if c.endswith(".0") else c
                    self.d[kind].setdefault(norm_desc(str(r[0])), {"c": c, "d": str(r[0]).strip(), "by": "import", "on": _now()})
                    out[label] += 1
        for r in rows("SecondaryModifierCodes"):
            if len(r) > 2 and r[1] is not None and r[2] is not None:
                m, d_, c = str(r[0]).strip().upper(), str(r[1]).strip(), r[2]
                c = str(int(c)) if isinstance(c, float) and c.is_integer() else str(c).strip()
                self.d["sec"].setdefault(f"{m}|{d_.upper()}", {"m": m, "d": d_, "c": c, "by": "import", "on": _now()})
                out["roof/other"] += 1
        self.save()
        return out

    def learn_from_cleansed(self, data: bytes) -> dict:
        """Renewal helper - learn from last year's cleansed file (this app's review workbook, or the old Excel template)."""
        from openpyxl import load_workbook
        wb = load_workbook(io.BytesIO(data), read_only=True, data_only=True)
        names = {n.lower(): n for n in wb.sheetnames}
        out = {"columns": 0, "construction": 0, "occupancy": 0, "roof/other": 0}

        def grid(name, max_rows=None):
            rows = []
            for i, r in enumerate(wb[name].iter_rows(values_only=True)):
                rows.append(list(r))
                if max_rows and i >= max_rows:
                    break
            return rows

        def header_pos(rows, wanted):
            for i, r in enumerate(rows[:15]):
                cells = [canon_key(cell_str(v)) for v in r]
                if all(any(w in c for c in cells) for w in wanted):
                    return i, cells
            return None, None

        if "mapping" in names:
            rows = grid(names["mapping"])
            i, cells = header_pos(rows, ["sovcolumn", "field"])
            if i is not None:
                a, b = cells.index(next(c for c in cells if "sovcolumn" in c)), cells.index(next(c for c in cells if c == "field"))
                for r in rows[i + 1:]:
                    if len(r) > max(a, b) and r[a] and r[b]:
                        k = LABEL_TO_KEY.get(str(r[b]).strip().lower()) or to_field_key(str(r[b]))
                        if k:
                            self.d["col_map"][canon_key(str(r[a]))] = {"f": k, "o": str(r[a]).strip(), "by": "renewal", "on": _now()}
                            out["columns"] += 1
        if "codes" in names:
            rows = grid(names["codes"])
            i, cells = header_pos(rows, ["type", "description", "code"])
            if i is not None:
                t, d_, c_ = cells.index("type"), cells.index("description"), cells.index("code")
                for r in rows[i + 1:]:
                    if len(r) > max(t, d_, c_) and r[d_] and r[c_] not in (None, ""):
                        kind = "con" if str(r[t]).lower().startswith("con") else ("occ" if str(r[t]).lower().startswith("occ") else "")
                        if kind and str(r[c_]).strip():
                            self.d[kind][norm_desc(str(r[d_]))] = {"c": cell_str(r[c_]), "d": str(r[d_]).strip(), "by": "renewal", "on": _now()}
                            out["construction" if kind == "con" else "occupancy"] += 1
        for key in ("column_mapping", "column mapping"):
            if key in names:
                rows = grid(names[key])
                i, cells = header_pos(rows, ["sovcolumn", "templatecolumn"])
                if i is None:
                    i, cells = header_pos(rows, ["originalcolumn", "templatecolumn"])
                if i is not None:
                    a = next(j for j, c in enumerate(cells) if "sovcolumn" in c or "originalcolumn" in c)
                    b = next(j for j, c in enumerate(cells) if "templatecolumn" in c)
                    for r in rows[i + 1:]:
                        if len(r) > max(a, b) and r[a] and r[b]:
                            k = to_field_key(cell_str(r[b]))
                            if k and not str(r[a]).startswith("UNNAMED"):
                                self.d["col_map"][canon_key(str(r[a]))] = {"f": k, "o": str(r[a]).strip(), "by": "renewal", "on": _now()}
                                out["columns"] += 1
                break
        if "location" in names:
            rows = grid(names["location"], max_rows=250000)
            hi = next((i for i, r in enumerate(rows[:6]) if "BLDGCLASS" in [cell_str(v) for v in r] or "OCCTYPE" in [cell_str(v) for v in r]), None)
            if hi is not None:
                hdr = [cell_str(v) for v in rows[hi]]
                body = rows[hi + 1:]
                pairs = [("Construction Description1", "BLDGCLASS", "con"), ("Occupancy Description1", "OCCTYPE", "occ")]
                pairs += [(d_, c_, "sec") for d_, c_ in (("RoofGeometry_Description", "ROOFGEOM"), ("RoofPitch_Description", "SLOPE"), ("RoofAge_Description", "ROOFAGE"),
                                                         ("RoofFrame_Description", "ROOFFRAME"), ("RoofSys_Description", "ROOFSYS"))]
                for dcol, ccol, kind in pairs:
                    if dcol in hdr and ccol in hdr:
                        di, ci = hdr.index(dcol), hdr.index(ccol)
                        seen = {}
                        for r in body:
                            if len(r) > max(di, ci):
                                d_, c_ = cell_str(r[di]), cell_str(r[ci])
                                if d_ and c_ and d_ != c_:
                                    seen.setdefault(d_, {}).setdefault(c_, 0)
                                    seen[d_][c_] += 1
                        for d_, cs in seen.items():
                            code = max(cs, key=cs.get)
                            if kind == "sec":
                                self.d["sec"][f"{ccol}|{d_.upper()}"] = {"m": ccol, "d": d_, "c": code, "by": "renewal", "on": _now()}
                                out["roof/other"] += 1
                            else:
                                self.d[kind][norm_desc(d_)] = {"c": code, "d": d_, "by": "renewal", "on": _now()}
                                out["construction" if kind == "con" else "occupancy"] += 1
        self.save()
        return out

    def backup_bytes(self) -> bytes:
        return json.dumps(self.d, ensure_ascii=False, indent=1).encode("utf-8")

    def restore(self, data: bytes) -> bool:
        d = json.loads(data.decode("utf-8"))
        if not isinstance(d, dict) or "col_map" not in d:
            return False
        self.d = self._upgrade(d)
        return self.save(merge=False)


# ----------------------------------------------------------------------------------------------------------------------
# Value parsers (each is applied once per distinct value)
# ----------------------------------------------------------------------------------------------------------------------
_NUM_SUFFIX_MULT = {"k": 1e3, "m": 1e6, "mm": 1e6, "b": 1e9}


def parse_num(x):
    s = str(x).strip().replace("$", "").replace("£", "").replace("€", "").replace(",", "").replace(" ", "")
    if not s:
        return np.nan
    neg = False
    if s.startswith("(") and s.endswith(")"):
        neg, s = True, s[1:-1]
    m = re.fullmatch(r"(-?\d*\.?\d+)(k|mm|m|b)?", s, re.I)
    if not m:
        return np.nan
    v = float(m.group(1)) * _NUM_SUFFIX_MULT.get((m.group(2) or "").lower(), 1)
    return -v if neg else v


def num_series(s: pd.Series):
    """-> (float series with NaN for blank/bad, boolean series: non-blank but not a number)"""
    v = uniq_map(s, parse_num).astype(float)
    bad = v.isna() & (s != "")
    return v, bad


_DATE_ISO = re.compile(r"^\d{4}-\d{2}-\d{2}")


def parse_date(x, dayfirst=False):
    x = str(x).strip()
    if not x:
        return pd.NaT
    try:
        if re.fullmatch(r"\d{5}(\.\d+)?", x):
            v = float(x)
            if 20000 < v < 80000:
                return pd.Timestamp("1899-12-30") + pd.to_timedelta(v, "D")
            return pd.NaT
        if re.fullmatch(r"\d{8}", x):
            return pd.Timestamp(dt.datetime.strptime(x, "%Y%m%d"))
        import warnings
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            t = pd.to_datetime(x, dayfirst=False if _DATE_ISO.match(x) else dayfirst, errors="coerce")
        if pd.isna(t) or not (1900 <= t.year <= 2100):
            return pd.NaT
        return pd.Timestamp(t).normalize()
    except Exception:
        return pd.NaT


def date_series(s: pd.Series, dayfirst: bool):
    v = uniq_map(s, lambda x: parse_date(x, dayfirst))
    return pd.to_datetime(v), (v.isna() & (s != ""))


def parse_year(x):
    """Oldest plausible 4-digit year in the text (percentages ignored). Next year is allowed (model years)."""
    s = str(x).strip()
    if not s or s.upper() in ("N/A", "NA", "0", "UNKNOWN", "UNK"):
        return None
    s = " ".join(t for t in s.split() if "%" not in t)
    years = [int(y) for y in re.findall(r"(?<!\d)(1[0-9]{3}|20[0-9]{2})(?!\d)", s) if 1000 <= int(y) <= NOW_YEAR + 1]
    return min(years) if years else None


def parse_stories(x):
    s = str(x).strip()
    if not s or s.upper() in ("N/A", "NA", "0"):
        return None
    s = " ".join(t for t in s.split() if "%" not in t)
    nums = re.findall(r"\d+\.?\d*", s)
    if not nums:
        return None
    v = int(np.ceil(max(float(n) for n in nums)))
    return v if v > 0 else None


def parse_area(x):
    s = str(x).strip()
    if not s or s.upper() in ("N/A", "NA", "0"):
        return None
    low = s.lower().replace(".", "")
    t = " ".join(tok for tok in s.replace(",", "").split() if "%" not in tok)
    nums = re.findall(r"\d+\.?\d*", t)
    if not nums:
        return None
    v = max(float(n) for n in nums)
    if v <= 0:
        return None
    if "acre" in low or re.search(r"\bac\b", low):
        v *= 43560
    elif re.search(r"\b(sq ?m|sqm|m2|square met)", low):
        v *= 10.7639
    return round(v, 2)


def parse_bldgs(x, minimum=1):
    v = parse_num(x)
    if minimum <= 0:
        return int(round(v)) if v == v and v >= 0 else 0
    return int(round(v)) if v == v and v >= 1 else 1


def parse_ded(x):
    """'5%' -> 0.05 ; '1,000/2,500' -> 2500 ; '5000' -> 5000 ; else NaN"""
    s = str(x).strip()
    if not s:
        return np.nan
    if "%" in s:
        v = parse_num(s.replace("%", "").split("/")[-1])
        return v / 100.0 if v == v else np.nan
    if "/" in s:
        s = s.split("/")[-1]
    return parse_num(s)


def parse_sprinkler(x):
    u = str(x).strip().upper()
    if u in ("", "N", "NO", "N/A", "NA", "NONE", "0", "FALSE"):
        return 0
    if u in ("Y", "YES", "P", "PARTIAL", "TRUE", "FULL", "WET", "DRY"):
        return 1
    v = parse_num(u)
    return 1 if v == v and v > 0 else 0


EXCLUDED_TOKENS = {"Y", "YES", "TRUE", "1", "EXCLUDED", "EXCL", "EXCLUDE", "X"}
_CA_POSTAL = re.compile(r"^[A-Za-z]\d[A-Za-z][ -]?\d[A-Za-z]\d$")


# ----------------------------------------------------------------------------------------------------------------------
# Column mapping suggestions: account profile first, then the library, then a guess from the header text
# ----------------------------------------------------------------------------------------------------------------------
SYNONYMS = [
    ("Earthquake Exclusion", r"(earthquake|\beq\b).*excl"),
    ("Flood Exclusion", r"flood.*excl"),
    ("Wind Hail Exclusion", r"(wind|hail|\bws\b).*excl"),
    ("Incep_Description", r"\b(eff|effective|incep|inception|start|begin)\b.*\b(date|dt)\b|^(eff|effective|inception|incept)( date| dt)?$|effdate|inceptdate"),
    ("Exp_Description", r"\b(exp|expiry|expiration|expire|expiring|end)\b.*\b(date|dt)\b|^(exp|expiry|expiration|expire)( date| dt)?$|expdate|expiredate"),
    ("Lat", r"^lat(itude)?$|\blatitude\b"),
    ("Long", r"^lon(g|gitude)?$|\blongitude\b"),
    ("Postalcode_Original", r"\b(zip|postal|post code|postcode)\b|zipcode"),
    ("Country Description", r"\bcountr(y|ies)\b|cntry"),
    ("County_Description", r"\bcount(y|ies)\b"),
    ("City_Description", r"^(city|town|municipality)$|\bcity\b|\btown\b"),
    ("State_Description", r"^(state|st|province|state code|state abbreviation|state abbr|ins st)$|\bstate\b|\bprovince\b"),
    ("TIV_Description", r"^(tiv|total insured value|total insured values|total tiv|total value|tsi|total sum insured|total limit)$"),
    ("No of Buildings description", r"(no|num|number|count|#)\s*(of)?\s*(building|bldg)s?\b|\b(building|bldg)s? (count|no|num)\b|^bldgs$|^buildings$|^risk count$"),
    ("Yearbuilt description", r"(year|yr)\s*(of\s*)?(built|construction|constr)|\bbuilt\b|yrbuilt|\byoc\b|\byb\b|construction year|model ?(year|yr)"),
    ("YearUpgrade description", r"(upgrad|renovat|remodel|updated?|retrofit).*(year|yr)|(year|yr).*(upgrad|renovat|remodel|update)"),
    ("FloorArea_Description", r"\barea\b|sq ?\.? ?f(ee)?t|square (feet|foot|footage)|sqft|\bsf\b|footage"),
    ("No of stories description", r"stor(y|ies|eys?)|\bfloors?\b|no of floors"),
    ("Fire Sprinklers_Description", r"sprinkler"),
    ("RoofGeometry_Description", r"roof.*(shape|geom|geometry)"),
    ("RoofPitch_Description", r"roof.*(pitch|slope)|^slope$"),
    ("RoofAge_Description", r"roof.*(age|year|yr|updated|replaced|date)"),
    ("RoofFrame_Description", r"roof.*(frame|deck|structure)"),
    ("RoofSys_Description", r"roof.*(cover|covering|system|material|type)|^roof$"),
    ("BI Value", r"\b(bi|business income|rental income|rents|time element|extra expense|gross earnings|gross profit|loss of rents|loss of income)\b"),
    ("Content Value", r"content|\bbpp\b|business personal|personal property|\bstock\b|inventory|\bequipment\b|furniture"),
    ("Building Value", r"(building|bldg|structure|real property|replacement cost|\brcv\b).*(value|limit|amount|tiv|rcv|cost|\$)|^(building|bldg|buildings)$"),
    ("Construction Description", r"construct|\bconst\b|\bcons\b|frame type|building type|\bconstr\b"),
    ("Occupancy Description", r"occup|\buse\b|class description|business type|type of business|operations"),
    ("Premium", r"^(total |annual |gross |net |policy |written )?(premium|prem)( amount| amt)?$"),
    ("Currency", r"^(currency|currency code|currency cd|ccy|curr|cur)$"),
    ("Wind Deductible", r"(wind|hail|\bws\b).*(deduct|\bded\b)|(deduct|\bded\b).*(wind|hail)"),
    ("Deductible", r"^(deduct|deductible|ded|ded\d*|deductible amount)$"),
    ("Limit", r"^(limit|policy limit|site limit|loss limit)$"),
    ("LOB", r"^(lob|line of business)$|\blob\b"),
    ("ACCNTNAME", r"(insured|account|named insured|client|customer)\s*name|^insured$"),
    ("LOCNUM", r"^(loc|location|bldg|building|site|risk|premises?|prem|row|item)\s*\.?\s*(no|num|number|id|#)\.?$|locnum|^(location|loc) ?#$|^(unique ?id|uid|id)$|^(loc|location|bldg|building) ?#"),
    ("Location Name description", r"(loc|location|premises?|property|site|risk|building|bldg)\s*(name|description|desc)$|^name$|^vin$|vehicle identification"),
    ("Street_Description", r"\b(street|address|addr|address1|address 1)\b"),
    ("ACCNTNUM", r"^(policy|pol|account|acct|contract)\s*(nbr|no|num|number|id|ref|reference|#)?$|^policy (nbr|no|num|number)$"),
]
_SYN_C = [(k, re.compile(p, re.I)) for k, p in SYNONYMS]
_MULTI_OK = {"Building Value", "Content Value", "BI Value", "Construction Description", "Occupancy Description"}   # may be suggested for several columns


def suggest_mapping(columns: list, lib: Library, profile: dict | None = None):
    """-> dict col -> (field_key or '', source)   source: 'Profile' (the account's own mapping), 'Library' (known), 'Similar' (close spelling), 'Suggested' (guess), ''"""
    out, taken = {}, set()
    pcols = (profile or {}).get("columns", {})
    for c in columns:
        if str(c).startswith("UNNAMED"):
            out[c] = ("", "")
            continue
        e = pcols.get(canon_key(c))
        if e is not None:
            f = e.get("f") or "-"
            out[c] = ("" if f == "-" else f, "Profile")
            if f != "-" and f not in _MULTI_OK:
                taken.add(f)
    for c in columns:
        if c in out:
            continue
        k, how = lib.col_match(c)
        if k == "-":                                   # remembered as "not used"
            out[c] = ("", how)
        elif k:
            out[c] = (k, how)
            if k not in _MULTI_OK:
                taken.add(k)
    for c in columns:
        if c in out:
            continue
        h = re.sub(r"\s+", " ", re.sub(r"[_\-]+", " ", strip_accents(str(c)).lower())).strip()
        hit = ""
        for k, rx in _SYN_C:
            if rx.search(h) and (k in _MULTI_OK or k not in taken):
                hit = k
                break
        if hit:
            out[c] = (hit, "Suggested")
            if hit not in _MULTI_OK:
                taken.add(hit)
        else:
            out[c] = ("", "")
    return out


# ----------------------------------------------------------------------------------------------------------------------
# Construction / occupancy code books
# ----------------------------------------------------------------------------------------------------------------------
CON_RULES = [
    (r"\b(mobile|manufactured|trailer|modular home)\b", "5", 85),
    (r"\b(masonry non ?combustible|mnc)\b", "2", 80),
    (r"\b(joisted|jm)\b", "2", 85),
    (r"\b(fire resistive|fire resistant|frc?)\b", "3", 80),
    (r"\b(reinforced|rc|rcc|precast|pre cast|tilt|tilt up|concrete|cast in place)\b", "3", 85),
    (r"\b(non ?combustible|noncombustible|nc)\b", "4", 70),
    (r"\b(steel|metal|iron|pemb|pre engineered)\b", "4", 85),
    (r"\b(masonry|brick|block|cmu|stone|adobe)\b", "2", 85),
    (r"\b(frame|wood|timber|lumber|log)\b", "1", 85),
]
OCC_RULES = [
    (r"\b(single family|one family|1 family|sfr|detached|single dwelling|house)\b", "1", 85),
    (r"\b(multi family|multifamily|duplex|triplex|fourplex|townhome|townhouse|apartment|apt|residential building|flat)\b", "2", 85),
    (r"\b(condo|condominium)\b", "2", 80),
    (r"\b(hotel|motel|inn|lodging|resort|hostel|bed and breakfast)\b", "3", 85),
    (r"\b(nursing|assisted living|dormitory|dorm|prison|jail|institutional housing|senior living|group home)\b", "4", 80),
    (r"\b(residential|dwelling|housing|home)\b", "1", 60),
    (r"\b(restaurant|cafe|diner|fast food|tavern|pub|eatery)\b", "47", 85),
    (r"\b(casino|gaming)\b", "48", 85),
    (r"\b(gas station|service station|filling station|fuel station|petrol station)\b", "44", 85),
    (r"\b(auto repair|car wash|body shop|auto service|repair|salon|laundry|dry clean|spa|barber|personal service)\b", "7", 75),
    (r"\b(parking|garage)\b", "11", 70),
    (r"\b(golf|theat(er|re)|cinema|gym|fitness|bowling|arena|stadium|entertainment|recreation|club|amusement|park)\b", "10", 80),
    (r"\b(church|worship|synagogue|mosque|temple|non ?profit|religious|charity)\b", "22", 85),
    (r"\b(fire station|police|emergency|ambulance)\b", "24", 85),
    (r"\b(university|college|school|elementary|high school|daycare|day care|kindergarten|education|academy)\b", "25", 85),
    (r"\b(government|municipal|city hall|courthouse|library|public building|town hall)\b", "23", 75),
    (r"\b(hospital|acute care)\b", "49", 80),
    (r"\b(clinic|medical|dental|health|surgery|doctor|physician|veterinar)\b", "9", 80),
    (r"\b(office|professional|bank|insurance|law firm|accounting|financial|realty|real estate|business services)\b", "8", 80),
    (r"\b(retail|store|shop|mall|supermarket|grocery|boutique|showroom|dealer|pharmacy|convenience|strip center|shopping)\b", "5", 80),
    (r"\b(warehouse|wholesale|storage|distribution|self storage|mini storage|cold storage)\b", "6", 80),
    (r"\b(chemical|plastics|pharmaceutical plant)\b", "15", 75),
    (r"\b(petroleum|refinery|oil|gas plant)\b", "19", 75),
    (r"\b(food processing|bakery|brewery|winery|packing|cannery|dairy)\b", "14", 75),
    (r"\b(electronic|semiconductor|high tech|data center|technology|software)\b", "17", 75),
    (r"\b(metal processing|steel mill|foundry|smelter|minerals)\b", "16", 75),
    (r"\b(heavy|heavy fabrication|heavy industrial)\b", "12", 70),
    (r"\b(light manufacturing|light fabrication|assembly|workshop|light industrial)\b", "13", 75),
    (r"\b(manufactur|factory|plant|industrial|mill)\b", "38", 65),
    (r"\b(agricultur|farm|barn|greenhouse|nursery|livestock|stable)\b", "20", 80),
    (r"\b(construction|contractor|builder)\b", "18", 70),
    (r"\b(mining|quarry)\b", "21", 75),
    (r"\b(substation|power|electric|utility)\b", "30", 65),
    (r"\b(water treatment|water plant|pumping station)\b", "31", 65),
    (r"\b(sewer|sewage|wastewater)\b", "32", 70),
    (r"\b(telecom|telephone|cell tower|communication)\b", "34", 60),
    (r"\b(commercial|mixed use)\b", "37", 55),
]
_CON_RULES_C = [(re.compile(p), c, s) for p, c, s in CON_RULES]
_OCC_RULES_C = [(re.compile(p), c, s) for p, c, s in OCC_RULES]
MOBILE_HOME_CODES = {"5", "5A", "5B"}
SINGLE_FAMILY_CODES = {"1"}
MH_OK_OCC = {"1", "2", "3", "4", "8", "25", "40", "41", "42", "43"}      # residential, lodging, office, school


class CodeBook:
    """Resolves free-text construction / occupancy descriptions to RMS / ATC codes.
    Order: edits (this session + the account profile) -> library (learned + repository seed) -> official code list -> keyword rules -> fuzzy match."""

    def __init__(self, kind: str, lib: Library, overrides: dict, unknown: str):
        self.kind = kind
        self.lib = lib
        self.ov = overrides or {}
        self.unknown = str(unknown)
        s = seed()
        ref = s["con_codes"] if kind == "con" else {c: d for c, d in s["atc"]}
        self.ref = {str(c): d for c, d in ref.items()}
        self.ref_norm = {}
        for c, d in self.ref.items():
            self.ref_norm.setdefault(norm_desc(d), c)
        self.rules = _CON_RULES_C if kind == "con" else _OCC_RULES_C
        self._cache = {}

    def label(self, code) -> str:
        code = str(code)
        if code in self.ref:
            return self.ref[code]
        for e in self.lib.d[self.kind].values():
            if e["c"] == code:
                return e["d"]
        return "Unknown" if code == self.unknown else ""

    def resolve(self, desc: str):
        """-> (code, source, confidence 0-100)"""
        nd = norm_desc(desc)
        if not nd:
            return (self.unknown, "Blank", 0)
        if nd in self._cache:
            return self._cache[nd]
        r = None
        if nd in self.ov:
            r = (str(self.ov[nd]), "Edited", 100)
        elif nd in self.lib.d[self.kind]:
            r = (self.lib.d[self.kind][nd]["c"], "Library", 100)
        elif nd in self.ref_norm:
            r = (self.ref_norm[nd], "Code list", 100)
        else:
            if nd in ("unknown", "unk", "not known", "tbd", "na", "n a"):
                r = (self.unknown, "Unknown", 0)
            if r is None:
                sing = " ".join(t[:-1] if (len(t) > 3 and t.endswith("s") and not t.endswith("ss")) else t for t in nd.split())
                for rx, code, score in self.rules:
                    if rx.search(nd) or rx.search(sing):
                        r = (code, "Rule", score)
                        break
            if r is None:
                m = difflib.get_close_matches(nd, list(self.ref_norm), n=1, cutoff=0.76)
                if m:
                    ratio = difflib.SequenceMatcher(None, nd, m[0]).ratio()
                    r = (self.ref_norm[m[0]], "Fuzzy", int(ratio * 100))
            if r is None:
                r = (self.unknown, "Unknown", 0)
        self._cache[nd] = r
        return r

    def options(self):
        def key(c):
            m = re.match(r"(\d+)(.*)", c)
            return (int(m.group(1)), m.group(2)) if m else (10 ** 6, c)
        return [f"{c} - {d}" for c, d in sorted(self.ref.items(), key=lambda kv: key(kv[0]))]


# ----------------------------------------------------------------------------------------------------------------------
# Excel binary workbooks (.xlsb): a small reader of the BIFF12 format, so no extra package is needed.
# Checked cell for cell against the pyxlsb package on a 104,000-row bordereau.
# ----------------------------------------------------------------------------------------------------------------------
_ERR = {0x00: "#NULL!", 0x07: "#DIV/0!", 0x0F: "#VALUE!", 0x17: "#REF!", 0x1D: "#NAME?", 0x24: "#NUM!", 0x2A: "#N/A", 0x2B: "#GETTING_DATA"}
_unpack_I = struct.Struct("<I").unpack_from
_unpack_d = struct.Struct("<d").unpack_from
_unpack_i = struct.Struct("<i").unpack_from


def _records(buf):
    """Yield (record_id, start, end) for a BIFF12 stream held in memory."""
    n, p = len(buf), 0
    while p < n:
        b = buf[p]
        p += 1
        rid = b
        if b & 0x80 and p < n:                     # ids are 1 or 2 bytes of 7 bits each; the high bit of the first byte means "a second byte follows"
            rid = (b & 0x7F) | ((buf[p] & 0x7F) << 7)
            p += 1
        ln, shift = 0, 0
        for _ in range(4):                         # lengths are 7 bits per byte, up to 4 bytes
            if p >= n:
                return
            b = buf[p]
            p += 1
            ln |= (b & 0x7F) << shift
            shift += 7
            if not b & 0x80:
                break
        yield rid, p, p + ln
        p += ln


def _wide(buf, p):
    """XLWideString at p -> (text, next position)."""
    (cch,) = _unpack_I(buf, p)
    p += 4
    return buf[p:p + 2 * cch].decode("utf-16-le", "replace"), p + 2 * cch


def _rk_value(raw):
    """RK number -> float. Bit 1: integer (30 bit signed) else the top 30 bits of an IEEE double; bit 0: divide by 100."""
    if raw & 2:
        i = raw >> 2
        if raw & 0x80000000:
            i -= 1 << 30
        x = float(i)
    else:
        x = struct.unpack("<d", struct.pack("<Q", (raw & 0xFFFFFFFC) << 32))[0]
    return x / 100.0 if raw & 1 else x


class XlsbBook:
    def __init__(self, data: bytes):
        self.z = zipfile.ZipFile(io.BytesIO(data))
        names = set(self.z.namelist())
        if "xl/workbook.bin" not in names:
            raise ValueError("That file is not an Excel binary workbook (.xlsb).")
        self._sst = None
        self.sheets = self._sheet_list()           # [(name, zip path)]

    def _sheet_list(self):
        rels = {}
        rp = "xl/_rels/workbook.bin.rels"
        if rp in self.z.namelist():
            txt = self.z.read(rp).decode("utf-8", "replace")
            for m in re.finditer(r"<Relationship\b[^>]*>", txt):
                t = m.group(0)
                i = re.search(r'\bId="([^"]+)"', t)
                g = re.search(r'\bTarget="([^"]+)"', t)
                if i and g:
                    rels[i.group(1)] = g.group(1)
        buf = self.z.read("xl/workbook.bin")
        out = []
        for rid, a, b in _records(buf):
            if rid == 156:                         # BrtBundleSh: state, tab id, relationship id, name
                p = a + 8
                rel, p = _wide(buf, p)
                name, p = _wide(buf, p)
                tgt = rels.get(rel, "")
                tgt = tgt.lstrip("/")
                path = tgt if tgt.startswith("xl/") else "xl/" + tgt
                if "worksheets/" in path and path in self.z.namelist():
                    out.append((name, path))
        return out

    def names(self):
        return [n for n, _ in self.sheets]

    def _shared(self):
        if self._sst is None:
            self._sst = []
            if "xl/sharedStrings.bin" in self.z.namelist():
                buf = self.z.read("xl/sharedStrings.bin")
                for rid, a, b in _records(buf):
                    if rid == 19:                  # BrtSSTItem: flags byte then the text (rich-text runs after it are ignored)
                        self._sst.append(_wide(buf, a + 1)[0])
        return self._sst

    def _path(self, sheet):
        for n, p in self.sheets:
            if n == sheet:
                return p
        raise KeyError(sheet)

    def dimension(self, sheet):
        """(rows, cols) from the sheet's dimension record - cheap, no cell parsing."""
        buf = self.z.read(self._path(sheet))
        for rid, a, b in _records(buf):
            if rid == 148:                         # BrtWsDim
                r0, r1, c0, c1 = struct.unpack_from("<IIII", buf, a)
                return r1 + 1, c1 + 1
            if rid == 145:                         # BrtBeginSheetData - past the header
                break
        return 0, 0

    def read(self, sheet, max_cols=None):
        """All cells of a sheet -> list of rows (python lists), numbers as float, text as str, blanks as None.
        Trailing columns that never hold a value are cut."""
        sst = self._shared()
        buf = self.z.read(self._path(sheet))
        rows, cur, row_i, maxc = {}, None, -1, -1
        for rid, a, b in _records(buf):
            if rid == 0:                           # BrtRowHdr
                row_i = _unpack_I(buf, a)[0]
                cur = rows.setdefault(row_i, {})
                continue
            if rid < 2 or rid > 11 or cur is None:
                continue
            col = _unpack_I(buf, a)[0]
            if max_cols is not None and col >= max_cols:
                continue
            p = a + 8                              # column (4) + style/flags (4)
            if rid == 2:                           # RK
                v = _rk_value(_unpack_I(buf, p)[0])
            elif rid == 5 or rid == 9:             # real / formula real
                v = _unpack_d(buf, p)[0]
            elif rid == 7:                         # shared string
                i = _unpack_I(buf, p)[0]
                v = sst[i] if i < len(sst) else None
            elif rid == 6 or rid == 8:             # inline / formula string
                v = _wide(buf, p)[0]
            elif rid == 4 or rid == 10:            # bool / formula bool
                v = bool(buf[p])
            elif rid == 3 or rid == 11:            # error / formula error
                v = _ERR.get(buf[p], "#ERR")
            else:                                  # 1 = blank cell
                continue
            cur[col] = v
            if col > maxc:
                maxc = col
        last = max((r for r, d in rows.items() if d), default=-1)        # formatted-but-empty rows after the data are not data
        if last < 0:
            return []
        nrows, ncols = last + 1, maxc + 1
        out = []
        for r in range(nrows):
            d = rows.get(r)
            if not d:
                out.append([None] * ncols)
            else:
                line = [None] * ncols
                for c, v in d.items():
                    line[c] = v
                out.append(line)
        return out


_XLSB_CACHE = {}


def _xlsb_rows(data: bytes, sheet: str):
    key = (len(data), hashlib.md5(data).hexdigest(), sheet)
    if _XLSB_CACHE.get("key") != key:                       # reading is the slow part, so keep the last sheet for header / sheet changes
        _XLSB_CACHE.clear()
        _XLSB_CACHE.update(key=key, rows=XlsbBook(data).read(sheet))
    return _XLSB_CACHE["rows"]


# ----------------------------------------------------------------------------------------------------------------------
# Reading the SOV
# ----------------------------------------------------------------------------------------------------------------------
def list_sheets(data: bytes, name: str):
    if name.lower().endswith((".csv", ".txt")):
        return ["(csv)"]
    if name.lower().endswith(".xlsb"):
        return XlsbBook(data).names()
    from openpyxl import load_workbook
    wb = load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    return list(wb.sheetnames)


def _read_grid(data: bytes, name: str, sheet: str) -> pd.DataFrame:
    if name.lower().endswith((".csv", ".txt")):
        for enc in ("utf-8-sig", "cp1252", "latin-1"):
            try:
                return pd.read_csv(io.BytesIO(data), header=None, dtype=str, keep_default_na=False, encoding=enc, sep=None, engine="python")
            except UnicodeDecodeError:
                continue
        raise ValueError("Could not read the CSV file.")
    if name.lower().endswith(".xlsb"):
        rows = _xlsb_rows(data, sheet)
        if not rows:
            raise ValueError("That sheet is empty.")
        return pd.DataFrame(rows, dtype=object)
    return pd.read_excel(io.BytesIO(data), sheet_name=sheet, header=None, dtype=object, engine="openpyxl", keep_default_na=False)    # keep text such as N/A: it can be meaningful (e.g. construction N/A)


def detect_header_row(grid: pd.DataFrame) -> int:
    """0-based index of the row that looks most like a header (many distinct text cells, followed by data)."""
    best, best_score = 0, -1
    for i in range(min(40, len(grid))):
        row = [cell_str(v) for v in grid.iloc[i].tolist()]
        filled = [v for v in row if v]
        if not filled:
            continue
        texty = sum(1 for v in filled if not re.fullmatch(r"[-\d.,$%/ :]+", v))
        score = texty * 2 + len(set(filled)) - (len(filled) - len(set(filled))) * 2
        if i + 1 < len(grid):
            nxt = [cell_str(v) for v in grid.iloc[i + 1].tolist()]
            score += 0.5 * sum(1 for v in nxt if v)
        if score > best_score:
            best, best_score = i, score
    return best


def grid_to_frame(grid: pd.DataFrame, header_idx: int) -> pd.DataFrame:
    hdr = [cell_str(v) for v in grid.iloc[header_idx].tolist()]
    body = grid.iloc[header_idx + 1:].copy()
    names, seen = [], {}
    for j, h in enumerate(hdr):
        h = h if h else f"UNNAMED: {j + 1}"
        h = re.sub(r"\s+", " ", h.replace("\n", " ")).strip()
        if h in seen:
            seen[h] += 1
            h = f"{h} ({seen[h]})"
        else:
            seen[h] = 1
        names.append(h)
    body.columns = names
    rownums = np.arange(header_idx + 2, header_idx + 2 + len(body))
    body = body.apply(lambda c: c.map(cell_str))
    body.insert(0, "_row", rownums)
    keep_cols = [c for c in body.columns if c == "_row" or (body[c] != "").any()]
    body = body[keep_cols]
    nonblank = (body.drop(columns="_row") != "").any(axis=1)
    return body[nonblank].reset_index(drop=True)


def read_sov(data: bytes, name: str, sheets: list, header_override: int | None = None):
    frames, info = [], []
    for sh in sheets:
        grid = _read_grid(data, name, sh)
        hi = (header_override - 1) if header_override else detect_header_row(grid)
        df = grid_to_frame(grid, hi)
        if len(sheets) > 1:
            df.insert(1, "SOV sheet", sh)
        frames.append(df)
        info.append({"sheet": sh, "header_row": hi + 1, "rows": len(df), "cols": df.shape[1] - 1})
    df = pd.concat(frames, ignore_index=True, sort=False).fillna("") if len(frames) > 1 else frames[0]
    df.insert(0, "_id", np.arange(len(df)))
    return df, info


def parse_row_list(text: str) -> set:
    out = set()
    for part in re.split(r"[,; ]+", text or ""):
        part = part.strip()
        if not part:
            continue
        m = re.fullmatch(r"(\d+)\s*-\s*(\d+)", part)
        if m:
            a, b = int(m.group(1)), int(m.group(2))
            out.update(range(min(a, b), max(a, b) + 1))
        elif part.isdigit():
            out.add(int(part))
    return out


# ----------------------------------------------------------------------------------------------------------------------
# Applying the row rules
# ----------------------------------------------------------------------------------------------------------------------
def _rule_values(W, key):
    """-> (text series, function giving the number series) for a field, or None when the SOV has no column for it."""
    if key == SUFFIX_FIELD:
        a = W.get("ACCNTNUM")
        if a is None or isinstance(a, list):
            return None
        a = uniq_map(a, lambda x: _WS.sub(" ", x.replace('"', "").replace("'", "")).strip())
        text = a.str.extract(r"^[^-]+-[^-]+-(.*)$")[0].fillna("").str.strip()
        return text, (lambda: uniq_map(text, parse_num).astype(float))
    v = W.get(key)
    if v is None:
        return None
    if isinstance(v, list):                              # fields that add up or try several columns
        text = first_nonblank(v)
        def num():
            return pd.concat([num_series(c)[0] for c in v], axis=1).sum(axis=1, min_count=1)
        return text, num
    return v, (lambda: uniq_map(v, parse_num).astype(float))


def _rule_mask(test, text, numfn, value):
    t = text.str.strip()
    u, v = t.str.upper(), str(value).strip()
    vu = v.upper()
    if test == "eq":
        return u == vu
    if test == "ne":
        return u != vu
    if test == "contains":
        return u.str.contains(re.escape(vu), regex=True)
    if test == "not_contains":
        return ~u.str.contains(re.escape(vu), regex=True)
    if test == "starts":
        return u.str.startswith(vu)
    if test == "not_starts":
        return ~u.str.startswith(vu)
    if test == "ends":
        return u.str.endswith(vu)
    if test == "not_ends":
        return ~u.str.endswith(vu)
    if test == "blank":
        return t == ""
    if test == "notblank":
        return t != ""
    if test in ("regex", "not_regex"):
        rx = re.compile(v, re.I)
        m = uniq_map(t, lambda x: bool(rx.search(x))).astype(bool)
        return m if test == "regex" else ~m
    f = parse_num(v)
    num = numfn()
    m = {"lt": num < f, "le": num <= f, "gt": num > f, "ge": num >= f}[test]
    return m.fillna(False).astype(bool)


def apply_row_rules(raw: pd.DataFrame, mapping: dict, rules):
    """Run the account's row rules in order. -> (raw with 'set' rules applied, rows deleted (bool series), one result per rule).
    A rule that cannot run (field not mapped, bad pattern) is skipped and says why - it never stops the run."""
    deleted = pd.Series(False, index=raw.index)
    results = []
    rules = [normalize_rule(r) for r in (rules or [])]
    if not rules or not len(raw):
        return raw, deleted, results
    raw = raw.copy()
    W = combine_fields(raw, mapping)
    for r in rules:
        res = {"rule": r["name"], "field": r["field"], "test": r["test"], "value": r["value"], "action": r["action"], "set_to": r["set_to"], "rows": 0, "excel_rows": [], "note": ""}
        results.append(res)
        bad = validate_row_rules([r])
        if bad:
            res["note"] = "; ".join(bad)
            continue
        got = _rule_values(W, r["field"])
        if got is None:
            res["note"] = f"{row_field_label(r['field'])} is not mapped to a column in this SOV, so the rule was skipped."
            continue
        text, numfn = got
        mask = _rule_mask(r["test"], text, numfn, r["value"]) & ~deleted
        res["rows"] = int(mask.sum())
        res["excel_rows"] = [int(x) for x in raw.loc[mask, "_row"].tolist()[:200]]
        if not mask.any():
            continue
        if r["action"] == "delete":
            deleted = deleted | mask
        else:
            cols = [c for c, k in mapping.items() if k == r["field"] and c in raw.columns]
            if FIELD_BY_KEY[r["field"]][4] == "first":
                for c in cols:
                    raw.loc[mask, c] = r["set_to"]
            else:                                        # a field built from several columns: the first carries the value, the others are cleared
                raw.loc[mask, cols[0]] = r["set_to"]
                for c in cols[1:]:
                    raw.loc[mask, c] = ""
            W = combine_fields(raw, mapping)
    return raw, deleted, results


# ----------------------------------------------------------------------------------------------------------------------
# The checks: one catalog feeds the QC, the Fix panel and the Instructions page, so they cannot drift apart.
#   fields  = what the user can edit for the affected rows (EDIT_FIELDS keys)
#   actions = one-click fixes   kinds: setting | exclude | set_field | expiry_plus_1y | fill_down | default_code | premium_once | add_rule | text_preset | goto
# ----------------------------------------------------------------------------------------------------------------------
EDIT_FIELDS = {   # key -> (label, working-table column, kind)
    "ACCNTNUM": ("Policy", "ACCNTNUM", "text"), "LOCNUM": ("Loc no.", "LOCNUM", "text"),
    "Street_Description": ("Street", "Street (SOV)", "text"), "City_Description": ("City", "City (SOV)", "text"),
    "State_Description": ("State", "State (SOV)", "text"), "Postalcode_Original": ("ZIP", "ZIP (SOV)", "text"),
    "Country Description": ("Country", "Country (SOV)", "text"), "Lat": ("Latitude", "LAT", "num"), "Long": ("Longitude", "LON", "num"),
    "Building Value": ("Building", "Building", "num"), "Content Value": ("Contents", "Contents", "num"), "BI Value": ("BI", "BI", "num"),
    "Premium": ("Premium", "Premium", "num"), "Currency": ("Currency", "Currency (SOV)", "text"),
    "Yearbuilt description": ("Year built", "Year built (SOV)", "text"), "No of stories description": ("Stories", "Stories (SOV)", "text"),
    "FloorArea_Description": ("Floor area", "Floor area (SOV)", "text"),
    "Incep_Description": ("Inception", "Inception (SOV)", "text"), "Exp_Description": ("Expiry", "Expiry (SOV)", "text"),
    "BLDGCLASS": ("Construction code", "BLDGCLASS", "code:con"), "OCCTYPE": ("Occupancy code", "OCCTYPE", "code:occ"),
}
_VALS = ["Building Value", "Content Value", "BI Value"]
_ADDR = ["Street_Description", "City_Description", "State_Description", "Postalcode_Original"]
_DATES = ["Incep_Description", "Exp_Description"]

# id: (severity, name, what it means, how to fix, editable fields, one-click actions)
CHECKS = {
    "Q01": ("Critical", "Street address or coordinates mapped",
            "No column is mapped to the street address or to latitude and longitude, so RMS cannot place the locations.",
            "Map the street address column in Review > Columns.", [], [{"kind": "goto", "label": "Go to Review", "page": "Review"}]),
    "Q02": ("Critical", "Policy number on every row", "A row has no policy number, so it cannot be grouped into the ACC file.",
            "Fill the blank from the row above (usual with merged cells in Excel), or type the policy number.", ["ACCNTNUM"],
            [{"kind": "fill_down", "label": "Fill blanks from the row above", "fields": ["ACCNTNUM"]}]),
    "Q03": ("Critical", "Location number unique within each policy", "Two rows of the same policy share a location number. RMS rejects duplicate location numbers.",
            "Renumber the locations automatically, or edit the numbers.", ["LOCNUM"],
            [{"kind": "setting", "label": "Renumber 1, 2, 3 within each policy", "set": {"locnum_mode": "sequential"}}]),
    "Q04": ("Critical", "Policy dates present and readable", "The inception or expiry date is blank or is not a date the app can read.",
            "Fill the dates from the row above, check the day/month order, or type the dates as yyyy-mm-dd.", _DATES,
            [{"kind": "fill_down", "label": "Fill blank dates from the row above", "fields": _DATES},
             {"kind": "setting", "label": "Read the SOV dates as day first (UK)", "set": {"dayfirst": True}}]),
    "Q05": ("Critical", "Expiry is after inception", "The expiry date is on or before the inception date.",
            "Correct the dates, or set the expiry to one year after the inception.", _DATES, [{"kind": "expiry_plus_1y", "label": "Set expiry to inception + 1 year"}]),
    "Q06": ("Warning", "Policy term is about 12 months", "The policy is much shorter or longer than a year. Allowed, but often a typo or a short-term policy.",
            "Check the dates. If the term is right, accept the warning.", _DATES, []),
    "Q07": ("Warning", "One inception / expiry per policy", "Rows of the same policy have different dates. The ACC file uses the first row's dates.",
            "Use the same dates on every row of the policy, or accept the warning.", _DATES, []),
    "Q08": ("Critical", "Coverage values numeric and not negative", "A building, contents or BI value is text (for example 'TBD') or negative.", "Type the correct number.", _VALS, []),
    "Q09": ("Warning", "Location has a value", "The location's total value is zero, so it adds nothing to the modelled loss.", "Type a value, or leave the row out.", _VALS,
            [{"kind": "exclude", "label": "Leave these rows out"}]),
    "Q10": ("Critical", "Rows with values but no address (totals rows?)", "These rows have a value but no address or coordinates. They are usually totals or notes and would double count the TIV.",
            "Leave them out, spread their value over the other locations, or add an address.", _ADDR,
            [{"kind": "exclude", "label": "Leave these rows out"},
             {"kind": "setting", "label": "Leave out and spread their value over the other locations", "set": {"prorate": True}}]),
    "Q11": ("Warning", "Address is geocodable (street + ZIP, or city + state)", "There is not enough to place the location. It needs a street plus ZIP, or a street plus city and state.",
            "Add the missing parts.", _ADDR, []),
    "Q12": ("Critical", "US state recognised", "The state is not a US state code or name.", "Type the 2-letter state code.", ["State_Description"], []),
    "Q13": ("Warning", "Country recognised", "The country is not recognised.", "Type the country name or 2-letter code.", ["Country Description"], []),
    "Q14": ("Warning", "US ZIP is 5 digits", "A US ZIP code is not 5 digits (for example 77521-2291).", "Cut ZIP+4 codes (77521-2291), codes with a stray hyphen (77521-) and 4-digit codes to 5 digits with one click, or use Fix all affected rows at once, or type the 5-digit ZIP.", ["Postalcode_Original"],
            [{"kind": "setting", "label": "Cut ZIP codes to 5 digits (77521-2291 becomes 77521)", "set": {"zip5": True}}]),
    "Q15": ("Warning", "PO Box addresses", "A PO Box cannot be placed on a building; it usually geocodes to the post office.",
            "Replace with the physical address if you have it, otherwise accept the warning.", _ADDR, []),
    "Q16": ("Critical", "Latitude / longitude valid", "A coordinate is out of range, is 0 / 0, or is not a number. It is ignored in the files until fixed.",
            "Correct it, or clear it so RMS geocodes the address.", ["Lat", "Long"], [{"kind": "set_field", "label": "Clear these coordinates", "fields": ["Lat", "Long"], "value": ""}]),
    "Q17": ("Info", "Coordinates supplied", "No coordinates were supplied. RMS geocodes the address when it imports.", "Nothing needed. Use Coordinates (optional) to look them up first.",
            ["Lat", "Long"], []),
    "Q18": ("Warning", "Year built plausible", "The year is before 1752, in the future, or the cell holds text with no year in it.", "Type a 4-digit year, or set it to unknown.",
            ["Yearbuilt description"], [{"kind": "set_field", "label": "Set to unknown", "fields": ["Yearbuilt description"], "value": ""}]),
    "Q19": ("Info", "Year built known", "The year built is unknown. It is written as the unknown year in Settings.", "Add the year if you have it.", ["Yearbuilt description"], []),
    "Q20": ("Critical", "Stories 160 or fewer", "The number of stories is higher than any building in the world.", "Correct the number.", ["No of stories description"],
            [{"kind": "set_field", "label": "Set to unknown", "fields": ["No of stories description"], "value": ""}]),
    "Q21": ("Warning", "Stories 25 or fewer", "More than 25 stories is unusual.", "Check the number. If it is right, accept the warning.", ["No of stories description"], []),
    "Q22": ("Critical", "Floor area 15 million sq ft or less", "The floor area is larger than any single building.", "Check the unit (sq ft, not sq m or acres).", ["FloorArea_Description"],
            [{"kind": "set_field", "label": "Set to unknown", "fields": ["FloorArea_Description"], "value": ""}]),
    "Q23": ("Warning", "Construction mapped to an RMS code", "These locations have no construction match, so RMS uses the unknown code and the modelled loss is less reliable.",
            "Pick a code per row, or set them all to one code.", ["BLDGCLASS"], [{"kind": "default_code", "label": "Set all of these to", "field": "BLDGCLASS"}]),
    "Q24": ("Warning", "Occupancy mapped to an ATC code", "These locations have no occupancy match, so RMS uses the unknown code.", "Pick a code per row, or set them all to one code.",
            ["OCCTYPE"], [{"kind": "default_code", "label": "Set all of these to", "field": "OCCTYPE"}]),
    "Q25": ("Info", "Location name 100 characters or fewer", "The location name is longer than 100 characters and is trimmed.", "Nothing needed.", [], []),
    "Q26": ("Warning", "Computed TIV matches TIV stated in the SOV", "The total of the value columns differs from the SOV's own TIV column by more than 0.5%.",
            "Check which value columns are mapped, or the values.", _VALS, []),
    "Q27": ("Warning", "Premium not negative", "The premium is negative - usually a cancellation or an endorsement that returned premium, so it is not a positive premium for the policy.",
            "Set the negative premium to 0, or delete those rows. Either is saved as a row rule with the account, so it is applied every time.", ["Premium"],
            [{"kind": "add_rule", "label": "Set negative premiums to 0 (saved as a row rule)", "rule": RULE_NEG_ZERO},
             {"kind": "add_rule", "label": "Delete rows with a negative premium (saved as a row rule)", "rule": RULE_NEG_DELETE}]),
    "Q28": ("Warning", "Policy number 20 characters or fewer", "The policy number is long and may be truncated by RMS.", "Shorten it if you can.", ["ACCNTNUM"], []),
    "Q29": ("Warning", "Only a BI value (no building or contents)", "The location has business income but no property value.", "Check the values.", _VALS, []),
    "Q30": ("Warning", "Mobile home TIV over $5m", "A mobile home above $5m is unusual.", "Check the construction and the values.", ["BLDGCLASS"] + _VALS, []),
    "Q31": ("Warning", "Mobile home with an unusual occupancy", "Mobile homes are normally residential, lodging, office or school.", "Check the construction and occupancy.", ["BLDGCLASS", "OCCTYPE"], []),
    "Q32": ("Warning", "Single-family building over $2m", "A single-family home above $2m is unusual.", "Check the occupancy and the values.", ["OCCTYPE"] + _VALS, []),
    "Q33": ("Warning", "Single-family with more than 5 stories", "A single-family home that tall is unusual.", "Check the occupancy and the stories.", ["OCCTYPE", "No of stories description"], []),
    "Q34": ("Warning", "Caribbean state (PR, VI) with country US", "Puerto Rico and the US Virgin Islands have their own country codes in RMS.", "Let the app set the country to PR or VI.",
            ["Country Description"], [{"kind": "setting", "label": "Set the country to PR / VI automatically", "set": {"fix_territories": True}}]),
    "Q36": ("Warning", "Policy suffix has a deductible in the account's table",
            "The suffix at the end of the policy number (for example PD1) is not in the account's deductible table, so these locations get a deductible of 0.",
            "Add the suffix to the table under Assumptions (Deductible by policy suffix); it is saved to the account as soon as you apply it.", [], [{"kind": "goto", "label": "Go to Review", "page": "Review"}]),
    "Q37": ("Warning", "Premium larger than the policy's value",
            "The premium of these policies, added up over their rows, is bigger than the total value of all their locations. This usually means a policy-level premium has been repeated "
            "on every row of the policy, so the account's premium is overstated when the rows are added up.",
            "Count the premium once per policy (the first row keeps it, the repeats are set to 0), or correct the premium row by row.", ["Premium"],
            [{"kind": "premium_once", "label": "Count the premium once per policy"}]),
    "Q38": ("Warning", "Currency recognised", "The currency is not a 3-letter code (such as USD) and is not a symbol or name the app knows ($, £, Pounds ...). The account's currency was used for these rows.",
            "Type the 3-letter currency code, or use the account's currency.", ["Currency"], [{"kind": "set_field", "label": "Use the account's currency for these rows", "fields": ["Currency"], "value": ""}]),
    "Q39": ("Critical", "At least one row is left", "Every row of the SOV was removed - by a row rule, by 'Exclude Excel rows', by a totals / duplicate / no-address clean-up, or because the header row is wrong. There is nothing to export.",
            "Check the row rules and the 'Exclude Excel rows' list on Review, and the header row on Upload. A row rule that matches every row (for example 'Remove non-PD policies' on a SOV with no PD suffix) is the usual cause.", [],
            [{"kind": "goto", "label": "Go to Review", "page": "Review"}]),
    "Q40": ("Info", "Names and addresses: letters, numbers and spaces only",
            "A location name, street, city, county or account name holds a character other than a letter, number or space (a comma, hyphen, &, apostrophe, accent ...). The Excel tool failed these; RMS takes them, "
            "but they are the usual cause of mismatches between systems.",
            "Apply a text rule: 'Letters, numbers and spaces only' cleans all five fields in one click. Policy numbers are never changed.", [],
            [{"kind": "text_preset", "label": "Apply 'Letters, numbers and spaces only' to names and addresses (saved as text rules)", "preset": "Letters, numbers and spaces only (names and addresses)"}]),
    "Q41": ("Warning", "Account / insured name 60 characters or fewer", "The account (insured) name is longer than 60 characters. The Excel tool failed these; RMS can reject or cut them.",
            "Cut the name to 60 characters at a whole word. It is saved as a text rule with the account.", [],
            [{"kind": "text_preset", "label": "Cut the account name to 60 characters at a whole word (saved as a text rule)", "preset": "Insured / account name at most 60 characters"}]),
    "Q35": ("Warning", "Top 10 locations by TIV are complete", "The ten biggest locations drive the loss. They should have construction, occupancy, year, stories, floor area and coordinates.",
            "Fill in what is missing for these ten.", ["BLDGCLASS", "OCCTYPE", "Yearbuilt description", "No of stories description", "FloorArea_Description", "Lat", "Long"], []),
}


CHECKS = dict(sorted(CHECKS.items()))


def apply_edits(raw: pd.DataFrame, mapping: dict, edits: dict | None, S: dict):
    """Row-level corrections and fill-down are applied to a copy of the SOV, so everything downstream just sees the fixed data.
    -> raw2, mapping2, log (for the workbook), code_edits (construction / occupancy overrides by row id)"""
    raw = raw.copy()
    mapping = dict(mapping)
    log, code_edits = [], {}
    for fk in S.get("fill_down") or []:
        cols = [c for c, k in mapping.items() if k == fk and c in raw.columns]
        if cols:
            c = cols[0]
            raw[c] = raw[c].replace("", np.nan).ffill().fillna("")
    if not edits:
        return raw, mapping, log, code_edits
    pos = {int(i): j for j, i in enumerate(raw["_id"])}
    for rid, d in edits.items():
        j = pos.get(int(rid))
        if j is None:
            continue
        row_no = int(raw["_row"].iat[j])
        for fk, val in d.items():
            val = "" if val is None else str(val)
            if fk in ("BLDGCLASS", "OCCTYPE"):
                code_edits.setdefault(int(rid), {})[fk] = val
                log.append({"Excel row": row_no, "Field": EDIT_FIELDS[fk][0], "SOV value": "", "New value": val})
                continue
            if fk not in FIELD_BY_KEY:
                continue
            cols = [c for c, k in mapping.items() if k == fk and c in raw.columns]
            if not cols:
                nc = f"[edit] {FIELD_BY_KEY[fk][1]}"
                if nc not in raw.columns:
                    raw[nc] = ""
                mapping[nc] = fk
                cols = [nc]
            old = " | ".join(v for v in (raw[c].iat[j] for c in cols) if v)
            raw.iat[j, raw.columns.get_loc(cols[0])] = val
            if FIELD_BY_KEY[fk][4] in ("sum", "join", "list"):
                for c in cols[1:]:
                    raw.iat[j, raw.columns.get_loc(c)] = ""
            log.append({"Excel row": row_no, "Field": FIELD_BY_KEY[fk][1], "SOV value": old, "New value": val})
    return raw, mapping, log, code_edits


# ----------------------------------------------------------------------------------------------------------------------
# The cleansing engine
# ----------------------------------------------------------------------------------------------------------------------
def numstr(s: pd.Series) -> pd.Series:
    def f(v):
        if v is None or v != v:
            return ""
        if abs(v - round(v)) < 1e-9:
            return str(int(round(v)))
        return f"{v:.6f}".rstrip("0").rstrip(".")
    return uniq_map(s.astype(float), f)


def _datestr(s: pd.Series, fmt: str) -> pd.Series:
    return s.dt.strftime(fmt).fillna("")


def combine_fields(raw: pd.DataFrame, mapping: dict) -> dict:
    by_key = {}
    for col, key in mapping.items():
        if key and col in raw.columns and key in FIELD_BY_KEY:
            by_key.setdefault(key, []).append(col)
    W = {}
    street_cols = by_key.get("Street_Description") or []
    for key, cols in by_key.items():
        comb = FIELD_BY_KEY[key][4]
        if comb == "first" and len(cols) > 1 and street_cols and key in ("City_Description", "State_Description", "Postalcode_Original", "County_Description", "Country Description"):
            def fam(c, s0=canon_key(street_cols[0])):          # two columns for the same address part: use the one in the street's column family
                a = canon_key(c)
                n_ = 0
                while n_ < min(len(a), len(s0)) and a[n_] == s0[n_]:
                    n_ += 1
                return -n_
            cols = sorted(cols, key=fam)
        ser = [raw[c] for c in cols]
        if comb == "first":
            W[key] = first_nonblank(ser)
        elif comb == "join":
            s = ser[0]
            for t in ser[1:]:
                s = (s + " " + t).str.strip()
            W[key] = s
        else:
            W[key] = ser
    return W


def geo_key_series(street, city, statec, zipc, cntry):
    return (street + "|" + city + "|" + statec + "|" + zipc + "|" + cntry).str.upper()


def _acc_series(raw, W, project):
    if "ACCNTNUM" in W:
        s = uniq_map(W["ACCNTNUM"], lambda x: _WS.sub(" ", x.replace('"', "").replace("'", "")).strip())
    else:
        nm = re.sub(r"[^A-Za-z0-9_-]+", "_", project.get("name", "") or "ACCOUNT").strip("_") or "ACCOUNT"
        s = pd.Series([nm] * len(raw), index=raw.index)
    return s


def _values(W, key, n):
    """-> (float series NaN-free sum, any-nonblank series, bad-number series)"""
    cols = W.get(key)
    if not cols:
        z = pd.Series(np.zeros(n), dtype=float)
        return z, pd.Series(False, index=range(n)), pd.Series(False, index=range(n))
    tot = pd.Series(np.zeros(n), dtype=float)
    anyv = pd.Series(False, index=range(n))
    bad = pd.Series(False, index=range(n))
    for c in cols:
        v, b = num_series(c)
        tot = tot + v.fillna(0.0)
        anyv = anyv | v.notna()
        bad = bad | b
    return tot, anyv, bad


def _single_num(W, key, n):
    if key not in W:
        return pd.Series(np.nan, index=range(n)), pd.Series(False, index=range(n))
    return num_series(W[key])


def exclusion_flag(W, key, n, blank_covered: bool, extra_tokens=()):
    """True where the peril is EXCLUDED for the location."""
    if key not in W:
        return None
    u = W[key].str.upper().str.strip()
    ex = u.isin(EXCLUDED_TOKENS | {str(t).upper().strip() for t in extra_tokens})
    if not blank_covered:
        ex = ex | (u == "")
    return ex


def _join_us(a: pd.Series, b: pd.Series) -> pd.Series:
    """a + '_' + b, but only where both are non-blank."""
    return (a + "_" + b).where((a != "") & (b != ""), a + b)


def _empty_build(raw, raw_src, mapping_src, S, project, lib, ov, removed, n_raw, total_rows, rule_res, edit_log, n_user_excluded, n_dups, n_nonmod, t0):
    """Every row was removed. Return a complete, empty result with a critical check that says why - nothing downstream has to cope with zero rows."""
    Ws = combine_fields(raw_src, mapping_src)
    sv = []
    for k in ("Building Value", "Content Value", "BI Value"):
        v_, _, _ = _values(Ws, k, n_raw)
        v_.index = raw_src.index
        sv.append(v_)
    tot_mask = raw["_row"].isin(total_rows) & (raw["_row"].isin(removed["totals"]) | raw["_row"].isin(removed["user"]))
    sov_tiv = float((sv[0] + sv[1] + sv[2])[~tot_mask].sum())
    prem0 = pd.Series(np.zeros(n_raw), index=raw_src.index)
    for c_ in (Ws.get("Premium") or []):
        v_, _ = num_series(c_)
        prem0 = prem0 + (v_.abs() if S["premium_abs"] else v_).fillna(0)
    n_sov = n_raw - int(tot_mask.sum())
    reasons, items = [], []
    for rr in rule_res:
        if rr["note"]:
            reasons.append(f"Row rule '{rr['rule']}' was not applied: {rr['note']}")
        elif rr["rows"] and rr["action"] == "delete":
            reasons.append(f"{rr['rows']} row(s) deleted by the row rule '{rr['rule']}'.")
            items.append((reasons[-1], ("rows",)))
    if n_user_excluded:
        reasons.append(f"{n_user_excluded} row(s) excluded by you.")
        items.append((reasons[-1], ("rows",)))
    if not items:
        items.append(("Every row was removed.", ("rows",)))
    reasons.append("No rows are left.")
    text_cols = ["_id", "_row", "Sheet", "ACCNTNUM", "LOCNUM", "LOCNAME", "Street (SOV)", "City (SOV)", "State (SOV)", "ZIP (SOV)", "Country (SOV)", "Construction (SOV)", "Construction source",
                 "Occupancy (SOV)", "Occupancy source", "Year built (SOV)", "Stories (SOV)", "Floor area (SOV)", "Inception (SOV)", "Expiry (SOV)", "Currency (SOV)", "Currency", "ST", "ZIP", "CTRY",
                 "Geocode level", "BLDGCLASS", "OCCTYPE", "Issues"]
    num_cols = ["Building", "Contents", "BI", "TIV", "% of TIV", "Premium", "LAT", "LON", "Year built", "Stories", "Floor area", "NUMBLDGS", "Limit"]
    work = pd.DataFrame({**{c: pd.Series([], dtype=object) for c in text_cols}, **{c: pd.Series([], dtype=float) for c in num_cols},
                         "inc": pd.Series([], dtype="datetime64[ns]"), "exp": pd.Series([], dtype="datetime64[ns]")})
    qc_rows = []
    for cid, (sev, nm, _h, how, _f, _a) in CHECKS.items():
        fail = cid == "Q39"
        qc_rows.append({"ID": cid, "Check": nm, "Severity": sev, "Status": "FAIL" if fail else ("OFF" if cid in set(S.get("skip_checks") or []) else "PASS"), "Rows": n_raw if fail else 0,
                        "Example rows": "", "Note": how if fail else ""})
    pol = pd.DataFrame({c: pd.Series([], dtype=object) for c in ["ACCNTNUM", "inc", "exp", "name", "lob", "lob_raw", "cur"] + ["cov_" + p for p, _, _ in PERILS]} |
                       {"prem": pd.Series([], dtype=float), "locs": pd.Series([], dtype=int)})
    tables = {k: pd.DataFrame(columns=["desc", "code", "src", "locs", "tiv", "conf", "label", "nd"]) for k in ("con", "occ")}
    tables["sec_unmapped"] = pd.DataFrame(columns=["modifier", "desc", "locs"])
    recon = {"SOV rows": n_sov, "Cleansed rows": 0, "Row difference": n_sov, "SOV TIV (mapped value columns)": sov_tiv, "Cleansed TIV": 0.0, "TIV difference": -sov_tiv, "Prorated TIV": 0.0,
             "Prorated %": 0.0, "Blanket TIV": 0.0, "Reasons": " ".join(reasons), "Reason items": items, "Row rules": rule_res, "Text cleaning": [], "Policies": 0, "Currency": S["currency"], "Building": 0.0, "Contents": 0.0, "BI": 0.0,
             "Limits/deductibles from SOV": False, "Removed rows": removed}
    control = {"raw_rows": int(n_raw), "totals_rows": int(tot_mask.sum()), "sov_rows": int(n_sov), "sov_policies": 0, "sov_tiv": sov_tiv, "sov_premium": float(prem0[~tot_mask].sum()),
               "cleansed_policies": 0, "cleansed_premium": 0.0, "no_policy_rows": 0}
    books = {"con": CodeBook("con", lib, ov.get("con", {}), S["unknown_con"]), "occ": CodeBook("occ", lib, ov.get("occ", {}), S["unknown_occ"])}
    return {"work": work, "loc": pd.DataFrame(columns=LOC_ALL, dtype=object), "acc": pd.DataFrame(columns=ACC_ALL, dtype=object), "pol": pol, "qc": pd.DataFrame(qc_rows), "issues": {"Q39": []},
            "recon": recon, "control": control, "sec_used": {}, "tables": tables, "edit_log": edit_log, "books": books, "covered": {p: 0 for p, _, _ in PERILS}, "seconds": round(time.time() - t0, 2),
            "n_nonmod_rows": n_nonmod, "total_rows": total_rows, "settings": S, "default_codes": bool(S["use_default_codes"]), "empty": True}


def build(raw: pd.DataFrame, mapping: dict, S: dict, project: dict, lib: Library, overrides: dict | None = None, edits: dict | None = None) -> dict:
    t0 = time.time()
    ov = overrides or {}
    S = {**DEFAULTS, **(S or {})}
    skip = set(S.get("skip_checks") or [])
    if "_id" not in raw.columns:
        raw = raw.assign(_id=np.arange(len(raw)))
    raw_src, mapping_src = raw, mapping                      # the SOV exactly as received: the SOV figures never include your corrections or fill-down
    raw, mapping, edit_log, code_edits = apply_edits(raw, mapping, edits, S)
    n_raw = len(raw)
    raw, rule_del, rule_res = apply_row_rules(raw, mapping, S.get("row_rules"))      # row rules: delete a row or change a value, before anything else

    # ---- 0. rows removed before anything else (user list, duplicates, totals, non-modellable) -------------------------
    W0 = combine_fields(raw, mapping)
    excl = parse_row_list(S.get("exclude_rows", ""))
    keep = ~raw["_row"].isin(excl)
    n_user_excluded = int((~keep).sum())
    removed = {"user": sorted(int(x) for x in raw.loc[~keep, "_row"]), "dups": [], "nonmod": [], "totals": [], "rules": sorted(int(x) for x in raw.loc[rule_del & keep, "_row"])}
    keep = keep & ~rule_del
    n_dups = 0
    if S["drop_duplicates"]:
        keys = [raw[c] for c in raw.columns if c not in ("_row", "_id", "SOV sheet")]
        dup = pd.concat(keys, axis=1).duplicated(keep="first") if keys else pd.Series(False, index=raw.index)
        dup = dup & keep
        n_dups = int(dup.sum())
        removed["dups"] = sorted(int(x) for x in raw.loc[dup, "_row"])
        keep = keep & ~dup

    def _has(k):
        return W0[k] != "" if k in W0 and isinstance(W0[k], pd.Series) else pd.Series(False, index=raw.index)
    lat0, _ = _single_num(W0, "Lat", n_raw)
    lon0, _ = _single_num(W0, "Long", n_raw)
    lat0.index = lon0.index = raw.index
    has_geo = lat0.notna() & lon0.notna() & ((lat0 != 0) | (lon0 != 0))
    has_addr = _has("Street_Description") & (_has("Postalcode_Original") | (_has("City_Description") & _has("State_Description")))
    nonmod = ~(has_geo | has_addr)
    bv0, _, _ = _values(W0, "Building Value", n_raw)
    cv0, _, _ = _values(W0, "Content Value", n_raw)
    iv0, _, _ = _values(W0, "BI Value", n_raw)
    lim0, _ = _single_num(W0, "Limit", n_raw)
    for s_ in (bv0, cv0, iv0, lim0):
        s_.index = raw.index
    # totals-row detector: no address, and either says "total" or has no policy number and a value
    acc_in = W0["ACCNTNUM"] if "ACCNTNUM" in W0 else pd.Series("", index=raw.index)
    txt_cols = [c for c in raw.columns if c not in ("_row", "_id", "SOV sheet")]
    says_total = pd.Series(False, index=raw.index)
    for c_ in txt_cols:                                                    # column by column: vectorised, no per-row work
        says_total |= raw[c_].str.contains(r"\b(?:grand|sub)?\s*totals?\b", case=False, regex=True)
    fixed_vals = S["value_mode"] == "fixed"
    has_value0 = ((bv0 + cv0 + iv0) > 0) | (S["limit_as_building"] & (lim0 > 0))
    cand = nonmod & ((has_value0 & (not fixed_vals)) | says_total) & ((acc_in == "") | says_total)
    total_rows = [int(x) for x in raw.loc[cand, "_row"]]
    if S.get("auto_totals", True) and total_rows:
        is_tot = raw["_row"].isin(total_rows) & keep
        removed["totals"] = sorted(int(x) for x in raw.loc[is_tot, "_row"])
        keep = keep & ~raw["_row"].isin(total_rows)
    n_tot = len(removed["totals"])
    dropped_vals = {"b": 0.0, "c": 0.0, "i": 0.0}
    n_nonmod = 0
    if S["prorate"]:
        drop = keep & nonmod
        n_nonmod = int(drop.sum())
        dropped_vals = {"b": float(bv0[drop].sum()), "c": float(cv0[drop].sum()), "i": float(iv0[drop].sum())}
        removed["nonmod"] = sorted(int(x) for x in raw.loc[drop, "_row"])
        keep = keep & ~drop

    R = raw[keep].reset_index(drop=True)
    n = len(R)
    if n == 0:
        return _empty_build(raw, raw_src, mapping_src, S, project, lib, ov, removed, n_raw, total_rows, rule_res, edit_log, n_user_excluded, n_dups, n_nonmod, t0)
    W = combine_fields(R, mapping)
    blank = pd.Series([""] * n, index=R.index)

    def g(k):
        return W[k] if k in W and isinstance(W[k], pd.Series) else blank

    tx_rules, tx_reps = {}, {}
    for r_ in S.get("text_rules") or []:                      # text cleaning rules: a rule that cannot work is skipped; the first rule of a field wins
        r_ = normalize_text_rule(r_)
        if not validate_text_rules([r_]) and r_["field"] not in tx_rules:
            tx_rules[r_["field"]] = r_

    def txc(field, ser):
        """The SOV text of a field through the account's text rule (unchanged when there is no rule). The policy number and the location number never come through here."""
        r_ = tx_rules.get(field)
        if r_ is None:
            return ser
        out_, rep_ = clean_text_series(ser, r_)
        if field not in tx_reps or rep_["rows"] > tx_reps[field]["rows"]:
            tx_reps[field] = rep_
        return out_
    star_mask = pd.Series(False, index=R.index)
    # ---- 1. identifiers -----------------------------------------------------------------------------------------------
    acc = _acc_series(R, W, project)
    acc_missing = (acc == "") if "ACCNTNUM" in W else pd.Series(False, index=R.index)
    seq = acc.groupby(acc).cumcount() + 1
    if S["locnum_mode"] == "policy":
        locnum = acc.copy()
    elif S["locnum_mode"] == "global":
        locnum = pd.Series(np.arange(1, n + 1), index=R.index).astype(str)
    elif "LOCNUM" in W and S["locnum_mode"] == "auto":
        loc_in = uniq_map(W["LOCNUM"], lambda x: _WS.sub(" ", x).strip())
        locnum = loc_in.where(loc_in != "", seq.astype(str))
    else:
        locnum = seq.astype(str)
    if S.get("locnum_prefix"):
        locnum = S["locnum_prefix"] + locnum
    dup_loc = pd.DataFrame({"a": acc, "l": locnum}).duplicated(keep=False)
    locname_raw = g("Location Name description")
    light = S.get("address_clean") == "light"
    lnm = txc("LOCNAME", locname_raw) if "LOCNAME" in tx_rules else uniq_map(locname_raw, (lambda x: x.strip()) if light else clean_text)
    mode = S.get("locname_mode", "sov")
    loc_txt = lnm if mode in ("sov", "prefix") else blank                      # the SOV text that ends up in the location name (for the text checks)
    if mode == "insured":
        ins = txc("LOCNAME", g("ACCNTNAME")) if "LOCNAME" in tx_rules else uniq_map(g("ACCNTNAME"), lambda x: _WS.sub(" ", strip_accents(x)).strip())
        loc_txt = ins
        locname = ins.where(ins != "", locnum)
    elif mode == "policy":
        locname = acc.copy()
    elif mode == "locnum":
        locname = locnum.copy()
    elif mode == "prefix":
        locname = (locnum + "_" + lnm).where(lnm != "", locnum)
    else:
        locname = lnm.where(lnm != "", locnum)
    if S.get("locname_star_fallback"):
        star = locname_raw.str.contains("*", regex=False)
        star_mask = star
        locname = locname.where(~star, acc + locnum)
    locname = locname.str[:LOCNAME_MAX]
    if "LOCNAME" in tx_rules and tx_rules["LOCNAME"]["max_len"] > 0:         # the maximum length applies to the finished location name (number_name, ...), not only to the SOV text
        locname = clean_text_series(locname, {"field": "LOCNAME", "max_len": tx_rules["LOCNAME"]["max_len"], "cut": tx_rules["LOCNAME"]["cut"]})[0]
    if S.get("acc_name_mode") == "first_locname":                               # the ACC account name: the first location's name, or the SOV's insured name
        acc_name_src = locname
        if "ACCNTNAME" in tx_rules:                                              # a name built from the policy number (the VIN fallback) keeps it
            acc_name_src = txc("ACCNTNAME", locname).where(~star_mask, locname)
    else:
        acc_name_src = txc("ACCNTNAME", g("ACCNTNAME")) if "ACCNTNAME" in tx_rules else g("ACCNTNAME")

    # ---- 2. dates ----------------------------------------------------------------------------------------------------
    inc, inc_bad = date_series(g("Incep_Description"), S["dayfirst"])
    exp, exp_bad = date_series(g("Exp_Description"), S["dayfirst"])
    if int(S.get("exp_default_days") or 0):
        exp = exp.where(~(exp.isna() & ~exp_bad & (g("Exp_Description") == "")), inc + pd.Timedelta(days=int(S["exp_default_days"])))
    for key, attr in (("inception", "inc"), ("expiry", "exp")):
        d = pd.to_datetime(project.get(key) or None, errors="coerce")
        if pd.notna(d):
            if attr == "inc":
                inc = inc.fillna(d)
            else:
                exp = exp.fillna(d)

    # ---- 3. values ---------------------------------------------------------------------------------------------------
    b, b_any, b_bad = _values(W, "Building Value", n)
    c, c_any, c_bad = _values(W, "Content Value", n)
    bi, bi_any, bi_bad = _values(W, "BI Value", n)
    lim, lim_bad = _single_num(W, "Limit", n)
    bad_vals = b_bad | c_bad | bi_bad
    neg_vals = (b < 0) | (c < 0) | (bi < 0)
    limit_used = pd.Series(False, index=R.index)
    if fixed_vals:
        b = pd.Series(float(S["fixed_value"]), index=R.index)
        c = pd.Series(0.0, index=R.index)
        bi = pd.Series(0.0, index=R.index)
        bad_vals = pd.Series(False, index=R.index)
        neg_vals = bad_vals
    elif S["limit_as_building"]:
        m = ((b + c + bi) == 0) & (lim > 0)
        b = b.where(~m, lim)
        limit_used = m
    zdef = float(S.get("value_zero_default") or 0)
    zero_default_n = 0
    if zdef > 0 and not fixed_vals:
        zero_val = (b + c + bi) <= 0                      # zero, blank or text such as '-' : use the default value
        zero_default_n = int(zero_val.sum())
        b = b.where(~zero_val, zdef)
        bad_vals = bad_vals & ~zero_val
    if S["prorate"] and n:
        for ser, k in ((b, "b"), (c, "c"), (bi, "i")):
            dv = dropped_vals[k]
            if dv:
                tot = ser.sum()
                ser += (ser / tot * dv) if tot > 0 else dv / n
    blanket_added = 0.0
    bam = float(S.get("blanket_amt") or 0)
    if bam > 0 and n:
        vals = {"Building": b, "Contents": c, "BI": bi}
        basis = vals.get(S.get("blanket_basis"), b)
        tot = basis.sum()
        add_ = (bam * basis / tot) if tot > 0 else pd.Series(bam / n, index=R.index)
        vals.get(S.get("blanket_on"), b).__iadd__(add_)
        blanket_added = bam
    tiv = b + c + bi
    tiv_total = float(tiv.sum())
    tiv_pct = (tiv / tiv_total * 100).round(2) if tiv_total else tiv * 0.0
    tiv_stated, _ = _single_num(W, "TIV_Description", n)

    # ---- 4. address --------------------------------------------------------------------------------------------------
    sd = seed()

    def ctext(x, strip_units=False):
        if light:                                   # keep the text exactly as in the SOV (only control characters go)
            return "".join(ch for ch in x if ch.isprintable()).strip()
        return clean_text(x, strip_units)
    street = txc("STREETNAME", g("Street_Description")) if "STREETNAME" in tx_rules else uniq_map(g("Street_Description"), lambda x: ctext(x, S["strip_unit_words"]))
    street_raw = g("Street_Description")
    pobox = street_raw.map(lambda x: bool(_PO_BOX.search(x))) if n else pd.Series(dtype=bool)
    city = txc("CITY", g("City_Description")) if "CITY" in tx_rules else uniq_map(g("City_Description"), ctext)
    if S.get("city_digit_blank"):
        city = city.where(~city.str[:1].str.isdigit(), "")
    county = (uniq_map(txc("COUNTY", g("County_Description")), lambda x: re.sub(r"\s+County$", "", x, flags=re.I)) if "COUNTY" in tx_rules
              else uniq_map(g("County_Description"), lambda x: re.sub(r"\s+County$", "", ctext(x), flags=re.I)))
    zip_in = g("Postalcode_Original")
    zraw = uniq_map(zip_in, lambda x: clean_text(x).upper())

    def country_code(x):
        x = clean_text(x)
        if not x:
            return ""
        if len(x) <= 3 and x.upper() in sd["country_iso"]:
            return x.upper()
        c_ = sd["country_name"].get(x.lower())
        return c_ or "?" + x
    cntry = uniq_map(g("Country Description"), country_code)
    ca_zip = zraw.map(lambda z: bool(_CA_POSTAL.match(z)))
    cntry = cntry.where(cntry != "", pd.Series(np.where(ca_zip, "CA", S["country_default"].upper()), index=R.index))
    country_unres = cntry.str.startswith("?")
    cntry = cntry.where(~country_unres, cntry.str[1:])

    def state_code(x):
        x = clean_text(x)
        if not x:
            return ""
        u = x.upper()
        if len(u) == 2 and u in sd["state_code"]:
            return u
        return sd["state_name"].get(x.lower(), "")
    st_in = g("State_Description")
    statec = uniq_map(st_in, state_code)
    state_unres = (statec == "") & (st_in != "") & (cntry == "US")
    statec = statec.where(statec != "", uniq_map(st_in, lambda x: clean_text(x)[:2].upper() if len(clean_text(x)) == 2 else ""))
    if S["fix_territories"]:
        cntry = cntry.where(~(statec.isin(["PR", "VI"]) & (cntry == "US")), statec)

    def zip_us(x):
        if not x:
            return x
        d = re.sub(r"\s", "", x)
        if d in ("99999", "00000"):
            return ""
        return us_zip5(d) if S["zip5"] else d
    zipc = pd.Series(np.where(cntry == "US", zraw.map(zip_us) if n else zraw, zraw), index=R.index)
    zip_bad = (cntry == "US") & (zipc != "") & ~zipc.str.fullmatch(r"\d{5}")

    lat, lat_bad = _single_num(W, "Lat", n)
    lon, lon_bad = _single_num(W, "Long", n)
    lat.index = lon.index = R.index
    geo_range_bad = (lat.notna() & ((lat < -90) | (lat > 90))) | (lon.notna() & ((lon < -180) | (lon > 180)))
    zero_geo = lat.notna() & lon.notna() & (lat == 0) & (lon == 0)
    lat = lat.where(~(geo_range_bad | zero_geo))
    lon = lon.where(~(geo_range_bad | zero_geo))
    lat = lat.where(lon.notna())
    lon = lon.where(lat.notna())
    geo_level = pd.Series(np.where(lat.notna(), "USER_DEFINED", ""), index=R.index)
    geo_keys = geo_key_series(street, city, statec, zipc, cntry)
    if n and lib.d["geo"]:
        miss = lat.isna() & (street != "")
        if miss.any():
            hits = geo_keys[miss].map(lambda k: lib.d["geo"].get(k))
            hits = hits[hits.notna()]
            if len(hits):
                lat.loc[hits.index] = [h[0] for h in hits]
                lon.loc[hits.index] = [h[1] for h in hits]
                geo_level.loc[hits.index] = [h[2] for h in hits]

    # ---- 5. building attributes --------------------------------------------------------------------------------------
    bmin = int(S.get("bldgs_min", 1))
    nb = uniq_map(g("No of Buildings description"), lambda x: parse_bldgs(x, bmin)).astype(int) if "No of Buildings description" in W else pd.Series(1, index=R.index)
    st_ = pd.to_numeric(uniq_map(g("No of stories description"), parse_stories), errors="coerce")
    stories = st_.fillna(0).astype(int)
    yr = pd.to_numeric(uniq_map(g("Yearbuilt description"), parse_year), errors="coerce")
    yr_in = g("Yearbuilt description")
    if int(S["year_cap"] or 0) > 0:
        yr = yr.where(~(yr > int(S["year_cap"])), int(S["year_cap"]))
    yrup = pd.to_numeric(uniq_map(g("YearUpgrade description"), parse_year), errors="coerce")
    area = pd.to_numeric(uniq_map(g("FloorArea_Description"), parse_area), errors="coerce").astype(float)

    unk_year = None
    if int(S.get("unknown_year_offset") or 0) and inc.notna().any():
        unk_year = str(int(inc.dt.year.max()) - int(S["unknown_year_offset"]))

    def yfmt(sv):
        if not sv and unk_year:
            return unk_year if S["year_format"] == "year" else f"01/01/{unk_year}"
        if not sv:
            return S["unknown_year"] if S["year_format"] == "year" else "01/01/9999"
        return sv if S["year_format"] == "year" else f"01/01/{sv}"
    yearbuilt = uniq_map(yr.map(lambda v: "" if pd.isna(v) else str(int(v))), yfmt) if n else blank
    yearupg = uniq_map(yrup.map(lambda v: "" if pd.isna(v) else str(int(v))), lambda sv: "" if not sv else (sv if S["year_format"] == "year" else f"01/01/{sv}")) if n else blank

    # ---- 6. construction & occupancy codes -----------------------------------------------------------------------------
    books = {"con": CodeBook("con", lib, ov.get("con", {}), S["unknown_con"]), "occ": CodeBook("occ", lib, ov.get("occ", {}), S["unknown_occ"])}
    code_out, desc_out, src_out = {}, {}, {}
    for kind, key in (("con", "Construction Description"), ("occ", "Occupancy Description")):
        cols = W.get("Construction Description" if (kind == "occ" and S.get("occ_from_con")) else key) or []
        cb = books[kind]
        code = pd.Series([cb.unknown] * n, index=R.index)
        src = pd.Series(["Blank"] * n, index=R.index)
        desc = pd.Series([""] * n, index=R.index)
        resolved = pd.Series(False, index=R.index)
        if S["use_default_codes"]:
            code = pd.Series([str(S["default_con" if kind == "con" else "default_occ"])] * n, index=R.index)
            src = pd.Series(["Default"] * n, index=R.index)
        else:
            for s_ in cols:
                res = uniq_map(s_, lambda x: cb.resolve(x) if x else None)
                rcode = res.map(lambda r: r[0] if r else None)
                rsrc = res.map(lambda r: r[1] if r else None)
                has = s_ != ""
                take = has & rcode.notna() & (rcode != cb.unknown) & ~resolved
                code = code.where(~take, rcode)
                src = src.where(~take, rsrc)
                desc = desc.where(~take, s_)
                first = has & ~resolved & ~take & (desc == "")
                desc = desc.where(~first, s_)
                src = src.where(~first, "Unknown")
                resolved = resolved | take
        code_out[kind], desc_out[kind], src_out[kind] = code, desc, src
    if code_edits:                                   # row-level fixes made on the Check & fix page
        for fk, kind in (("BLDGCLASS", "con"), ("OCCTYPE", "occ")):
            m_ = R["_id"].map({rid: d[fk] for rid, d in code_edits.items() if fk in d})
            has = m_.notna()
            if has.any():
                code_out[kind] = code_out[kind].where(~has, m_)
                src_out[kind] = src_out[kind].where(~has, "Edited")

    # ---- 7. secondary modifiers ---------------------------------------------------------------------------------------
    sec_specs = [("RoofGeometry_Description", "ROOFGEOM"), ("RoofPitch_Description", "SLOPE"), ("RoofAge_Description", "ROOFAGE"),
                 ("RoofFrame_Description", "ROOFFRAME"), ("RoofSys_Description", "ROOFSYS")]
    sec_out, sec_unmapped, sec_used = {}, [], {}
    for fkey, col in sec_specs:
        if fkey not in W:
            sec_out[col] = blank
            continue
        table = {k.upper(): v for k, v in lib.sec_lookup(col).items()}
        table.update({k.upper(): v for k, v in ov.get("sec", {}).get(col, {}).items()})
        src_s = W[fkey]

        def look(x, col=col, table=table):
            if not x:
                return ""
            v = table.get(x.strip().upper())
            if v is not None:
                return v
            if col == "ROOFAGE":
                y = parse_year(x)
                if y:
                    return str(y)
            return ""
        out = uniq_map(src_s, look)
        sec_out[col] = out
        pairs = pd.DataFrame({"d": src_s, "c": out}).drop_duplicates()
        sec_used[col] = {d_: c_ for d_, c_ in zip(pairs["d"], pairs["c"]) if d_ and c_}
        un = src_s[(src_s != "") & (out == "")]
        if len(un):
            vc = un.value_counts()
            sec_unmapped += [(col, d_, int(k_)) for d_, k_ in vc.items()]
    spr = uniq_map(g("Fire Sprinklers_Description"), parse_sprinkler) if "Fire Sprinklers_Description" in W else None

    # ---- 8. peril cover, deductibles ---------------------------------------------------------------------------------
    xt = S.get("excl_tokens") or []
    ex_eq = exclusion_flag(W, "Earthquake Exclusion", n, S["blank_means_covered"], xt)
    ex_fl = exclusion_flag(W, "Flood Exclusion", n, S["blank_means_covered"], xt)
    ex_ws = exclusion_flag(W, "Wind Hail Exclusion", n, S["blank_means_covered"], xt)
    exmap = {"EQ": ex_eq, "WS": ex_ws, "TO": ex_ws, "FL": ex_fl, "FR": None}
    covered = {}
    for p, _, _ in PERILS:
        base = pd.Series(bool(S[f"peril_{p}"]), index=R.index)
        e = exmap[p]
        covered[p] = base & (~e if e is not None else True)
        lp = (S.get("lob_perils") or {}).get(p)
        if lp:                                              # this peril is only covered for some lines of business
            covered[p] = covered[p] & g("LOB").str.upper().str.strip().isin([str(v).upper().strip() for v in lp])
    ded_in = uniq_map(g("Deductible"), parse_ded).astype(float) if "Deductible" in W else pd.Series(np.nan, index=R.index)
    if S["ded_mode"] == "none":
        ded = pd.Series(0.0, index=R.index)
    elif S["ded_mode"] == "fixed":
        ded = pd.Series(float(S["ded_fixed"]), index=R.index)
    else:
        ded = ded_in.fillna(0.0)
    suffix_miss = pd.Series(False, index=R.index)
    dtab = S.get("ded_suffix_table") or {}
    if dtab and S["ded_mode"] == "column":
        suffix = acc.str.extract(r"^[^-]+-[^-]+-(.*)$")[0].fillna("")
        dmap = {str(k).strip().upper(): float(v) for k, v in dtab.items()}
        looked = suffix.str.strip().str.upper().map(dmap)
        suffix_miss = looked.isna()
        ded = looked.fillna(0.0)
    ded_wind = ded
    if "Wind Deductible" in W and S["ded_mode"] == "column":
        ded_wind = uniq_map(g("Wind Deductible"), parse_ded).astype(float).fillna(ded)
    if S.get("wind_pct_ded") and S["ded_mode"] == "column" and "Wind Hail Exclusion" in W:          # a % in the wind column (5%) is the windstorm / tornado deductible
        wind_pct = uniq_map(g("Wind Hail Exclusion"), lambda x: parse_ded(x) if "%" in x else np.nan).astype(float)
        ded_wind = wind_pct.fillna(ded_wind)

    # ---- 9. assemble LOC ---------------------------------------------------------------------------------------------
    cur = S["currency"]
    cur_s = uniq_map(g("Currency"), norm_currency)                 # per row: the SOV's currency where it has one, otherwise the account's
    cur_unres = cur_s.str.startswith("?")
    cur_s = cur_s.where(~cur_unres & (cur_s != ""), cur)
    L = {k: blank for k in LOC_ALL}
    L["ACCNTNUM"] = acc
    L["LOCNUM"] = locnum
    L["LOCNAME"] = locname
    L["STREETNAME"] = street
    L["POSTALCODE"] = zipc
    L["CITY"] = city
    L["COUNTY"] = county
    L["STATECODE"] = statec
    L["CNTRYSCHEME"] = pd.Series(["ISO2A"] * n, index=R.index)
    L["CNTRYCODE"] = cntry
    L["BLDGSCHEME"] = pd.Series(["RMS"] * n, index=R.index)
    L["BLDGCLASS"] = code_out["con"]
    L["OCCSCHEME"] = pd.Series(["ATC"] * n, index=R.index)
    L["OCCTYPE"] = code_out["occ"]
    L["INCEPTDATE"] = _datestr(inc, S["date_out"]) if n else blank
    L["EXPIREDATE"] = _datestr(exp, S["date_out"]) if n else blank
    L["LATITUDE"] = uniq_map(lat, lambda v: "" if v != v else f"{v:.6f}") if n else blank
    L["LONGITUDE"] = uniq_map(lon, lambda v: "" if v != v else f"{v:.6f}") if n else blank
    L["NUMBLDGS"] = nb.astype(str)
    L["NUMSTORIES"] = stories.astype(str)
    L["YEARBUILT"] = yearbuilt
    L["YEARUPGRAD"] = yearupg
    L["FLOORAREA"] = numstr(area) if "FloorArea_Description" in W else blank
    L["AREAUNIT"] = pd.Series(np.where(area.fillna(0) > 0, "1", ""), index=R.index)
    for col in ("ROOFSYS", "ROOFGEOM", "ROOFAGE", "ROOFFRAME", "SLOPE"):
        L[col] = sec_out.get(col, blank)
    if spr is not None:
        L["EQSLINS"] = spr.astype(str)
        L["FRSPRINKLERSYS"] = spr.astype(str)
    for k_ in ("USERID1", "USERID2", "USERTXT1", "USERTXT2"):
        L[k_] = uniq_map(g(k_), lambda x: clean_text(x)[:60])
    parts = S.get("userid1_parts") or []
    segs = []
    for p_ in parts:
        c_ = p_.get("col")
        if c_ in R.columns:
            s_ = R[c_]
            if p_.get("first_word"):
                s_ = s_.str.split().str[0].fillna("")
            segs.append(s_)
    if segs:                                         # USERID1 built from named SOV columns joined with _
        u = segs[0]
        for t in segs[1:]:
            u = _join_us(u, t)
        L["USERID1"] = u.str[:int(S["userid1_max"])] if int(S["userid1_max"] or 0) > 0 else u
    elif "USERID1" not in W and S["userid1_from_extras"] and any(k in W for k in ("Firm", "UwOfc", "ProgName")):
        ps = [g(k) for k in ("Firm", "UwOfc", "ProgName") if k in W]
        u = ps[0]
        for t in ps[1:]:
            u = u.where(t == "", u + "_" + t).where(u != "", t)
        L["USERID1"] = u.str[:int(S["userid1_max"])] if int(S["userid1_max"] or 0) > 0 else u
    bs, cs, is_, ds, dws = numstr(b), numstr(c), numstr(bi), numstr(ded), numstr(ded_wind)
    if S["sitelim_mode"] == "tiv":
        sl = numstr(tiv)
    elif S["sitelim_mode"] == "column" and "Limit" in W:
        sl = numstr(lim.fillna(0))
    else:
        sl = blank
    zero = pd.Series("0", index=R.index)
    uz = bool(S["uncovered_zeros"])
    for p, _, _ in PERILS:
        cov = covered[p]
        L[p + "CV1VAL"] = bs.where(cov, "")
        L[p + "CV2VAL"] = cs.where(cov, "0" if uz else "")
        L[p + "CV3VAL"] = is_.where(cov, "0" if uz else "")
        L[p + "CV3POI"] = pd.Series(str(S["bi_months"]), index=R.index) if uz else pd.Series(str(S["bi_months"]), index=R.index).where(cov, "")
        if S.get("omit_cv23"):
            for cc in ("CV2VAL", "CV3VAL", "CV3POI"):
                L[p + cc] = blank
        L[p + "SITEDED"] = (dws if p in ("WS", "TO") else ds).where(cov, "")
        cded = pd.Series(str(S.get("combined_ded", "0")), index=R.index)
        L[p + "COMBINEDDED"] = blank if S.get("omit_cv23") else (cded if uz else cded.where(cov, ""))
        for s_ in ("CV1VCUR", "CV2VCUR", "CV9VCUR", "CV3VCUR", "SITEDCUR", "COMBINEDDCUR"):
            L[p + s_] = cur_s
        L[p + "SITELIM"] = sl.where(cov, "")
    if S.get("designcode_mode") in ("wind_flood_policy", "flood_policy"):          # the SS engine: 1 when the account has both wind (type 2) and flood (type 4)
        has_wf = covered["WS"].groupby(acc).transform("any") & covered["FL"].groupby(acc).transform("any")
        L["DESIGNCODE"] = pd.Series(np.where(has_wf, "1", "0"), index=R.index)
    if S.get("cv_extras"):
        for p in ("EQ", "WS", "TO", "FL"):
            L[p + "CV2CVM"] = pd.Series("3", index=R.index).where(covered[p], "")
        for p in ("WS", "TO"):
            L[p + "CV1DCUR"] = cur_s.where(covered[p], "")
    for col, fk in (S.get("loc_text_copy") or {}).items():           # text copied from an SOV field (e.g. USERTXT1 = construction text)
        if col in L and fk in W:
            src_t = W[fk][0] if isinstance(W[fk], list) else W[fk]
            src_t = src_t.where(~src_t.str.upper().isin(["N/A", "NA", "N A", "NONE", "NULL"]), "")
            L[col] = src_t.str[:60].where(src_t != "", L[col])
    for col, val in (S.get("loc_constants") or {}).items():         # fixed columns fill blanks only - SOV data is never overwritten
        if col in L and str(val) != "":
            L[col] = L[col].where(L[col] != "", str(val))
    for col in S.get("loc_blank_cols") or []:
        if col in L:
            L[col] = blank
    if S.get("loc_currency_blank"):
        for col in LOC_ALL:
            if col.endswith("CUR"):
                L[col] = blank
    if S.get("eqslins_mode") == "occ_residential":
        L["EQSLINS"] = pd.Series(np.where(code_out["occ"] == "1", "0", "1"), index=R.index)
    loc = pd.DataFrame({k: L[k] for k in LOC_ALL}, index=R.index).fillna("").astype(str)

    # ---- 10. working table (for review, QC, the Fix panel and the Excel workbook) -----------------------------------
    prem = pd.Series(np.zeros(n), dtype=float)
    for c_ in (W.get("Premium") or []):
        v, _ = num_series(c_)
        prem = prem + (v.abs() if S["premium_abs"] else v).fillna(0)
    sheet_col = R["SOV sheet"] if "SOV sheet" in R.columns else blank
    work = pd.DataFrame({
        "_id": R["_id"].values, "_row": R["_row"].values, "Sheet": sheet_col.values,
        "ACCNTNUM": acc.values, "LOCNUM": locnum.values, "LOCNAME": locname.values,
        "Street (SOV)": street_raw.values, "City (SOV)": g("City_Description").values, "State (SOV)": st_in.values,
        "ZIP (SOV)": zip_in.values, "Country (SOV)": g("Country Description").values,
        "Construction (SOV)": desc_out["con"].values, "Construction source": src_out["con"].values,
        "Occupancy (SOV)": desc_out["occ"].values, "Occupancy source": src_out["occ"].values,
        "Year built (SOV)": yr_in.values, "Stories (SOV)": g("No of stories description").values,
        "Floor area (SOV)": g("FloorArea_Description").values, "Inception (SOV)": g("Incep_Description").values, "Expiry (SOV)": g("Exp_Description").values,
        "Building": b.values, "Contents": c.values, "BI": bi.values, "TIV": tiv.values, "% of TIV": tiv_pct.values, "Premium": prem.values,
        "Currency (SOV)": g("Currency").values, "Currency": cur_s.values,
    })
    work["inc"], work["exp"] = inc.values, exp.values
    work["ST"], work["ZIP"], work["CTRY"] = statec.values, zipc.values, cntry.values
    work["LAT"], work["LON"], work["Geocode level"] = lat.values, lon.values, geo_level.values
    work["Year built"], work["Stories"], work["Floor area"] = yr.values, stories.values, area.values
    work["NUMBLDGS"], work["BLDGCLASS"], work["OCCTYPE"] = nb.values, code_out["con"].values, code_out["occ"].values
    work["Limit"] = lim.values

    # ---- 11. QC ------------------------------------------------------------------------------------------------------
    qc_rows, issues = [], {}
    flags = pd.Series([""] * n, index=R.index)
    rown, ids = work["_row"], work["_id"]
    ucon, uocc = S["unknown_con"], S["unknown_occ"]

    def add(cid, mask, note="", count=None, flag=True):
        nonlocal flags
        sev, nm, _h, how, _f, _a = CHECKS[cid]
        if cid in skip:
            qc_rows.append({"ID": cid, "Check": nm, "Severity": sev, "Status": "OFF", "Rows": 0, "Example rows": "", "Note": "Switched off for this account."})
            issues[cid] = []
            return pd.Series(False, index=R.index)
        mask = pd.Series(mask, index=R.index).fillna(False).astype(bool) if mask is not None else pd.Series(False, index=R.index)
        cnt = int(mask.sum()) if count is None else count
        status = "PASS" if cnt == 0 else ("FAIL" if sev == "Critical" else ("WARN" if sev == "Warning" else "INFO"))
        rows = rown[mask].head(25).tolist()
        qc_rows.append({"ID": cid, "Check": nm, "Severity": sev, "Status": status, "Rows": cnt, "Example rows": ", ".join(map(str, rows)), "Note": note or (how if status != "PASS" else "")})
        issues[cid] = [int(x) for x in ids[mask].tolist()[:5000]]
        if flag and sev in ("Critical", "Warning") and cnt:
            flags = flags.where(~mask, flags + cid + " ")
        return mask

    mapped_addr = any(k in W for k in ("Street_Description", "Lat"))
    add("Q01", None, count=0 if mapped_addr else 1)
    add("Q02", acc_missing)
    add("Q03", dup_loc)
    add("Q04", inc.isna() | exp.isna() | inc_bad | exp_bad)
    add("Q05", inc.notna() & exp.notna() & (exp <= inc))
    term = (exp - inc).dt.days
    add("Q06", term.notna() & (term > 0) & ((term < 350) | (term > 380)))
    pol_dates = pd.DataFrame({"a": acc, "i": inc, "e": exp})
    multi = pol_dates.groupby("a")[["i", "e"]].transform("nunique").max(axis=1) > 1
    add("Q07", multi)
    add("Q08", bad_vals | neg_vals)
    add("Q09", (tiv <= 0))
    vals_no_addr = (tiv > 0) & ~((street != "") | lat.notna())
    add("Q10", vals_no_addr)
    add("Q11", ~vals_no_addr & lat.isna() & ~((street != "") & ((zipc != "") | ((city != "") & (statec != "")))))
    add("Q12", state_unres)
    add("Q13", country_unres)
    add("Q14", zip_bad)
    add("Q15", pobox)
    add("Q16", geo_range_bad | zero_geo | lat_bad | lon_bad)
    add("Q17", lat.isna())
    yr_bad = yr.notna() & ((yr < 1752) | (yr > NOW_YEAR + 1))
    add("Q18", yr_bad | ((yr_in != "") & yr.isna() & ~yr_in.str.upper().isin(["N/A", "NA", "0", "UNKNOWN", "UNK"])))
    add("Q19", yr.isna(), note=f"Unknown years are written as {S['unknown_year'] if S['year_format'] == 'year' else '01/01/9999'}.")
    add("Q20", stories > 160)
    add("Q21", (stories > 25) & (stories <= 160))
    add("Q22", area.notna() & (area > 15_000_000))
    dflt_con, dflt_occ = (src_out["con"] == "Default"), (src_out["occ"] == "Default")
    add("Q23", (code_out["con"] == ucon) & (tiv > 0) & ~dflt_con)
    add("Q24", (code_out["occ"] == uocc) & (tiv > 0) & ~dflt_occ)
    add("Q25", locname_raw.str.len() > LOCNAME_MAX, flag=False)
    if "TIV_Description" in W:
        diff = (tiv - tiv_stated).abs()
        add("Q26", tiv_stated.notna() & (diff > 1) & (diff / tiv_stated.abs().replace(0, np.nan) > 0.005))
    add("Q27", prem < 0)
    add("Q28", acc.str.len() > 20)
    add("Q29", (b <= 0) & (c <= 0) & (bi > 0))
    is_mh = code_out["con"].isin(MOBILE_HOME_CODES)
    add("Q30", is_mh & (tiv > 5_000_000))
    add("Q31", is_mh & ~code_out["occ"].isin(MH_OK_OCC) & (code_out["occ"] != uocc))
    sf = code_out["occ"].isin(SINGLE_FAMILY_CODES)
    add("Q32", sf & (b > 2_000_000))
    add("Q33", sf & (stories > 5))
    add("Q34", statec.isin(["PR", "VI"]) & (cntry == "US"))
    top_mask = pd.Series(False, index=R.index)
    if n and not fixed_vals:
        top = tiv.nlargest(10).index
        miss_attr = (((code_out["con"] == ucon) & ~dflt_con) | ((code_out["occ"] == uocc) & ~dflt_occ) | yr.isna() | (stories == 0) | area.isna() | lat.isna())
        top_mask.loc[top] = miss_attr.loc[top]
    add("Q35", top_mask)
    add("Q36", suffix_miss & bool(dtab) if S["ded_mode"] == "column" else None)
    pol_prem, pol_tiv = prem.groupby(acc).transform("sum"), tiv.groupby(acc).transform("sum")        # a policy's premium against the total value of its locations
    add("Q37", (pol_tiv > 0) & (pol_prem > pol_tiv))
    add("Q38", cur_unres)
    add("Q39", None, count=0)
    chars_bad = (not_alnum_space_mask(loc_txt) | not_alnum_space_mask(street) | not_alnum_space_mask(city) | not_alnum_space_mask(county)
                 | not_alnum_space_mask(acc_name_src.where(~star_mask, "")) if S.get("acc_name_mode") != "policy" else
                 not_alnum_space_mask(loc_txt) | not_alnum_space_mask(street) | not_alnum_space_mask(city) | not_alnum_space_mask(county))
    add("Q40", chars_bad, flag=False)
    add("Q41", too_long_mask(acc_name_src, 60) if S.get("acc_name_mode") != "policy" else None)
    qc = pd.DataFrame(qc_rows)
    work["Issues"] = flags.str.strip().values

    # ---- 12. ACC -----------------------------------------------------------------------------------------------------
    lr = S.get("lob_rule") or {}
    if lr.get("field") in W and isinstance(W.get(lr.get("field")), pd.Series):
        lob_s = pd.Series(np.where(W[lr["field"]].isin([str(v) for v in lr.get("values", [])]), lr.get("yes", ""), lr.get("no", "")), index=R.index)
    else:
        lob_s = g("LOB")
    # (the account name source is worked out with the location name, above)
    acc_df, pol = build_acc(acc, inc, exp, acc_name_src, lob_s, prem, covered, S, project, cur, cur_s)

    # ---- 13. reconciliation -----------------------------------------------------------------------------------------
    reasons, reason_items = [], []

    def why(text, *scopes):                                  # scopes: which control-total measures this reason can explain a difference in
        reasons.append(text)
        reason_items.append((text, scopes))
    for rr in rule_res:
        if rr["note"]:
            why(f"Row rule '{rr['rule']}' was not applied: {rr['note']}")
        elif rr["rows"] and rr["action"] == "delete":
            why(f"{rr['rows']} row(s) deleted by the row rule '{rr['rule']}'.", "rows")
        elif rr["rows"]:
            why(f"{rr['rows']} row(s) had {row_field_label(rr['field'])} set to '{rr['set_to']}' by the row rule '{rr['rule']}'.", *_RULE_SCOPE.get(rr["field"], ()))
    if n_user_excluded:
        why(f"{n_user_excluded} row(s) excluded by you (Excel rows {', '.join(str(x) for x in sorted(excl)[:12])}).", "rows")
    if n_tot:
        why(f"{n_tot} totals row(s) left out automatically (Excel rows {', '.join(str(x) for x in removed['totals'][:12])}).")
    if n_dups:
        why(f"{n_dups} exact duplicate row(s) removed.", "rows")
    if n_nonmod:
        why(f"{n_nonmod} non-modellable row(s) (no address or coordinates) removed; their TIV prorated across the remaining rows.", "rows")
    if blanket_added:
        why(f"Blanket amount {blanket_added:,.0f} added to {S.get('blanket_on')} pro rata on {S.get('blanket_basis')}.", "tiv")
    if limit_used.any():
        why(f"{int(limit_used.sum())} row(s) had no values, so the Limit was used as the building value.", "tiv")
    if zero_default_n:
        why(f"{zero_default_n} row(s) had a zero, blank or text value, so the default value {zdef:,.0f} was used.", "tiv")
    if S["premium_basis"] == "first":
        why("Premium is taken from the first row of each policy, not summed.", "premium")
    if fixed_vals:
        why(f"A fixed value of {float(S['fixed_value']):,.0f} per location was used instead of the SOV values (account: {S['profile']}).", "tiv")
    if edit_log:
        edited = {fk for d in (edits or {}).values() for fk in d}
        sc = (("premium",) if "Premium" in edited else ()) + (("tiv",) if edited & {"Building Value", "Content Value", "BI Value"} else ()) + (("accounts",) if "ACCNTNUM" in edited else ())
        why(f"{len(edit_log)} manual correction(s) made in the app (see the Corrections sheet).", *sc)
    if "ACCNTNUM" in (S.get("fill_down") or []):
        why("Blank policy numbers were filled from the row above.", "accounts")
    tot_mask = raw["_row"].isin(total_rows) & (raw["_row"].isin(removed["totals"]) | raw["_row"].isin(removed["user"]))
    Ws = combine_fields(raw_src, mapping_src)
    sv_b, _, _ = _values(Ws, "Building Value", n_raw)
    sv_c, _, _ = _values(Ws, "Content Value", n_raw)
    sv_i, _, _ = _values(Ws, "BI Value", n_raw)
    sv_l, _ = _single_num(Ws, "Limit", n_raw)
    for s_ in (sv_b, sv_c, sv_i, sv_l):
        s_.index = raw_src.index
    sov_tiv = float((sv_b + sv_c + sv_i)[~tot_mask].sum())
    if not (sv_b + sv_c + sv_i).sum() and S["limit_as_building"]:
        sov_tiv = float(sv_l[~tot_mask].clip(lower=0).sum())
    n_sov = n_raw - int(tot_mask.sum())
    recon = {
        "SOV rows": n_sov, "Cleansed rows": n, "Row difference": n_sov - n,
        "SOV TIV (mapped value columns)": sov_tiv, "Cleansed TIV": tiv_total, "TIV difference": tiv_total - sov_tiv,
        "Prorated TIV": float(sum(dropped_vals.values())), "Prorated %": (float(sum(dropped_vals.values())) / tiv_total * 100) if tiv_total else 0.0,
        "Blanket TIV": blanket_added, "Reasons": " ".join(reasons) or "No rows removed.", "Reason items": reason_items, "Row rules": rule_res,
          "Text cleaning": [tx_reps[f] for f in TEXT_FIELDS if f in tx_reps and tx_reps[f]["rows"] > 0],
        "Policies": int(acc.nunique()), "Currency": cur, "Building": float(b.sum()), "Contents": float(c.sum()), "BI": float(bi.sum()),
        "Limits/deductibles from SOV": bool(("Deductible" in W and S["ded_mode"] == "column") or ("Limit" in W)), "Removed rows": removed,
    }

    prem0 = pd.Series(np.zeros(n_raw), index=raw_src.index)
    for c_ in (Ws.get("Premium") or []):
        v_, _ = num_series(c_)
        prem0 = prem0 + (v_.abs() if S["premium_abs"] else v_).fillna(0)
    if "ACCNTNUM" in Ws:
        acc0 = uniq_map(Ws["ACCNTNUM"], lambda x: _WS.sub(" ", x.replace('"', "").replace("'", "")).strip())
        sov_pols = int(acc0[~tot_mask & (acc0 != "")].nunique())
    else:
        sov_pols = 1
    control = {"raw_rows": int(n_raw), "totals_rows": int(tot_mask.sum()), "sov_rows": int(n_sov), "sov_policies": sov_pols, "sov_tiv": float(sov_tiv),
               "sov_premium": float(prem0[~tot_mask].sum()), "cleansed_policies": int(acc[acc != ""].nunique()),
               "cleansed_premium": float(pol["prem"].sum()) if len(pol) else 0.0, "no_policy_rows": int((acc == "").sum())}

    # ---- 14. tables for the Review page ------------------------------------------------------------------------------
    tables = {}
    for kind in ("con", "occ"):
        d = pd.DataFrame({"desc": desc_out[kind].values, "code": code_out[kind].values, "src": src_out[kind].values, "tiv": tiv.values})
        d = d[d["desc"] != ""]
        cb = books[kind]
        if len(d):
            gb = d.groupby("desc", sort=False).agg(code=("code", "first"), src=("src", "first"), locs=("tiv", "size"), tiv=("tiv", "sum")).reset_index()
            gb["conf"] = gb["desc"].map(lambda x: cb.resolve(x)[2])
            gb["label"] = gb["code"].map(cb.label)
            gb["nd"] = gb["desc"].map(norm_desc)
            gb = gb.sort_values(["conf", "tiv"], ascending=[True, False]).reset_index(drop=True)
        else:
            gb = pd.DataFrame(columns=["desc", "code", "src", "locs", "tiv", "conf", "label", "nd"])
        tables[kind] = gb
    tables["sec_unmapped"] = pd.DataFrame(sec_unmapped, columns=["modifier", "desc", "locs"]) if sec_unmapped else pd.DataFrame(columns=["modifier", "desc", "locs"])

    return {"work": work, "loc": loc, "acc": acc_df, "pol": pol, "qc": qc, "issues": issues, "recon": recon, "control": control, "sec_used": {k: v for k, v in sec_used.items() if v}, "tables": tables, "edit_log": edit_log,
            "books": books, "covered": {k: int(v.sum()) for k, v in covered.items()}, "seconds": round(time.time() - t0, 2),
            "n_nonmod_rows": int(nonmod.sum()), "total_rows": total_rows, "settings": S, "default_codes": bool(S["use_default_codes"])}


def build_acc(acc, inc, exp, name_s, lob_s, prem, covered, S, project, cur, cur_s=None):
    df = pd.DataFrame({"acc": acc.values, "inc": inc.values, "exp": exp.values, "name": name_s.values, "lob": lob_s.values, "prem": prem.values,
                       "cur": (cur_s.values if cur_s is not None else cur)})
    has_acc = (acc != "").values
    for p, _, _ in PERILS:
        df["cov_" + p] = covered[p].values
    df = df[has_acc]
    df["name"] = df["name"].where(df["name"] != "", np.nan)           # first non-blank text per policy (vectorised - policies can number in the tens of thousands)
    df["lob"] = df["lob"].where(df["lob"] != "", np.nan)
    df["lob_raw"] = df["lob"]
    gb = df.groupby("acc", sort=False)
    aggs = {"inc": ("inc", "first"), "exp": ("exp", "first"), "name": ("name", "first"), "lob": ("lob", "first"), "lob_raw": ("lob_raw", "first"),
            "prem": ("prem", "sum" if S["premium_basis"] == "sum" else "first"), "locs": ("inc", "size"), "cur": ("cur", "first")}
    for p, _, _ in PERILS:
        aggs["cov_" + p] = ("cov_" + p, "any")
    pol = gb.agg(**aggs).reset_index().rename(columns={"acc": "ACCNTNUM"})
    if len(pol):
        pol["name"] = pol["ACCNTNUM"] if S.get("acc_name_mode") == "policy" else pol["name"].fillna(pol["ACCNTNUM"])
        pol["lob"] = pol["lob"].fillna(project.get("lob", "") or "")
        pol["lob_raw"] = pol["lob_raw"].fillna("")
    nch = int(S.get("acc_usertxt2_chars") or 0)
    rows = []
    for p, _, ptype in PERILS:
        sub = pol[pol["cov_" + p]]
        if not len(sub):
            continue
        t = pd.DataFrame({c: "" for c in ACC_ALL}, index=sub.index)
        t["ACCNTNUM"] = sub["ACCNTNUM"]
        t["ACCNTNAME"] = sub["name"]
        t["USERDEF1"] = sub["lob"]
        t["LOBNAME"] = sub["lob"]
        t["CEDANTID"] = S["cedant_id"]
        t["CEDANTNAME"] = S["cedant_name"]
        if S.get("acc_usertxt1_lob"):
            t["USERTXT1"] = sub["lob_raw"]
        pn_root = sub["ACCNTNUM"].str[:int(S.get("policynum_chars") or 0)] if int(S.get("policynum_chars") or 0) else sub["ACCNTNUM"]
        t["POLICYNUM"] = pn_root + "_" + str(ptype)
        t["POLICYTYPE"] = str(ptype)
        t["INCEPTDATE"] = _datestr(pd.to_datetime(sub["inc"]), S["date_out"])
        t["EXPIREDATE"] = _datestr(pd.to_datetime(sub["exp"]), S["date_out"])
        t["BLANPREAMT"] = numstr(sub["prem"])
        t["BLANLIMAMT"] = S["blanket_limit"]
        for c in ACC_ALL:
            if "CUR" in c:
                t[c] = sub["cur"]                                      # the policy's currency (its first row's)
        for col, val in (S.get("acc_constants") or {}).items():
            if col in t.columns and str(val) != "":
                t[col] = str(val)
        if nch:
            t["USERTXT2"] = sub["ACCNTNUM"].str[:nch]
        rows.append(t)
    acc_df = pd.concat(rows, ignore_index=True) if rows else pd.DataFrame(columns=ACC_ALL)
    acc_df = acc_df[ACC_ALL].sort_values(["ACCNTNUM", "POLICYTYPE"], kind="stable").reset_index(drop=True)
    return acc_df, pol


def add_ss_ff(loc: pd.DataFrame, acc: pd.DataFrame, ss_scope: str = "all", copies_designcode: str = "0", sitelim_zero: bool = False):
    """Storm-surge (SS) and fire-following (FF) copies as in the original 'Create_SS_FF' routine:
    SS keeps the flood terms as windstorm; FF keeps the fire terms as earthquake. ACC gets one extra row each (type 2 and type 1).
    ss_scope 'flood_policies' makes SS copies only for policies that have a flood-covered location."""
    def copy_(src_loc, tag, take_from, from_to):
        x = src_loc.copy()
        x["ACCNTNUM"] = x["ACCNTNUM"] + "_" + tag
        for col in PERIL_COLS:
            if col.endswith("CV2CVM"):                                  # stays with its own peril block
                x[col] = src_loc[col] if col.startswith(from_to) else ""
            elif col.startswith(from_to):
                s_ = take_from + col[2:]
                x[col] = src_loc[s_] if s_ in src_loc.columns else ""
            else:
                x[col] = ""
        for col in EXTRA_LOC:
            if col in x:
                x[col] = src_loc[col] if col.startswith(from_to) else ""
        if sitelim_zero:                                        # SITELIM columns that were cleared read 0 (workbook formulas)
            for p_, _, _ in PERILS:
                col = p_ + "SITELIM"
                if col in x and not col.startswith(from_to):
                    x[col] = np.where(src_loc[col] != "", "0", "")
        if "DESIGNCODE" in x:                                   # the copies carry the 'copies' value (0), never the main rows' 1
            x["DESIGNCODE"] = np.where(src_loc["DESIGNCODE"] != "", copies_designcode, "")
        return x
    flood_pols = set(loc.loc[loc["FLCV1VAL"] != "", "ACCNTNUM"])
    wind_pols = set(loc.loc[loc["WSCV1VAL"] != "", "ACCNTNUM"])
    scope_pols = flood_pols & wind_pols if ss_scope == "wind_flood_policies" else flood_pols
    ss_src = loc if ss_scope == "all" else loc[loc["ACCNTNUM"].isin(scope_pols)]
    ss, ff = copy_(ss_src, "SS", "FL", "WS"), copy_(loc, "FF", "FR", "EQ")
    loc2 = pd.concat([loc, ss, ff], ignore_index=True)
    base = acc.copy()
    base["USERDEF3"] = "main"
    first = acc.drop_duplicates("ACCNTNUM")
    parts = [base]
    for tag, ptype, pols in (("SS", "2", None if ss_scope == "all" else scope_pols), ("FF", "1", None)):
        t = first if pols is None else first[first["ACCNTNUM"].isin(pols)]
        t = t.copy()
        root = t["ACCNTNUM"]
        t["ACCNTNUM"] = root + "_" + tag
        t["POLICYTYPE"] = ptype
        t["POLICYNUM"] = t["POLICYNUM"].str[:-2] + "_" + ptype
        t["USERDEF3"] = tag
        parts.append(t)
    return loc2, pd.concat(parts, ignore_index=True)


def top_concentration(work: pd.DataFrame, k: int = 10) -> pd.DataFrame:
    t = work.sort_values("TIV", ascending=False).head(k)[["_row", "ACCNTNUM", "LOCNUM", "Street (SOV)", "City (SOV)", "ST", "TIV", "% of TIV"]]
    return t.rename(columns={"_row": "Row", "Street (SOV)": "Street", "City (SOV)": "City", "ST": "State"})


# ----------------------------------------------------------------------------------------------------------------------
# Files out: RMS files, review workbook, zip package, changelog
# ----------------------------------------------------------------------------------------------------------------------
def slug(s: str, default: str = "SOV") -> str:
    s = re.sub(r"[^A-Za-z0-9]+", "_", s or "").strip("_")
    return s[:60] or default


def file_base(project: dict) -> str:
    return "_".join(x for x in (slug(project.get("name", ""), "SOV"), slug(project.get("period", ""), "")) if x)


def csv_bytes(df: pd.DataFrame, fmt: str = "csv") -> bytes:
    return df.to_csv(index=False, sep="\t" if fmt == "txt" else ",", lineterminator="\r\n" if fmt == "txt" else "\n").encode("utf-8")


def export_names(project: dict, S: dict) -> dict:
    """File names from the account's patterns. Tokens: {name} {period} {base} {ext}."""
    fmt = S.get("export_format", "csv")
    tok = {"name": slug(project.get("name", ""), "SOV"), "period": slug(project.get("period", ""), ""), "base": file_base(project), "ext": "txt" if fmt == "txt" else "csv"}

    def f(pat, default):
        try:
            name = (pat or default).format(**tok)
        except (KeyError, IndexError, ValueError):
            name = default.format(**tok)
        name = re.sub(r"\.(txt|csv)$", "", name, flags=re.I)      # a .txt / .csv written into a pattern must not override the file format chosen
        return f"{name}.{tok['ext']}"
    return {"loc": f(S.get("file_loc"), "{base}_LOC.{ext}"), "acc": f(S.get("file_acc"), "{base}_ACC.{ext}"), "xlsx": f"{tok['base']}_Cleansed.xlsx",
            "zip": f"{tok['base']}_RMS_package.zip", "mime": "text/plain" if fmt == "txt" else "text/csv"}


def aff_expand(x: pd.DataFrame) -> pd.DataFrame:
    """Extra columns of the Affordable 143-column layout, derived from the standard LOC frame (so the SS / FF copies come out right too):
    limits equal the values, limit currencies follow the value currencies, contents valuation method 3, wind / tornado deductible currency."""
    x = x.copy()
    for p, _, _ in PERILS:
        for k in (1, 2, 3):
            x[f"{p}CV{k}LIMIT"] = x[f"{p}CV{k}VAL"]
            x[f"{p}CV{k}LCUR"] = x[f"{p}CV{k}VCUR"]
    return x


def layout_frames(loc: pd.DataFrame, acc: pd.DataFrame, layout: str):
    """'full' = the 126-column LOC and 31-column ACC of the Excel template. 'apd' / 'dol' / 'aff' = the layouts of your existing files (STATE holds the state code)."""
    if layout not in LOC_LAYOUTS or layout == "full":
        return loc[LOC_COLUMNS], acc[ACC_COLUMNS]
    x = loc.copy()
    x["STATE"] = x["STATECODE"]
    if layout == "aff":
        x = aff_expand(x)
    cols = LOC_LAYOUTS[layout]
    for c in cols:
        if c not in x.columns:
            x[c] = ""
    return x[cols], acc[ACC_LAYOUTS[layout]]


def changelog_markdown() -> str:
    out = ["# Changelog", "", f"Current version: **{APP_VERSION}** ({APP_DATE})", ""]
    for v, d, items in CHANGELOG:
        out += [f"## {v} - {d}", ""] + [f"- {i}" for i in items] + [""]
    return "\n".join(out)


def _autosize(ws, df, max_w=45):
    from openpyxl.utils import get_column_letter
    for i, c in enumerate(df.columns, 1):
        sample = df[c].astype(str).head(200)
        w = max([len(str(c))] + [len(x) for x in sample]) + 2
        ws.column_dimensions[get_column_letter(i)].width = min(max(w, 8), max_w)


def _write_df(wb, title, df, max_rows=60000, header_fill="12284C"):
    from openpyxl.styles import Font, PatternFill, Alignment
    ws = wb.create_sheet(title[:31])
    d = df.head(max_rows)
    ws.append([str(c) for c in d.columns])
    for row in d.itertuples(index=False, name=None):
        ws.append([None if (isinstance(v, float) and v != v) else (v.to_pydatetime() if isinstance(v, pd.Timestamp) else v) for v in row])
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF", name="Arial", size=10)
        c.fill = PatternFill("solid", fgColor=header_fill)
        c.alignment = Alignment(vertical="center")
    ws.freeze_panes = "A2"
    _autosize(ws, d)
    if len(df) > max_rows:
        ws.cell(row=len(d) + 3, column=1, value=f"Only the first {max_rows:,} of {len(df):,} rows are shown here - the file has them all.")
    return ws


def _rows_text(rows, limit=60):
    if not rows:
        return "None"
    txt = ", ".join(str(x) for x in rows[:limit])
    return txt + (f" ... (+{len(rows) - limit} more)" if len(rows) > limit else "")


# ----------------------------------------------------------------------------------------------------------------------
# Fast xlsx writer for the review workbook. Streams rows straight into the zip with inline strings, so a 163,000-row LOC takes seconds and a few
# hundred MB instead of minutes and gigabytes (openpyxl builds every cell as a Python object). No extra package.
# ----------------------------------------------------------------------------------------------------------------------
_XML_BAD = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]")
_NUM_TEXT = re.compile(r"-?(?:0|[1-9]\d{0,14})(?:\.\d{1,12})?")
XLSX_MAX_ROWS = 1_048_576
_COLS_CACHE = []


def col_letter(i: int) -> str:
    """0 -> A, 25 -> Z, 26 -> AA ..."""
    while len(_COLS_CACHE) <= i:
        n, s = len(_COLS_CACHE), ""
        n += 1
        while n:
            n, r = divmod(n - 1, 26)
            s = chr(65 + r) + s
        _COLS_CACHE.append(s)
    return _COLS_CACHE[i]


def _esc(s: str) -> str:
    if _XML_BAD.search(s):
        s = _XML_BAD.sub("", s)
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def _text_cell_tail(s: str, style: int = 0) -> str:
    """Everything of an inline-string cell after the row number (the leading '"' closes the r attribute)."""
    if len(s) > 32000:
        s = s[:32000]
    sp = ' xml:space="preserve"' if (s != s.strip() or "\n" in s) else ""
    st = f' s="{style}"' if style else ""
    return f'"{st} t="inlineStr"><is><t{sp}>{_esc(s)}</t></is></c>'


def _num_cell_tail(text: str, style: int = 0) -> str:
    st = f' s="{style}"' if style else ""
    return f'"{st}><v>{text}</v></c>'


# ---- styles: one fixed table so sheets just name the look they want ------------------------------------------------------
STYLE = {"default": 0, "header": 1, "title": 2, "section": 3, "bold": 4, "wrap": 5, "num2": 6, "int": 7, "pct": 8, "good": 9, "bad": 10,
         "warn": 11, "note": 12, "header_slate": 13, "boldtop": 14, "bold_int": 15, "bold_num2": 16, "bold_pct": 17}

_STYLES_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
    '<fonts count="5">'
    '<font><sz val="10"/><name val="Arial"/><family val="2"/></font>'
    '<font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Arial"/><family val="2"/></font>'
    '<font><b/><sz val="13"/><color rgb="FFFFFFFF"/><name val="Arial"/><family val="2"/></font>'
    '<font><b/><sz val="10"/><name val="Arial"/><family val="2"/></font>'
    '<font><i/><sz val="10"/><color rgb="FF5A6B85"/><name val="Arial"/><family val="2"/></font>'
    '</fonts>'
    '<fills count="8">'
    '<fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>'
    '<fill><patternFill patternType="solid"><fgColor rgb="FF12284C"/><bgColor indexed="64"/></patternFill></fill>'
    '<fill><patternFill patternType="solid"><fgColor rgb="FFE8EDF5"/><bgColor indexed="64"/></patternFill></fill>'
    '<fill><patternFill patternType="solid"><fgColor rgb="FFEAF6F0"/><bgColor indexed="64"/></patternFill></fill>'
    '<fill><patternFill patternType="solid"><fgColor rgb="FFFBECEA"/><bgColor indexed="64"/></patternFill></fill>'
    '<fill><patternFill patternType="solid"><fgColor rgb="FFFFF4DD"/><bgColor indexed="64"/></patternFill></fill>'
    '<fill><patternFill patternType="solid"><fgColor rgb="FF5A6B85"/><bgColor indexed="64"/></patternFill></fill>'
    '</fills>'
    '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
    '<cellXfs count="18">'
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
    '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment vertical="center"/></xf>'
    '<xf numFmtId="0" fontId="2" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>'
    '<xf numFmtId="0" fontId="3" fillId="3" borderId="0" xfId="0" applyFont="1" applyFill="1"/>'
    '<xf numFmtId="0" fontId="3" fillId="0" borderId="0" xfId="0" applyFont="1"/>'
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment horizontal="left" vertical="top" wrapText="1"/></xf>'
    '<xf numFmtId="4" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
    '<xf numFmtId="3" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
    '<xf numFmtId="10" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
    '<xf numFmtId="0" fontId="0" fillId="4" borderId="0" xfId="0" applyFill="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>'
    '<xf numFmtId="0" fontId="0" fillId="5" borderId="0" xfId="0" applyFill="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>'
    '<xf numFmtId="0" fontId="0" fillId="6" borderId="0" xfId="0" applyFill="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>'
    '<xf numFmtId="0" fontId="4" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>'
    '<xf numFmtId="0" fontId="1" fillId="7" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment vertical="center"/></xf>'
    '<xf numFmtId="0" fontId="3" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment vertical="top"/></xf>'
    '<xf numFmtId="3" fontId="3" fillId="0" borderId="0" xfId="0" applyFont="1" applyNumberFormat="1"/>'
    '<xf numFmtId="4" fontId="3" fillId="0" borderId="0" xfId="0" applyFont="1" applyNumberFormat="1"/>'
    '<xf numFmtId="10" fontId="3" fillId="0" borderId="0" xfId="0" applyFont="1" applyNumberFormat="1"/>'
    '</cellXfs>'
    '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
    '</styleSheet>')


class XSheet:
    """One worksheet. Build it with sheet_from_rows() or sheet_from_df(); write_xlsx() streams it into the zip."""

    def __init__(self, name, ncols, nrows, chunks, widths=None, freeze=None, merges=None, autofilter=False):
        bad = set('[]:*?/\\')
        self.name = "".join("_" if c in bad else c for c in name)[:31]
        self.ncols, self.nrows, self.chunks = ncols, nrows, chunks
        self.widths, self.freeze, self.merges, self.autofilter = widths or {}, freeze, merges or [], autofilter

    def ref(self):
        return f"A1:{col_letter(max(self.ncols, 1) - 1)}{max(self.nrows, 1)}"


def _cell_xml(v, ref, style=0):
    """One cell for the small, free-form sheets. v may be None, str, number, bool, Timestamp or (value, style_name)."""
    if isinstance(v, tuple):
        v, sname = v
        style = STYLE.get(sname, 0)
    sa = f' s="{style}"' if style else ""
    if v is None or (isinstance(v, float) and v != v):
        return f'<c r="{ref}"{sa}/>' if style else ""
    if isinstance(v, (bool, np.bool_)):
        return f'<c r="{ref}"{sa} t="b"><v>{int(v)}</v></c>'
    if isinstance(v, (int, float, np.integer, np.floating)):
        f = float(v)
        if f != f or f in (float("inf"), float("-inf")):
            return ""
        txt = str(int(f)) if f.is_integer() and abs(f) < 1e15 else repr(f)
        return f'<c r="{ref}"{sa}><v>{txt}</v></c>'
    if isinstance(v, pd.Timestamp):
        v = v.strftime("%Y-%m-%d")
    s = str(v)[:32000]
    sp = ' xml:space="preserve"' if (s != s.strip() or "\n" in s) else ""
    return f'<c r="{ref}"{sa} t="inlineStr"><is><t{sp}>{_esc(s)}</t></is></c>'


def sheet_from_rows(name, rows, widths=None, freeze=None, merges=None, row_heights=None):
    rows = list(rows)
    ncols = max((len(r) for r in rows), default=0)

    def chunks():
        buf = []
        for i, r in enumerate(rows, 1):
            cells = "".join(_cell_xml(v, f"{col_letter(j)}{i}") for j, v in enumerate(r))
            h = (row_heights or {}).get(i)
            buf.append(f'<row r="{i}"' + (f' ht="{h}" customHeight="1"' if h else "") + f">{cells}</row>")
            if len(buf) >= 500:
                yield "".join(buf)
                buf = []
        if buf:
            yield "".join(buf)
    return XSheet(name, ncols, len(rows), chunks, widths, freeze, merges)


class _Tails(dict):
    """value -> cell tail, computed once per distinct value of a column."""

    def __init__(self, numeric):
        super().__init__()
        self.numeric = numeric

    def __missing__(self, v):
        if v is None or v == "":
            t = ""
        elif self.numeric and _NUM_TEXT.fullmatch(v):
            t = _num_cell_tail(v)
        else:
            t = _text_cell_tail(v)
        self[v] = t
        return t


def sheet_from_df(name, df, numeric_cols=(), header="header", widths=None, freeze="A2", autofilter=True, max_rows=None, chunk=4000):
    """Stream a DataFrame as a sheet. Text columns named in numeric_cols are written as numbers where the text is a clean number
    (leading zeros, dates and long digit strings stay text). Real numeric columns are written as numbers; NaN is left blank."""
    n = len(df) if max_rows is None else min(len(df), max_rows)
    n = min(n, XLSX_MAX_ROWS - 1)
    cols = list(df.columns)
    hs = STYLE.get(header, 1)
    numeric_cols = set(numeric_cols)
    is_text = [df[c].dtype == object or pd.api.types.is_string_dtype(df[c].dtype) for c in cols]     # pandas 3 text columns are 'str', not 'string'
    prefix = [f'<c r="{col_letter(j)}' for j in range(len(cols))]
    w = dict(widths or {})
    for j, c in enumerate(cols):
        if j not in w:
            sample = df[c].head(200).astype(str)
            w[j] = min(max(max([len(str(c))] + [len(x) for x in sample]) + 2, 8), 45)

    def chunks():
        head = f'<row r="1">' + "".join(_cell_xml((str(c), header), f"{col_letter(j)}1") for j, c in enumerate(cols)) + "</row>"
        yield head
        tails = [_Tails(cols[j] in numeric_cols) for j in range(len(cols))]
        for a in range(0, n, chunk):
            b = min(a + chunk, n)
            rns = [str(r) for r in range(a + 2, b + 2)]
            colcells = []
            for j, c in enumerate(cols):
                vals = df[c].iloc[a:b].tolist()
                p = prefix[j]
                if is_text[j]:
                    get = tails[j].__getitem__
                    out = [(p + rn + t) if (t := get(v if isinstance(v, str) or v is None else str(v))) else "" for rn, v in zip(rns, vals)]
                else:
                    out = []
                    for rn, v in zip(rns, vals):
                        if v is None or v != v:
                            out.append("")
                        elif isinstance(v, (pd.Timestamp, np.datetime64)):
                            out.append(p + rn + _text_cell_tail(pd.Timestamp(v).strftime("%Y-%m-%d")))
                        elif isinstance(v, (bool, np.bool_)):
                            out.append(f'{p}{rn}" t="b"><v>{int(v)}</v></c>')
                        else:
                            f = float(v)
                            out.append(p + rn + _num_cell_tail(str(int(f)) if f.is_integer() and abs(f) < 1e15 else repr(f)))
                colcells.append(out)
            yield "".join(f'<row r="{rn}">{"".join(cells)}</row>' for rn, cells in zip(rns, zip(*colcells)))
    sh = XSheet(name, len(cols), n + 1, chunks, w, freeze, None, autofilter)
    return sh


def write_xlsx(sheets, level=3) -> bytes:
    """Write sheets (XSheet objects) to xlsx bytes. Streaming, inline strings, no third-party package."""
    ns_main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    bio = io.BytesIO()
    with zipfile.ZipFile(bio, "w", zipfile.ZIP_DEFLATED, compresslevel=level) as z:
        ct = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
              '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
              '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
              '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>']
        for i in range(1, len(sheets) + 1):
            ct.append(f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>')
        ct.append("</Types>")
        z.writestr("[Content_Types].xml", "".join(ct))
        z.writestr("_rels/.rels", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                                  '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>')
        names = [s.name for s in sheets]
        for i, nm in enumerate(names):                      # sheet names must be unique (case-insensitive)
            k = 2
            while nm.lower() in [x.lower() for x in names[:i]]:
                nm = f"{names[i][:28]}_{k}"
                k += 1
            names[i] = nm
        wb = [f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="{ns_main}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
              '<bookViews><workbookView xWindow="0" yWindow="0" windowWidth="28800" windowHeight="15000"/></bookViews><sheets>']
        for i, nm in enumerate(names, 1):
            wb.append(f'<sheet name="{_esc(nm)}" sheetId="{i}" r:id="rId{i}"/>')
        wb.append("</sheets>")
        dn = []
        for i, (nm, s_) in enumerate(zip(names, sheets)):
            if s_.autofilter and s_.ncols and s_.nrows > 1:
                q = "'" + nm.replace("'", "''") + "'"
                dn.append(f'<definedName name="_xlnm._FilterDatabase" localSheetId="{i}" hidden="1">{_esc(q)}!$A$1:${col_letter(s_.ncols - 1)}${s_.nrows}</definedName>')
        if dn:
            wb.append("<definedNames>" + "".join(dn) + "</definedNames>")
        wb.append('<calcPr calcId="191029"/></workbook>')
        z.writestr("xl/workbook.xml", "".join(wb))
        rels = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">']
        for i in range(1, len(sheets) + 1):
            rels.append(f'<Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i}.xml"/>')
        rels.append(f'<Relationship Id="rId{len(sheets) + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>')
        z.writestr("xl/_rels/workbook.xml.rels", "".join(rels))
        z.writestr("xl/styles.xml", _STYLES_XML)
        for i, s in enumerate(sheets, 1):
            head = [f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="{ns_main}">',
                    f'<dimension ref="{s.ref()}"/>']
            sv = '<sheetViews><sheetView workbookViewId="0"' + (' tabSelected="1"' if i == 1 else "") + ">"
            if s.freeze:
                m = re.fullmatch(r"([A-Z]+)(\d+)", s.freeze)
                if m:
                    cx = sum((ord(ch) - 64) * 26 ** k for k, ch in enumerate(reversed(m.group(1)))) - 1
                    ry = int(m.group(2)) - 1
                    attrs = (f' xSplit="{cx}"' if cx else "") + (f' ySplit="{ry}"' if ry else "")
                    pane = "bottomRight" if cx and ry else ("bottomLeft" if ry else "topRight")
                    sv += f'<pane{attrs} topLeftCell="{s.freeze}" activePane="{pane}" state="frozen"/><selection pane="{pane}"/>'
            sv += "</sheetView></sheetViews>"
            head.append(sv)
            head.append('<sheetFormatPr defaultRowHeight="13.5"/>')
            if s.widths:
                head.append("<cols>" + "".join(f'<col min="{j + 1}" max="{j + 1}" width="{w}" customWidth="1"/>' for j, w in sorted(s.widths.items())) + "</cols>")
            head.append("<sheetData>")
            with z.open(f"xl/worksheets/sheet{i}.xml", "w") as f:
                f.write("".join(head).encode("utf-8"))
                for ch in s.chunks():
                    f.write(ch.encode("utf-8"))
                tail = ["</sheetData>"]
                if s.autofilter and s.ncols and s.nrows > 1:
                    tail.append(f'<autoFilter ref="{s.ref()}"/>')
                if s.merges:
                    tail.append(f'<mergeCells count="{len(s.merges)}">' + "".join(f'<mergeCell ref="{m}"/>' for m in s.merges) + "</mergeCells>")
                tail.append('<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>')
                f.write("".join(tail).encode("utf-8"))
    return bio.getvalue()


_NUM_COLS = re.compile(r"(CV[1239]VAL|CV[123]LIMIT|CV[123]DED|CV3POI|SITEDED|COMBINEDDED|SITELIM|BLANPREAMT|BLANLIMAMT|BLANDEDAMT|MINDEDAMT|MAXDEDAMT|UNDCOVAMT|POLICYTYPE|NUMBLDGS|NUMSTORIES|FLOORAREA|LATITUDE|LONGITUDE|DESIGNCODE|EQSLINS)$")


def _numeric_cols(df: pd.DataFrame) -> set:
    return {c for c in df.columns if _NUM_COLS.search(str(c))}


# ----------------------------------------------------------------------------------------------------------------------
# Final files and control totals
# ----------------------------------------------------------------------------------------------------------------------
def final_frames(res: dict, S: dict):
    """The LOC and ACC exactly as exported: SS / FF copies added when switched on, then the account's column layout."""
    loc, acc = res["loc"], res["acc"]
    if S.get("ss_ff"):
        loc, acc = add_ss_ff(loc, acc, S.get("ss_scope", "all"), S.get("copies_designcode", "0"), bool(S.get("copies_sitelim_zero")))
    return layout_frames(loc, acc, S.get("export_layout", "full"))


def _num0(s: pd.Series) -> pd.Series:
    return pd.to_numeric(s, errors="coerce").fillna(0.0)


def control_totals(res: dict, loc: pd.DataFrame, acc: pd.DataFrame, S: dict) -> dict:
    """Locations, accounts, TIV and premium across: the SOV as received -> the cleansed data -> the final LOC and ACC files.
    The 'final' figures are re-read from the exported frames (not from the engine), so they check the files themselves."""
    ctl, r = res["control"], res["recon"]
    cur = r["Currency"]
    ac = loc["ACCNTNUM"].astype(str)
    is_ss, is_ff = ac.str.endswith("_SS"), ac.str.endswith("_FF")
    main, ss_rows, ff_rows = loc[~(is_ss | is_ff)], loc[is_ss], loc[is_ff]

    def peril_tiv(df, p):
        out = pd.Series(0.0, index=df.index)
        for c in (p + "CV1VAL", p + "CV2VAL", p + "CV3VAL"):
            if c in df.columns:
                out = out + _num0(df[c])
        return out
    tp = pd.DataFrame({p: peril_tiv(main, p) for p, _, _ in PERILS}, index=main.index)
    loc_tiv = tp.max(axis=1) if len(tp) else pd.Series(dtype=float)           # a location's value, whichever peril carries it
    final_tiv = float(loc_tiv.sum())
    aa = acc["ACCNTNUM"].astype(str)
    acc_is_ss, acc_is_ff = aa.str.endswith("_SS"), aa.str.endswith("_FF")
    acc_main, acc_ss, acc_ff = acc[~(acc_is_ss | acc_is_ff)], acc[acc_is_ss], acc[acc_is_ff]
    final_prem = float(_num0(acc_main.drop_duplicates("ACCNTNUM")["BLANPREAMT"]).sum()) if "BLANPREAMT" in acc.columns else 0.0
    loc_accts = set(main.loc[main["ACCNTNUM"] != "", "ACCNTNUM"])
    acc_accts = set(acc_main.loc[acc_main["ACCNTNUM"] != "", "ACCNTNUM"])
    items = r.get("Reason items", [])
    scopes_for = {"Locations": {"rows"}, "Accounts (policies)": {"rows", "accounts"}, f"TIV ({cur})": {"rows", "tiv"}, f"Premium ({cur})": {"rows", "premium"}}

    summary = []
    for measure, sov, cl, fin, fmt in ((("Locations", ctl["sov_rows"], len(res["work"]), len(main), "int")),
                                       ("Accounts (policies)", ctl["sov_policies"], ctl["cleansed_policies"], len(loc_accts), "int"),
                                       (f"TIV ({cur})", ctl["sov_tiv"], r["Cleansed TIV"], final_tiv, "int"),
                                       (f"Premium ({cur})", ctl["sov_premium"], ctl["cleansed_premium"], final_prem, "num2")):
        tol = 0.5 if measure in ("Locations", "Accounts (policies)") else 0.01
        d_fin, d_sov = cl - fin, cl - sov
        if abs(d_fin) > tol:
            status, note = "MISMATCH", "The exported files do not add up to the cleansed data - check the file layout and the SS / FF settings."
        elif abs(d_sov) > tol:
            mine = [t for t, sc in items if set(sc) & scopes_for[measure]]            # only the reasons that can explain this measure
            status, note = ("Explained", " ".join(mine)) if mine else ("CHECK", "Not explained by any setting - check the column mapping.")
        else:
            status, note = "OK", ""
        if measure == "Locations" and ctl["totals_rows"]:
            note = (note + " " if note else "") + f"{ctl['totals_rows']} totals row(s) in the SOV are not counted as locations."
        summary.append({"Measure": measure, "SOV (as received)": float(sov), "Cleansed minus SOV": float(d_sov), "Cleansed (app)": float(cl), "Final LOC & ACC (main rows)": float(fin),
                        "Cleansed minus final": float(d_fin), "Status": status, "Explanation": note.strip(), "fmt": fmt})
    sm = pd.DataFrame(summary)

    detail = []

    def add(section, measure, count=None, value=None, status="", note=""):
        detail.append({"Section": section, "Measure": measure, "Count": count, "Value": value, "Status": status, "Note": note})
    add("File rows", "LOC file - main rows", len(main), final_tiv, note="Value = TIV of the main rows.")
    add("File rows", "LOC file - storm-surge (_SS) copies", len(ss_rows), float(peril_tiv(ss_rows, "WS").sum()), note="Value = the flood values the copies carry as windstorm.")
    add("File rows", "LOC file - fire-following (_FF) copies", len(ff_rows), float(peril_tiv(ff_rows, "EQ").sum()), note="Value = the fire values the copies carry as earthquake.")
    add("File rows", "LOC file - total rows", len(loc))
    add("File rows", "ACC file - main rows (policy lines)", len(acc_main), final_prem, note="Value = premium, one count per policy.")
    add("File rows", "ACC file - storm-surge (_SS) lines", len(acc_ss))
    add("File rows", "ACC file - fire-following (_FF) lines", len(acc_ff))
    add("File rows", "ACC file - total rows", len(acc))
    for p, nm, _ in PERILS:
        add("Cover on the main rows", f"{nm} ({p}) - locations with value / TIV", int((tp[p] > 0).sum()), float(tp[p].sum()))
    wk = res["work"]
    if "Currency" in wk.columns and len(wk):
        for ccy, g_ in wk.groupby("Currency"):
            add("Currency", f"{ccy} - locations / TIV (values are not converted)", int(len(g_)), float(g_["TIV"].sum()))
    if "POLICYTYPE" in acc_main.columns:
        vc = acc_main["POLICYTYPE"].astype(str).value_counts()
        for p, nm, t in PERILS:
            add("ACC policy lines by peril", f"Policy type {t} - {nm}", int(vc.get(str(t), 0)))
    missing_acc, missing_loc = loc_accts - acc_accts, acc_accts - loc_accts
    dups = int(main.duplicated(["ACCNTNUM", "LOCNUM"]).sum()) if {"ACCNTNUM", "LOCNUM"} <= set(main.columns) else 0
    no_pol = int((main["ACCNTNUM"] == "").sum())

    def chk(name, ok, note=""):
        add("Integrity checks", name, None, None, "OK" if ok else "MISMATCH", "" if ok else note)
    chk("Every account in the LOC file has lines in the ACC file", not missing_acc, f"{len(missing_acc)} account(s) are missing from the ACC file, e.g. {', '.join(sorted(missing_acc)[:3])}")
    chk("Every account in the ACC file has locations in the LOC file", not missing_loc, f"{len(missing_loc)} account(s) have no locations, e.g. {', '.join(sorted(missing_loc)[:3])}")
    chk("No duplicate account + location number in the LOC file", dups == 0, f"{dups} duplicate row(s) - RMS rejects these.")
    chk("Every location has a policy number", no_pol == 0, f"{no_pol} location(s) have no policy number.")
    if len(ss_rows) or len(ff_rows):
        ss_accts = set(ss_rows["ACCNTNUM"].astype(str).str[:-3])
        exp_ss = float(tp.loc[main["ACCNTNUM"].isin(ss_accts), "FL"].sum()) if len(main) else 0.0
        chk("Storm-surge copies carry the flood values of their policies", abs(float(peril_tiv(ss_rows, "WS").sum()) - exp_ss) <= 0.01, "The _SS rows do not carry the flood values.")
        chk("Fire-following copies carry the fire values", abs(float(peril_tiv(ff_rows, "EQ").sum()) - float(tp["FR"].sum())) <= 0.01 or not len(ff_rows), "The _FF rows do not carry the fire values.")
    dt = pd.DataFrame(detail)
    bad = int((sm["Status"] == "MISMATCH").sum() + (dt["Status"] == "MISMATCH").sum())
    review = int(sm["Status"].isin(["CHECK"]).sum())
    if bad:
        headline = "Control totals do NOT agree - the final files differ from the cleansed data, or fail an integrity check."
    elif review:
        headline = "The final files agree with the cleansed data, but a difference from the SOV is not explained - check the mapping."
    else:
        headline = "Control totals agree: the final LOC and ACC files match the cleansed data, and every difference from the SOV is explained."
    return {"summary": sm, "detail": dt, "ok": bad == 0, "review": review, "headline": headline, "final_tiv": final_tiv, "final_premium": final_prem,
            "final_accounts": len(loc_accts), "final_locations": len(main)}


def ct_display(ct: dict):
    """Strings for the screen: counts and TIV with thousands separators, premium with 2 decimals."""
    sm = ct["summary"].copy()
    for c in ("SOV (as received)", "Cleansed minus SOV", "Cleansed (app)", "Final LOC & ACC (main rows)", "Cleansed minus final"):
        sm[c] = [(f"{v:,.2f}" if f == "num2" else f"{v:,.0f}") for v, f in zip(sm[c], sm["fmt"])]
    sm = sm.drop(columns="fmt")
    dt = ct["detail"].copy()
    dt["Count"] = ["" if (v is None or v != v) else f"{int(v):,}" for v in dt["Count"]]
    dt["Value"] = ["" if (v is None or v != v) else f"{v:,.0f}" for v in dt["Value"]]
    return sm, dt


def ct_csv(ct: dict) -> bytes:
    sm = ct["summary"].drop(columns="fmt")
    return (sm.to_csv(index=False) + "\n" + ct["detail"].to_csv(index=False)).encode("utf-8")


def _ct_sheet_rows(ct: dict) -> list:
    sty = {"OK": "good", "Explained": "warn", "CHECK": "warn", "MISMATCH": "bad"}
    rows = [[("Control totals", "title")] + [("", "title")] * 7, [(ct["headline"], "good" if ct["ok"] and not ct["review"] else ("bad" if not ct["ok"] else "warn"))] + [("", "good" if ct["ok"] and not ct["review"] else ("bad" if not ct["ok"] else "warn"))] * 7, []]
    hdr = ["Measure", "SOV (as received)", "Cleansed minus SOV", "Cleansed (app)", "Final LOC & ACC (main rows)", "Cleansed minus final", "Status", "Explanation"]
    rows.append([(h, "header_slate") for h in hdr])
    for _, r_ in ct["summary"].iterrows():
        num = "num2" if r_["fmt"] == "num2" else "int"
        rows.append([(r_["Measure"], "bold")] + [(r_[c], num) for c in hdr[1:6]] + [(r_["Status"], sty.get(r_["Status"], "default")), (r_["Explanation"], "wrap")])
    rows += [[], [("File detail and integrity checks", "section")] + [("", "section")] * 5, [(h, "header_slate") for h in ("Section", "Measure", "Count", "Value", "Status", "Note")]]
    for _, r_ in ct["detail"].iterrows():
        v = r_["Value"]
        rows.append([(r_["Section"], "default"), (r_["Measure"], "bold"), (None if r_["Count"] is None or r_["Count"] != r_["Count"] else r_["Count"], "int"),
                     (None if v is None or v != v else v, "int"), (r_["Status"], sty.get(r_["Status"], "default")) if r_["Status"] else None, (r_["Note"], "wrap")])
    rows += [[], [("How to read this: the SOV figures leave out totals rows; 'Cleansed minus SOV' is explained by the rows left out and the assumptions of the account; "
                   "'Cleansed minus final' must be zero - the final figures are re-read from the exported LOC and ACC.", "note")]]
    return rows


def make_workbook(res: dict, project: dict, mapping: dict, raw_info: list, loc: pd.DataFrame, acc: pd.DataFrame,
                  raw: pd.DataFrame | None = None, file_name: str = "", accepted: dict | None = None, profile: dict | None = None,
                  ct: dict | None = None, include_final: bool = True, snap: dict | None = None) -> bytes:
    accepted = accepted or {}
    S = res["settings"]
    ct = ct or control_totals(res, loc, acc, S)
    pname = f"{profile['name']} v{profile['version']}" if profile else S.get("profile", "")
    if snap:
        pname = f"{snap['account']['name']}" + (f" v{snap['account']['version']}" if snap["account"].get("version") else " (not saved to an account)")
    info = [("Account / program", project.get("name", "")), ("Period", project.get("period", "")), ("Line of business", project.get("lob", "")),
            ("Account profile (mapping file)", pname), ("Source file", file_name), ("Prepared by", project.get("prepared_by", "")), ("Checked by", project.get("checked_by", "")),
            ("Created", _now()), ("App version", f"{APP_VERSION} ({APP_DATE})"), ("Build", BUILD), ("Control totals", "AGREE" if ct["ok"] else "DO NOT AGREE - see the Control Totals sheet"), ("", ""),
            ("Sheets", ""), ("Control Totals", "Locations, accounts, TIV and premium: SOV -> cleansed -> final files, with integrity checks."),
            ("Rules Used", "The rules that made this output: how the account is processed, every assumption, the run decisions and the file fingerprints. The same content is in Rules_Used.json."),
            ("Data Assumptions", "Reconciliation, columns used, rows removed, corrections and accepted warnings."),
            ("Contract (ACC)", "The final ACC file exactly as exported (every row)." if include_final else "Not included (switched off when the workbook was built)."),
            ("Location (LOC)", "The final LOC file exactly as exported (every row, including any storm-surge and fire-following copies)." if include_final else "Not included (switched off when the workbook was built)."),
            ("Working", "Cleansed rows next to the original SOV text, with any issues flagged."),
            ("QC", "Every check, its result and the Excel rows affected."), ("Corrections", "Every manual correction made in the app."),
            ("Mapping", "Every SOV column, the field it feeds and where that mapping came from."), ("Codes", "Construction and occupancy descriptions and the codes applied."), ("SOV", "The original SOV (if included).")]
    readme = [[(f"{APP_TITLE} - {project.get('name') or 'cleansed account'}", "title"), ("", "title")], []]
    for k, v in info:
        readme.append([(k, "boldtop"), (v, "wrap")] if k else [])
    sheets = [sheet_from_rows("ReadMe", readme, widths={0: 30, 1: 90}, merges=["A1:B1"])]
    sheets.append(sheet_from_rows("Control Totals", _ct_sheet_rows(ct), widths={0: 34, 1: 20, 2: 20, 3: 20, 4: 26, 5: 20, 6: 14, 7: 80}, merges=["A1:H1", "A2:H2"]))
    if snap:
        sheets.append(_rules_sheet(snap))

    r = res["recon"]
    rm = r["Removed rows"]
    by_key = {}
    for col, key in mapping.items():
        if key:
            by_key.setdefault(key, []).append(col)

    def used(*keys):
        cols = [c for k in keys for c in by_key.get(k, [])]
        return ", ".join(cols) or "not mapped"
    tiv_diff_pct = (r["TIV difference"] / r["SOV TIV (mapped value columns)"] * 100) if r["SOV TIV (mapped value columns)"] else 0.0
    q = res["qc"]
    dup_loc_rows = q.loc[q["ID"] == "Q03", "Rows"].sum()
    acc_txt = "; ".join(f"{k} - {CHECKS[k][1]}: {v or 'accepted'}" for k, v in accepted.items()) or "None"
    off_txt = ", ".join(f"{k} ({CHECKS[k][1]})" for k in (S.get("skip_checks") or [])) or "None"
    da = [("Data Assumptions", None, "title"),
          ("Account name", project.get("name", ""), ""), ("What is in the SOV?", file_name, ""), ("Account profile", pname, ""),
          ("Currency", r["Currency"], ""), ("", None, ""),
          ("Reconciliation", None, "head"),
          ("SOV account TIV", r["SOV TIV (mapped value columns)"], "num"), ("Cleansed TIV", r["Cleansed TIV"], "num"),
          ("Difference in TIV", r["TIV difference"], "num"), ("Difference (%)", round(tiv_diff_pct, 2), "num"), ("Reason of difference", r["Reasons"], ""),
          ("Original location count", r["SOV rows"], "int"), ("Cleansed location count", r["Cleansed rows"], "int"), ("Difference in location count", r["Row difference"], "int"),
          ("Prorated TIV", r["Prorated TIV"], "num"), ("Prorated TIV (%)", round(r["Prorated %"], 2), "num"), ("Blanket TIV added", r["Blanket TIV"], "num"), ("", None, ""),
          ("Columns used", None, "head"),
          ("Building", used("Building Value"), ""), ("Contents", used("Content Value"), ""), ("BI", used("BI Value"), ""), ("Limit", used("Limit"), ""),
          ("Construction", "default code " + str(S["default_con"]) if S["use_default_codes"] else used("Construction Description"), ""),
          ("Occupancy", "default code " + str(S["default_occ"]) if S["use_default_codes"] else used("Occupancy Description"), ""),
          ("Number of stories", used("No of stories description"), ""), ("Year built", used("Yearbuilt description"), ""), ("Floor area", used("FloorArea_Description"), ""),
          ("Secondary attributes", used("RoofGeometry_Description", "RoofPitch_Description", "RoofAge_Description", "RoofFrame_Description", "RoofSys_Description",
                                         "Fire Sprinklers_Description"), ""),
          ("", None, ""),
          ("Assumptions", None, "head"),
          ("Duplicated locations (same policy and location number)", int(dup_loc_rows), "int"),
          ("Rows deleted by you (Excel rows)", _rows_text(rm["user"]), ""), ("Totals rows left out automatically (Excel rows)", _rows_text(rm["totals"]), ""),
          ("Duplicate rows removed (Excel rows)", _rows_text(rm["dups"]), ""), ("Rows deleted by row rules (Excel rows)", _rows_text(rm.get("rules", [])), ""), ("Non-modellable rows removed and prorated (Excel rows)", _rows_text(rm["nonmod"]), ""),
          ("Text cleaning applied", "; ".join(text_report_sentence(x) for x in r.get("Text cleaning", [])) or "None", ""),
          ("Manual corrections made in the app", len(res["edit_log"]), "int"), ("Warnings accepted", acc_txt, ""), ("Checks switched off for this account", off_txt, ""),
          ("Limits or deductibles used from the SOV", "Yes" if r["Limits/deductibles from SOV"] else "No", ""),
          ("Fixed value per location", f"{float(S['fixed_value']):,.0f}" if S["value_mode"] == "fixed" else "No - values from the SOV", ""),
          ("Perils", ", ".join(p for p, _, _ in PERILS if S[f"peril_{p}"]), ""), ("Blank exclusion flag means", "covered" if S["blank_means_covered"] else "excluded", ""),
          ("BI period of indemnity (months)", S["bi_months"], ""), ("Text dates in the SOV are read", "Day first" if S["dayfirst"] else "Month first", ""), ("Dates written in the files", _CHOICES["date_out"].get(S["date_out"], S["date_out"]), ""),
          ("Year built written as", ("4-digit year" if S["year_format"] == "year" else "01/01/yyyy") + (f", capped at {S['year_cap']}" if S["year_cap"] else ""), ""),
          ("Location number", {"auto": "SOV's", "sequential": "1,2,3 within each policy", "global": "1,2,3 across the file", "policy": "the policy number"}[S["locnum_mode"]], ""),
          ("Country when blank", S["country_default"], ""), ("Storm surge / fire following copies", ("Yes (storm surge: " + ("flood policies only" if S["ss_scope"] == "flood_policies" else "all policies") + ")") if S["ss_ff"] else "No", ""),
          ("File format", {"csv": "CSV (comma separated)", "txt": "TXT (tab separated)"}.get(S.get("export_format", "csv"), S.get("export_format", "")), ""),
          ("Prepared by", project.get("prepared_by", ""), ""), ("Checked by", project.get("checked_by", ""), ""),
          ("App version", f"{APP_VERSION} ({APP_DATE})", ""), ("Notes", project.get("notes", ""), "")]
    da_rows = []
    for k, v, kind in da:
        if kind == "title":
            da_rows.append([(k, "title"), ("", "title")])
        elif kind == "head":
            da_rows.append([(k, "section"), ("", "section")])
        elif not k:
            da_rows.append([])
        else:
            da_rows.append([(k, "boldtop"), (v, {"num": "num2", "int": "int"}.get(kind, "wrap")) if v is not None else None])
    sheets.append(sheet_from_rows("Data Assumptions", da_rows, widths={0: 52, 1: 90}))
    if include_final:
        sheets.append(sheet_from_df("Contract (ACC)", acc, numeric_cols=_numeric_cols(acc)))
        sheets.append(sheet_from_df("Location (LOC)", loc, numeric_cols=_numeric_cols(loc)))
    work = res["work"].copy().drop(columns=["_id"])
    dfmt = S.get("date_out", "%m/%d/%Y")                                   # the Working sheet shows dates the way the files do
    for c in ("inc", "exp"):
        work[c] = work[c].dt.strftime(dfmt).fillna("")
    for c in ("Inception (SOV)", "Expiry (SOV)"):
        if c in work.columns:
            work[c] = work[c].map(lambda x: pd.Timestamp(str(x)[:10]).strftime(dfmt) if re.fullmatch(r"\d{4}-\d{2}-\d{2}( 00:00:00)?", str(x)) else x)
    sheets.append(sheet_from_df("Working", work))
    qc = res["qc"].copy()
    qc["Accepted"] = qc["ID"].map(lambda i: ("Yes - " + accepted[i]) if i in accepted else "")
    sheets.append(sheet_from_df("QC", qc))
    sheets.append(sheet_from_df("Corrections", pd.DataFrame(res["edit_log"], columns=["Excel row", "Field", "SOV value", "New value"])))
    if snap:
        sheets.append(_mapping_sheet(snap))
    else:
        sheets.append(sheet_from_df("Mapping", pd.DataFrame([{"SOV column": c, "Field": FIELD_BY_KEY[k][1] if k in FIELD_BY_KEY else "", "Group": FIELD_BY_KEY[k][2] if k in FIELD_BY_KEY else ""}
                                                              for c, k in mapping.items() if k], columns=["SOV column", "Field", "Group"])))
    codes = []
    for kind, label in (("con", "Construction"), ("occ", "Occupancy")):
        t = res["tables"][kind]
        for _, rr in t.iterrows():
            codes.append({"Type": label, "Description": rr["desc"], "Code": rr["code"], "Meaning": rr["label"], "Source": rr["src"], "Locations": rr["locs"], "TIV": rr["tiv"]})
    sheets.append(sheet_from_df("Codes", pd.DataFrame(codes, columns=["Type", "Description", "Code", "Meaning", "Source", "Locations", "TIV"])))
    if raw is not None:
        sheets.append(sheet_from_df("SOV", raw.drop(columns=[c for c in ("_row", "_id") if c in raw.columns]), header="header_slate"))
    return write_xlsx(sheets, level=3)


def make_zip(files: dict) -> bytes:
    bio = io.BytesIO()
    with zipfile.ZipFile(bio, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in files.items():
            already = name.lower().endswith((".xlsx", ".zip", ".xlsb"))         # already compressed: store, do not squeeze again
            z.writestr(zipfile.ZipInfo(name, date_time=time.localtime()[:6]), data, compress_type=zipfile.ZIP_STORED if already else zipfile.ZIP_DEFLATED, compresslevel=None if already else 6)
    return bio.getvalue()


# ----------------------------------------------------------------------------------------------------------------------
# Rules: what an account is made of, how it is versioned, and how every run is recorded so it can be replayed
#   Account rules  = mapping + assumptions + codes. Saved the moment they change (the working copy); a version is frozen automatically
#                    the first time an output is downloaded, so every output names the exact rules that made it.
#   Run decisions  = rows excluded, corrections, accepted warnings. They belong to one run and are recorded with its output.
#   Rules file     = Rules_Used.json, written with every output: the full mapping, every assumption, every code used, the run decisions,
#                    the input fingerprint and the output fingerprints. Load it with the SOV to rebuild the same files.
# ----------------------------------------------------------------------------------------------------------------------
SNAPSHOT_FORMAT = "rms-cleansing-rules"
SNAPSHOT_SCHEMA = 2
KEEP_SNAPSHOTS = 25

RULE_GROUPS = [
    ("rows", "Row rules", "Delete a row, or change a value, when a test is true. Applied first, in the order listed - for example remove policies that are not PD, or set a negative premium to 0."),
    ("ident", "Identifiers & ACC file", "How policies and locations are numbered and named, and what is written to the ACC file."),
    ("values", "Values & premium", "Where a location's value comes from, the currency, and how premium is counted."),
    ("cover", "Perils & cover", "Which perils are modelled, and which are excluded for a location."),
    ("terms", "Deductibles & limits", "Where the site deductible and site limit come from."),
    ("build", "Construction, occupancy & year", "Codes for construction and occupancy, and how the year built is written."),
    ("addr", "Address & country", "How addresses, ZIP codes and countries are written."),
    ("text", "Text cleaning", "Clean names and addresses: which characters stay, words to remove, accents, a maximum length and case. One rule per field. Policy numbers and location numbers are never changed."),
    ("dates", "Dates", "How dates are read and written."),
    ("cols", "LOC columns: fixed, blank and copied", "Columns that carry a fixed value, are left blank, or copy text from the SOV."),
    ("out", "Files & SS / FF copies", "File format, layout, names, and the storm-surge / fire-following copies."),
    ("checks", "Checks & cleaning", "Checks that do not apply to this account, and blanks filled from the row above."),
]
_KEYS_BY_GROUP = {
    "rows": "row_rules",
    "ident": "locnum_mode locnum_prefix locname_mode locname_star_fallback acc_name_mode acc_usertxt1_lob acc_usertxt2_chars policynum_chars lob_rule userid1_from_extras userid1_max userid1_parts acc_constants cedant_name cedant_id blanket_limit",
    "values": "value_mode fixed_value limit_as_building value_zero_default currency bi_months premium_basis premium_abs",
    "cover": "peril_EQ peril_WS peril_TO peril_FL peril_FR blank_means_covered excl_tokens lob_perils uncovered_zeros",
    "terms": "ded_mode ded_fixed wind_pct_ded ded_suffix_table sitelim_mode",
    "build": "use_default_codes default_con default_occ unknown_con unknown_occ occ_from_con bldgs_min year_format unknown_year unknown_year_offset year_cap",
    "addr": "address_clean strip_unit_words zip5 country_default city_digit_blank fix_territories",
    "text": "text_rules",
    "dates": "dayfirst date_out exp_default_days",
    "cols": "loc_constants loc_text_copy loc_blank_cols loc_currency_blank omit_cv23 combined_ded cv_extras eqslins_mode designcode_mode copies_designcode copies_sitelim_zero",
    "out": "export_format export_layout file_loc file_acc ss_ff ss_scope",
    "checks": "skip_checks fill_down",
}
GROUP_KEYS = {g: v.split() for g, v in _KEYS_BY_GROUP.items()}
_CHOICES = {
    "locnum_mode": {"auto": "The SOV's number (blanks numbered 1, 2, 3 within the policy)", "sequential": "Renumber 1, 2, 3 within each policy", "global": "Number every location 1, 2, 3 across the file", "policy": "The policy number"},
    "locname_mode": {"sov": "The SOV's name", "prefix": "Location number _ SOV name", "locnum": "The location number", "policy": "The policy number", "insured": "The insured name"},
    "acc_name_mode": {"insured": "The insured name (or the policy number)", "policy": "The policy number", "first_locname": "The name of the policy's first location"},
    "designcode_mode": {"constant": "From the fixed LOC columns", "wind_flood_policy": "1 when the account has wind and flood, else 0 (SS engine)", "flood_policy": "1 when the account has wind and flood, else 0 (SS engine)"},
    "ss_scope": {"all": "Every policy", "flood_policies": "Policies with flood cover only", "wind_flood_policies": "Policies with wind and flood cover (SS engine)"},
    "export_format": {"csv": "CSV (comma separated, .csv)", "txt": "TXT (tab separated, .txt)"},
    "export_layout": LAYOUT_LABELS,
    "ded_mode": {"column": "The mapped deductible column", "fixed": "A fixed amount", "none": "None (0)"},
    "sitelim_mode": {"none": "Not set", "tiv": "Location TIV", "column": "The mapped limit column"},
    "value_mode": {"sov": "From the SOV", "fixed": "A fixed value per location"},
    "premium_basis": {"sum": "Add up the location premiums", "first": "Take the first row of each policy"},
    "year_format": {"year": "4-digit year (RMS import)", "legacy": "01/01/yyyy (legacy)"},
    "address_clean": {"full": "Clean it (remove punctuation)", "light": "Keep it as it is"},
    "date_out": {"%d/%m/%Y": "dd/mm/yyyy (UK)", "%m/%d/%Y": "mm/dd/yyyy (US)", "%Y-%m-%d": "yyyy-mm-dd (ISO)"},
    "eqslins_mode": {"constant": "From the fixed LOC columns", "occ_residential": "0 when the occupancy is residential (1), else 1"},
}
_BOOL = "dayfirst strip_unit_words zip5 wind_pct_ded peril_EQ peril_WS peril_TO peril_FL peril_FR blank_means_covered uncovered_zeros limit_as_building use_default_codes premium_abs userid1_from_extras fix_territories ss_ff occ_from_con acc_usertxt1_lob cv_extras locname_star_fallback city_digit_blank loc_currency_blank omit_cv23 copies_sitelim_zero".split()
_INT = "year_cap bi_months bldgs_min userid1_max acc_usertxt2_chars policynum_chars unknown_year_offset exp_default_days".split()
_FLOAT = "ded_fixed fixed_value value_zero_default".split()
_TEXT = "currency country_default unknown_year default_con default_occ unknown_con unknown_occ locnum_prefix cedant_name cedant_id blanket_limit combined_ded copies_designcode file_loc file_acc".split()
_SPECIAL = {"loc_constants": "kv", "acc_constants": "kv", "loc_text_copy": "kv", "ded_suffix_table": "kvnum", "excl_tokens": "list", "lob_perils": "lobperils",
            "userid1_parts": "parts", "lob_rule": "lobrule", "skip_checks": "checks", "loc_blank_cols": "locmulti", "fill_down": "fieldmulti", "row_rules": "rowrules", "text_rules": "textrules"}
REG = {}
for _g, _keys in GROUP_KEYS.items():
    for _k in _keys:
        if _k in _CHOICES:
            _kind = "choice"
        elif _k in _BOOL:
            _kind = "bool"
        elif _k in _INT:
            _kind = "int"
        elif _k in _FLOAT:
            _kind = "float"
        elif _k in _TEXT:
            _kind = "text"
        else:
            _kind = _SPECIAL[_k]
        REG[_k] = (_g, _kind, _CHOICES.get(_k))
GROUP_TITLE = {g: t for g, t, _ in RULE_GROUPS}


def _flabel(f):
    return FIELD_BY_KEY[f][1] if f in FIELD_BY_KEY else "not used"


def rules_content(p: dict) -> dict:
    """The complete content of an account's rules, in one canonical shape: columns, EVERY assumption, and codes."""
    cols = {k: {"o": e.get("o", k), "f": (e.get("f") or "-")} for k, e in (p.get("columns") or {}).items()}
    c = p.get("codes") or {}
    codes = {"con": {k: {"c": v["c"], "d": v.get("d", k)} for k, v in (c.get("con") or {}).items()},
             "occ": {k: {"c": v["c"], "d": v.get("d", k)} for k, v in (c.get("occ") or {}).items()},
             "sec": {col: dict(d) for col, d in (c.get("sec") or {}).items()}}
    return {"columns": cols, "settings": copy.deepcopy(profile_effective_settings(p)), "codes": codes}


def rules_hash(content: dict) -> str:
    """Short fingerprint of the rules. Ignores the capitalisation of header names; everything that changes a result changes it."""
    c = {"columns": {k: e["f"] for k, e in content["columns"].items()},
         "settings": content["settings"],
         "codes": {"con": {k: v["c"] for k, v in content["codes"]["con"].items()}, "occ": {k: v["c"] for k, v in content["codes"]["occ"].items()}, "sec": content["codes"]["sec"]}}
    return hashlib.sha256(json.dumps(c, sort_keys=True, ensure_ascii=False, default=str).encode("utf-8")).hexdigest()[:12]


def content_diff(old: dict, new: dict) -> list:
    """Plain-English list of what differs between two rule contents."""
    out = []
    oc, nc = old.get("columns", {}), new.get("columns", {})
    added = [e for k, e in nc.items() if k not in oc]
    for k, e in nc.items():
        if k in oc and (oc[k].get("f") or "-") != (e.get("f") or "-"):
            out.append(f"Column '{e.get('o', k)}': {_flabel(oc[k].get('f'))} -> {_flabel(e.get('f'))}")
    if 0 < len(added) <= 12:
        out += [f"Column '{e.get('o')}' added: {_flabel(e.get('f'))}" for e in added]
    elif added:
        out.append(f"{len(added)} columns added ({sum(1 for e in added if e.get('f') not in ('-', None))} mapped, the rest not used)")
    out += [f"Column '{e.get('o', k)}' removed" for k, e in oc.items() if k not in nc]
    os_, ns = old.get("settings", {}), new.get("settings", {})
    for k in PROFILE_KEYS:
        a, b = os_.get(k, DEFAULTS[k]), ns.get(k, DEFAULTS[k])
        if k == "row_rules":
            out += _row_rule_diff(a, b)
            continue
        if k == "text_rules":
            out += _text_rule_diff(a, b)
            continue
        if a != b:
            out.append(f"{SETTING_INFO.get(k, (k,))[0]}: {fmt_value(a)} -> {fmt_value(b)}")
    for kind, lab in (("con", "construction"), ("occ", "occupancy")):
        o, n = old.get("codes", {}).get(kind, {}), new.get("codes", {}).get(kind, {})
        for nd, e in n.items():
            if nd not in o or o[nd]["c"] != e["c"]:
                out.append(f"Code for {lab} '{e.get('d', nd)}': {o[nd]['c'] if nd in o else 'none'} -> {e['c']}")
        out += [f"Code for {lab} '{e.get('d', nd)}' removed" for nd, e in o.items() if nd not in n]
    for col, d in new.get("codes", {}).get("sec", {}).items():
        for desc, code in d.items():
            if old.get("codes", {}).get("sec", {}).get(col, {}).get(desc) != code:
                out.append(f"Code for {col} '{desc}' -> {code}")
    return out


SRC_LABELS = {"Profile": "Account rules", "Library": "Shared library", "Similar": "Similar to a known header", "Suggested": "Guessed from the header", "Replay": "Rules file", "": "Not mapped", None: "Not mapped"}
_COMBINE_TEXT = {"first": "first non-blank value", "sum": "added to the other columns mapped here", "join": "joined with the other columns mapped here", "list": "tried in order"}


def _cols_by_field(columns) -> dict:
    out = {}
    for c in columns:
        h, f = c["header"], c["field"]
        if f and f != "-":
            out.setdefault(f, []).append(h)
    return out


def describe_rules(S: dict, cols: dict | None = None) -> list:
    """What the rules do, in plain English: a list of (topic, sentence). cols = field key -> [SOV headers mapped to it]."""
    cols = cols or {}
    out = []

    def c(k):
        h = cols.get(k) or []
        return ("'" + "', '".join(h) + "'") if h else "(no column mapped)"

    def ci(k):                                              # the same, for use inside brackets
        return c(k).strip("()")

    def add(t, s):
        out.append((t, s))
    for r_ in S.get("row_rules") or []:
        add("Row rules", describe_row_rule(r_))
    add("Identifiers", f"Policies are identified by {c('ACCNTNUM')}.")
    ln = {"auto": f"taken from {c('LOCNUM')} (blanks numbered 1, 2, 3 within the policy)", "sequential": "numbered 1, 2, 3 within each policy", "global": "numbered 1, 2, 3 across the whole file", "policy": "the policy number"}[S["locnum_mode"]]
    add("Identifiers", f"Location number: {ln}" + (f", with the prefix {S['locnum_prefix']}." if S["locnum_prefix"] else "."))
    nm = {"sov": f"taken from {c('Location Name description')} (the location number where blank)", "prefix": "the location number, an underscore, then the SOV name", "locnum": "the location number", "policy": "the policy number", "insured": f"the insured name from {c('ACCNTNAME')}"}[S["locname_mode"]]
    add("Identifiers", f"Location name: {nm}." + (" Where the name contains * it is replaced by policy number + location number." if S["locname_star_fallback"] else ""))
    add("Identifiers", "ACC account name: " + {"insured": f"the insured name ({ci('ACCNTNAME')}), or the policy number when blank", "policy": "the policy number", "first_locname": "the name of the policy's first location"}[S["acc_name_mode"]] + ".")
    if S["userid1_parts"]:
        add("Identifiers", "USERID1 is built from " + " + ".join(f"'{p_.get('col')}'" + (" (first word)" if p_.get("first_word") else "") for p_ in S["userid1_parts"]) + " joined with _.")
    elif S["userid1_from_extras"]:
        add("Identifiers", f"USERID1 is built from the firm ({ci('Firm')}), office ({ci('UwOfc')}) and program ({ci('ProgName')}) when they are mapped.")
    lr = S.get("lob_rule") or {}
    if lr.get("field"):
        add("Identifiers", f"Line of business is '{lr.get('yes')}' where {lr['field']} is one of {', '.join(str(x) for x in lr.get('values', []))}, otherwise '{lr.get('no')}'.")
    elif cols.get("LOB"):
        add("Identifiers", f"Line of business comes from {c('LOB')}.")
    if S["acc_constants"]:
        add("Identifiers", "Fixed ACC columns: " + ", ".join(f"{k} = {v}" for k, v in S["acc_constants"].items()) + ".")
    if S["value_mode"] == "fixed":
        add("Values", f"Every location is valued at {float(S['fixed_value']):,.0f}; the SOV's own values are not used.")
    else:
        add("Values", f"A location's value is building ({ci('Building Value')}) + contents ({ci('Content Value')}) + business income ({ci('BI Value')}).")
        if S["limit_as_building"]:
            add("Values", f"Where a row has no value, the limit ({ci('Limit')}) is used as the building value.")
        if float(S["value_zero_default"] or 0) > 0:
            add("Values", f"Where the value is zero, blank or text such as '-', {float(S['value_zero_default']):,.0f} is used.")
    ccy = (f"Currency comes from {c('Currency')} (symbols and names such as $ or Pounds are understood) and is {S['currency']} where the SOV has none." if cols.get("Currency")
           else f"Every value is in {S['currency']} (no currency column is mapped).")
    add("Values", ccy + (" Currency columns on the LOC are left blank." if S["loc_currency_blank"] else " Every currency column on the LOC and ACC is filled.") + f" Business income carries a {S['bi_months']}-month period of indemnity.")
    add("Values", f"Premium ({ci('Premium')}) is " + ("added up over each policy's rows" if S["premium_basis"] == "sum" else "taken from the first row of each policy") + (", using absolute values." if S["premium_abs"] else "."))
    perils = [p for p, _, _ in PERILS if S[f"peril_{p}"]]
    add("Cover", "Perils modelled: " + (", ".join(perils) if perils else "none") + ".")
    for p, k, nm_ in (("EQ", "Earthquake Exclusion", "Earthquake"), ("WS", "Wind Hail Exclusion", "Windstorm and tornado"), ("FL", "Flood Exclusion", "Flood")):
        if cols.get(k):
            add("Cover", f"{nm_} is excluded where {c(k)} says Y" + (" or " + ", ".join(S["excl_tokens"]) if S["excl_tokens"] else "") + f"; a blank means {'covered' if S['blank_means_covered'] else 'excluded'}.")
    for p, lobs in (S.get("lob_perils") or {}).items():
        add("Cover", f"{p} is covered only where the line of business is {', '.join(lobs)}.")
    if S["uncovered_zeros"]:
        add("Cover", "Perils that are not covered still carry zeros for contents and BI, the period of indemnity and the combined deductible.")
    if S["ded_mode"] == "fixed":
        add("Deductibles", f"The site deductible is a fixed {float(S['ded_fixed']):,.0f}.")
    elif S["ded_mode"] == "none":
        add("Deductibles", "No site deductible is applied.")
    elif S["ded_suffix_table"]:
        add("Deductibles", "The site deductible is looked up from the policy suffix: " + ", ".join(f"{k} = {float(v):,.0f}" for k, v in S["ded_suffix_table"].items()) + ".")
    else:
        add("Deductibles", f"The site deductible comes from {c('Deductible')} (for 1,000/2,500 the last number is used; a % is read as a percentage)." + (f" Windstorm and tornado use {c('Wind Deductible')}." if cols.get("Wind Deductible") else ""))
    if S.get("wind_pct_ded"):
        add("Deductibles", f"A percentage in the wind column ({ci('Wind Hail Exclusion')}), such as 5%, is the windstorm and tornado deductible (written 0.05); rows with no % there use the site deductible.")
    add("Deductibles", {"none": "No site limit is written.", "tiv": "The site limit equals the location's value.", "column": f"The site limit comes from {c('Limit')}."}[S["sitelim_mode"]])
    if S["use_default_codes"]:
        add("Building", f"Every location gets construction code {S['default_con']} and occupancy code {S['default_occ']}.")
    else:
        add("Building", f"Construction is matched from {c('Construction Description')} to an RMS code; " + (f"occupancy is looked up from the construction text." if S["occ_from_con"] else f"occupancy from {c('Occupancy Description')} to an ATC code.") + f" Anything unmatched gets {S['unknown_con']} / {S['unknown_occ']}.")
    add("Building", f"Year built ({ci('Yearbuilt description')}) is written as " + ("a 4-digit year" if S["year_format"] == "year" else "01/01/yyyy") + (f"; unknown becomes {S['unknown_year']}" if S["year_format"] == "year" else (f"; unknown becomes 01/01/(latest policy year - {S['unknown_year_offset']})" if S["unknown_year_offset"] else "; unknown becomes 01/01/9999")) + (f"; years above {S['year_cap']} are capped." if S["year_cap"] else "."))
    add("Building", ("A blank number of buildings stays 0." if int(S["bldgs_min"]) == 0 else "A blank or 0 number of buildings becomes 1."))
    add("Address", ("Street, city and county are kept exactly as in the SOV." if S["address_clean"] == "light" else "Street, city and county are cleaned (accents and punctuation removed" + (", Suite / Unit / Floor words removed" if S["strip_unit_words"] else "") + ").") + (" US ZIP codes are cut to 5 digits (77521-2291 becomes 77521)." if S["zip5"] else " ZIP codes are kept exactly as in the SOV."))
    add("Address", f"A blank country becomes {S['country_default']}." + (" Puerto Rico and the US Virgin Islands get their own country code." if S["fix_territories"] else "") + (" A city that starts with a number is left blank." if S["city_digit_blank"] else ""))
    for r_ in S.get("text_rules") or []:
        add("Text cleaning", describe_text_rule(r_))
    if S.get("text_rules"):
        add("Text cleaning", "Policy numbers and location numbers are never changed. A field with a text rule uses it instead of the 'Address text' setting. PO Box addresses are kept and flagged (check Q15).")
    add("Dates", "Dates typed as text in the SOV are read " + ("day first (dd/mm/yyyy)" if S["dayfirst"] else "month first (mm/dd/yyyy)") + " (real Excel dates are never ambiguous); every date in the files is written as " + f"{_CHOICES['date_out'].get(S['date_out'], S['date_out'])}." + (f" A blank expiry is inception + {S['exp_default_days']} days." if S["exp_default_days"] else ""))
    if S["loc_constants"]:
        add("LOC columns", "Fixed LOC columns (used where the SOV is blank): " + ", ".join(f"{k} = {v}" for k, v in S["loc_constants"].items()) + ".")
    if S["loc_text_copy"]:
        add("LOC columns", "Text copied from the SOV: " + ", ".join(f"{k} <- {v}" for k, v in S["loc_text_copy"].items()) + ".")
    if S["loc_blank_cols"]:
        add("LOC columns", "Always blank: " + ", ".join(S["loc_blank_cols"]) + ".")
    if S["loc_currency_blank"]:
        add("LOC columns", "No currency is written on the LOC file.")
    add("LOC columns", "DESIGNCODE on the main rows: " + _CHOICES["designcode_mode"].get(S["designcode_mode"], S["designcode_mode"]) + f"; on the SS and FF copies it is {S['copies_designcode']}.")
    add("Files", f"Files are {_CHOICES['export_format'].get(S['export_format'], S['export_format'])} in the '{LAYOUT_LABELS.get(S['export_layout'], S['export_layout'])}' layout, named {S['file_loc']} and {S['file_acc']}.")
    if S["ss_ff"]:
        add("Files", "Storm-surge (_SS) copies are made for " + _CHOICES["ss_scope"].get(S["ss_scope"], S["ss_scope"]).lower() + "; fire-following (_FF) copies for every policy.")
    else:
        add("Files", "No storm-surge or fire-following copies are made.")
    if S["skip_checks"]:
        add("Checks", "Checks switched off: " + ", ".join(f"{k} ({CHECKS[k][1]})" for k in S["skip_checks"] if k in CHECKS) + ".")
    if S["fill_down"]:
        add("Checks", "Blanks filled from the row above: " + ", ".join(_flabel(f) for f in S["fill_down"]) + ".")
    return out


def _sha(b: bytes) -> str:
    return hashlib.sha256(b).hexdigest()


def build_snapshot(S: dict, mapping: dict, map_src: dict, samples: dict, res: dict, project: dict, raw: pd.DataFrame, raw_info: list, file_name: str, file_sha: str | None,
                   file_size: int | None, account: dict, edits: dict | None, ack: dict | None, outputs: dict | None = None, ct: dict | None = None) -> dict:
    """Everything needed to understand and to repeat one run. Written as Rules_Used.json with every output."""
    cols = [{"header": c, "field": (f or "-"), "field_label": _flabel(f), "source": SRC_LABELS.get(map_src.get(c), "Not mapped"), "example": samples.get(c, "")} for c, f in mapping.items()]
    rowinfo = raw.set_index("_id")[["_row"] + (["SOV sheet"] if "SOV sheet" in raw.columns else [])] if len(raw) else None
    corr = []
    for rid, d in sorted((edits or {}).items()):
        for fk, v in d.items():
            if rowinfo is not None and int(rid) in rowinfo.index:
                ri = rowinfo.loc[int(rid)]
                corr.append({"row": int(ri["_row"]), "sheet": (ri["SOV sheet"] if "SOV sheet" in rowinfo.columns else ""), "field": fk, "value": v})
    tabs = res["tables"]
    codes = {"construction": [{"description": r["desc"], "code": r["code"], "matched_by": r["src"], "locations": int(r["locs"])} for _, r in tabs["con"].iterrows()],
             "occupancy": [{"description": r["desc"], "code": r["code"], "matched_by": r["src"], "locations": int(r["locs"])} for _, r in tabs["occ"].iterrows()],
             "roof_and_other": res.get("sec_used", {})}
    snap = {
        "format": SNAPSHOT_FORMAT, "schema": SNAPSHOT_SCHEMA,
        "engine": {"app": APP_VERSION, "date": APP_DATE, "build": BUILD}, "created": _now(), "by": _who(),
        "account": account,
        "project": {k: project.get(k, "") for k in PROJECT_DEFAULTS},
        "input": {"file": file_name, "size": file_size, "sha256": file_sha, "sheets": [{"sheet": i.get("sheet"), "header_row": i.get("header_row"), "rows": i.get("rows"), "columns": i.get("cols")} for i in raw_info],
                  "rows": int(len(raw)), "geocoded_rows_used": int(((res["work"]["Geocode level"] != "") & (res["work"]["Geocode level"] != "USER_DEFINED")).sum()) if "Geocode level" in res["work"] else 0},
        "columns": cols,
        "assumptions": {k: copy.deepcopy(S[k]) for k in PROFILE_KEYS},
        "codes": codes,
        "run": {**{k: S[k] for k in PER_ACCOUNT_KEYS}, "corrections": corr, "accepted_warnings": dict(ack or {}), "row_rules_applied": res.get("recon", {}).get("Row rules", []),
                  "text_cleaning_applied": res.get("recon", {}).get("Text cleaning", [])},
        "description": describe_rules(S, _cols_by_field(cols)),
    }
    if outputs:
        snap["outputs"] = outputs
    if ct:
        snap["control_totals"] = {"headline": ct["headline"], "ok": bool(ct["ok"]),
                                  "rows": [{"measure": r_["Measure"], "sov": r_["SOV (as received)"], "cleansed": r_["Cleansed (app)"], "final": r_["Final LOC & ACC (main rows)"], "status": r_["Status"]} for _, r_ in ct["summary"].iterrows()]}
    return snap


def parse_snapshot(data: bytes) -> dict:
    try:
        snap = json.loads(data.decode("utf-8-sig"))
    except Exception:
        raise ValueError("That file is not a Rules file (it is not readable JSON).")
    if not isinstance(snap, dict) or snap.get("format") != SNAPSHOT_FORMAT:
        raise ValueError("That file is not a Rules file. Use the Rules_Used.json that comes with an output.")
    for k in ("columns", "assumptions", "account"):
        if k not in snap:
            raise ValueError(f"The Rules file is incomplete (no '{k}').")
    return snap


def snapshot_overrides(snap: dict) -> dict:
    """The code choices of a run as overrides: they win over the library, so a replay never depends on what the library has learned since."""
    cd = snap.get("codes", {})
    return {"con": {norm_desc(e["description"]): str(e["code"]) for e in cd.get("construction", []) if e.get("description")},
            "occ": {norm_desc(e["description"]): str(e["code"]) for e in cd.get("occupancy", []) if e.get("description")},
            "sec": {col: dict(d) for col, d in (cd.get("roof_and_other") or {}).items()}}


def snapshot_to_state(snap: dict, columns: list) -> dict:
    """Apply a Rules file to a SOV with these columns -> {S, mapping, map_src, missing, extra, ov, project, corrections, ack}. Pure: nothing is saved."""
    S = {k: copy.deepcopy(DEFAULTS[k]) for k in PROFILE_KEYS}
    for k, v in snap["assumptions"].items():
        if k in PROFILE_KEYS:
            S[k] = copy.deepcopy(v)
    for k, v in (snap.get("run") or {}).items():
        if k in PER_ACCOUNT_KEYS:
            S[k] = copy.deepcopy(v)
    by_canon = {canon_key(e["header"]): e for e in snap["columns"]}
    mapping, src, extra = {}, {}, []
    for c in columns:
        e = by_canon.get(canon_key(c))
        if e is not None:
            mapping[c] = "" if e["field"] == "-" else e["field"]
            src[c] = "Replay"
        else:
            mapping[c], src[c] = "", ""
            extra.append(c)
    have = {canon_key(c) for c in columns}
    missing = [e["header"] for e in snap["columns"] if canon_key(e["header"]) not in have and e["field"] != "-"]
    return {"S": S, "mapping": mapping, "map_src": src, "missing": missing, "extra": extra, "ov": snapshot_overrides(snap), "project": dict(snap.get("project") or {}),
            "corrections": list((snap.get("run") or {}).get("corrections") or []), "ack": dict((snap.get("run") or {}).get("accepted_warnings") or {})}


def corrections_to_edits(corrections: list, raw: pd.DataFrame) -> tuple:
    """Row-level corrections of a Rules file -> {row id: {field: value}} for this SOV, and the ones that could not be placed."""
    key = {}
    for rid, rw, sh in zip(raw["_id"], raw["_row"], raw["SOV sheet"] if "SOV sheet" in raw.columns else [""] * len(raw)):
        key[(int(rw), sh if "SOV sheet" in raw.columns else "")] = int(rid)
    edits, lost = {}, []
    for c in corrections:
        rid = key.get((int(c["row"]), c.get("sheet") or "" if "SOV sheet" in raw.columns else ""))
        if rid is None:
            lost.append(c)
        else:
            edits.setdefault(rid, {})[c["field"]] = c["value"]
    return edits, lost


def snapshot_to_profile(snap: dict) -> dict:
    """A Rules file as an account profile, so it can be exported as an Excel mapping file or restored as an account."""
    a = snap["account"]
    cols = {canon_key(e["header"]): {"o": e["header"], "f": e["field"] or "-"} for e in snap["columns"]}
    cd = snap.get("codes", {})
    codes = {"con": {norm_desc(e["description"]): {"c": str(e["code"]), "d": e["description"]} for e in cd.get("construction", []) if e.get("description") and e.get("matched_by") not in ("Default", "Blank")},
             "occ": {norm_desc(e["description"]): {"c": str(e["code"]), "d": e["description"]} for e in cd.get("occupancy", []) if e.get("description") and e.get("matched_by") not in ("Default", "Blank")},
             "sec": {col: dict(d) for col, d in (cd.get("roof_and_other") or {}).items()}}
    S = {k: v for k, v in snap["assumptions"].items() if k in PROFILE_KEYS}
    return new_profile(a.get("name") or "Restored", {"description": a.get("description") or f"Restored from a Rules file made by app {snap.get('engine', {}).get('app', '?')} on {snap.get('created', '')}.",
                                                      "lob": a.get("lob", ""), "version": int(a.get("version") or 1), "columns": cols, "settings": S, "codes": codes,
                                                      "history": [{"v": int(a.get("version") or 1), "on": snap.get("created", _now()), "by": snap.get("by", ""), "note": "Restored from a Rules file", "summary": []}]})


def _outputs_block(S: dict, names: dict, loc: pd.DataFrame, acc: pd.DataFrame, loc_bytes: bytes, acc_bytes: bytes) -> dict:
    return {"format": S.get("export_format"), "layout": S.get("export_layout"),
            "loc": {"file": names["loc"], "rows": int(len(loc)), "columns": int(len(loc.columns)), "sha256": _sha(loc_bytes)},
            "acc": {"file": names["acc"], "rows": int(len(acc)), "columns": int(len(acc.columns)), "sha256": _sha(acc_bytes)}}


def replay_check(res: dict, S: dict, snap: dict) -> dict:
    """Rebuild the final files from the current state and compare them, byte for byte, with the outputs the Rules file recorded."""
    rec = (snap.get("outputs") or {})
    if not rec:
        return {"recorded": False}
    loc, acc = final_frames(res, S)
    fmt = S.get("export_format", "csv")
    lb, ab = csv_bytes(loc, fmt), csv_bytes(acc, fmt)
    out = {"recorded": True, "loc_same": _sha(lb) == rec["loc"]["sha256"], "acc_same": _sha(ab) == rec["acc"]["sha256"],
           "loc_rows": (int(len(loc)), rec["loc"]["rows"]), "acc_rows": (int(len(acc)), rec["acc"]["rows"])}
    out["same"] = out["loc_same"] and out["acc_same"]
    return out


def _rules_sheet(snap: dict):
    a, eng = snap["account"], snap["engine"]
    rows, merges, heights = [], [], {}

    def add(r, merge_from=None, height=None):
        rows.append(r)
        n = len(rows)
        if merge_from is not None:
            merges.append(f"{merge_from}{n}:E{n}")
        if height:
            heights[n] = height

    def lines(text, per=150):
        return max(1, -(-len(str(text)) // per))
    add([("Rules used for this output", "title")] + [("", "title")] * 4)
    add([])
    inp = snap["input"]
    kv = [("Account", a.get("name", "")), ("Rules version", (f"v{a['version']}" if a.get("version") else "not saved to an account") + (f"  ({a['state']})" if a.get("state") else "")),
          ("Rules fingerprint", a.get("rules_hash", "")), ("Made by app", f"{eng['app']} ({eng['date']})"), ("Created", f"{snap['created']} by {snap.get('by', '')}"),
          ("Input file", f"{inp.get('file', '')}" + (f"  ({inp['size']:,} bytes)" if inp.get("size") else "")), ("Input fingerprint (sha256)", inp.get("sha256") or "not available (sample data)"),
          ("Rows read", f"{inp.get('rows', 0):,}" + "; " + "; ".join(f"sheet '{s['sheet']}' header row {s['header_row']}" for s in inp.get("sheets", [])))]
    for k, v in kv:
        add([(k, "boldtop"), (v, "wrap")], "B", 13.5 * lines(v, 120))
    o = snap.get("outputs")
    if o:
        add([])
        add([("Output fingerprints", "section")] + [("", "section")] * 4)
        for nm, k in (("LOC file", "loc"), ("ACC file", "acc")):
            v = f"{o[k]['file']}  -  {o[k]['rows']:,} rows x {o[k]['columns']} columns  -  sha256 {o[k]['sha256']}"
            add([(nm, "boldtop"), (v, "wrap")], "B", 13.5 * lines(v, 120))
        if snap.get("control_totals"):
            add([("Control totals", "boldtop"), (snap["control_totals"]["headline"], "good" if snap["control_totals"]["ok"] else "bad")], "B", 27)
    add([])
    add([("How this account is processed", "section")] + [("", "section")] * 4)
    for topic, text in snap.get("description", []):
        add([(topic, "boldtop"), (text, "wrap")], "B", 13.5 * lines(text, 120))
    add([])
    add([("Assumptions - every one, as used", "section")] + [("", "section")] * 4)
    add([(h, "header_slate") for h in ("Group", "Setting", "Value", "App default", "What it means")])
    for g, title, _ in RULE_GROUPS:
        for k in GROUP_KEYS[g]:
            v = snap["assumptions"].get(k, DEFAULTS[k])
            add([(title, "default"), (SETTING_INFO[k][0] + ("  *" if v != DEFAULTS[k] else ""), "wrap"), (fmt_value(v), "wrap"), (fmt_value(DEFAULTS[k]), "wrap"), (SETTING_INFO[k][1], "wrap")],
                None, 13.5 * max(lines(fmt_value(v), 45), lines(SETTING_INFO[k][1], 70)))
    add([("* = different from the app's default", "note")])
    run = snap.get("run", {})
    add([])
    add([("Run decisions - belong to this run only", "section")] + [("", "section")] * 4)
    for nm, v in (("Excel rows excluded", run.get("exclude_rows") or "none"), ("Exact duplicate rows removed", "yes" if run.get("drop_duplicates") else "no"),
                  ("Rows without an address removed and prorated", "yes" if run.get("prorate") else "no"), ("Totals rows left out automatically", "yes" if run.get("auto_totals", True) else "no"),
                  ("Blanket amount", f"{float(run.get('blanket_amt') or 0):,.0f} added to {run.get('blanket_on')} on {run.get('blanket_basis')}" if float(run.get("blanket_amt") or 0) else "none"),
                  ("Corrections typed in the app", f"{len(run.get('corrections', []))} (listed on the Corrections sheet)"),
                  ("Warnings accepted", "; ".join(f"{k}: {v}" for k, v in (run.get("accepted_warnings") or {}).items()) or "none")):
        add([(nm, "boldtop"), (str(v), "wrap")], "B", 13.5 * lines(v, 120))
    return sheet_from_rows("Rules Used", rows, widths={0: 30, 1: 46, 2: 46, 3: 28, 4: 70}, merges=merges, row_heights=heights)


def _mapping_sheet(snap: dict):
    rows = []
    for e in snap["columns"]:
        f = e["field"]
        rows.append({"SOV column": e["header"], "Field": FIELD_BY_KEY[f][1] if f in FIELD_BY_KEY else "- not used -", "Group": FIELD_BY_KEY[f][2] if f in FIELD_BY_KEY else "",
                     "Used as": _COMBINE_TEXT.get(FIELD_BY_KEY[f][4], "") if f in FIELD_BY_KEY else "", "Source": e["source"], "Example values": e["example"]})
    return sheet_from_df("Mapping", pd.DataFrame(rows, columns=["SOV column", "Field", "Group", "Used as", "Source", "Example values"]))




# ----------------------------------------------------------------------------------------------------------------------
# Account profiles <-> mapping files (.xlsx for people, .json for backups)
# ----------------------------------------------------------------------------------------------------------------------
def profile_to_json(profile: dict) -> bytes:
    p = {k: v for k, v in profile.items() if k not in ("builtin", "edited")}
    p["format"] = "rms-cleansing-account"
    p["app"] = APP_VERSION
    return json.dumps(p, ensure_ascii=False, indent=1).encode("utf-8")


def profile_from_json(data: bytes) -> dict:
    p = json.loads(data.decode("utf-8-sig"))
    if isinstance(p, dict) and p.get("format") == SNAPSHOT_FORMAT:                 # a Rules_Used.json from an output: restore its rules as an account
        return snapshot_to_profile(parse_snapshot(data))
    if not isinstance(p, dict) or "name" not in p or "columns" not in p:
        raise ValueError("That file is not an account mapping file.")
    return new_profile(p["name"], p)


def _setting_value_text(v):
    return json.dumps(v, ensure_ascii=False) if isinstance(v, (dict, list)) else v


def _parse_setting(key, text):
    base = DEFAULTS[key]
    if isinstance(base, str) and text is None:          # an empty cell is an empty text setting (e.g. blank cedant name), not "use the default"
        return ""
    if text is None or (isinstance(text, str) and text.strip() == "" and not isinstance(base, str)):
        return copy.deepcopy(base)
    if isinstance(base, bool):
        return str(text).strip().lower() in ("yes", "true", "1", "y")
    if isinstance(base, int):
        return int(float(text))
    if isinstance(base, float):
        return float(text)
    if isinstance(base, (dict, list)):
        if isinstance(text, (dict, list)):
            return text
        t = str(text).strip()
        return json.loads(t) if t and t != "-" else copy.deepcopy(base)
    return "" if text is None else str(text)


def profile_to_xlsx(profile: dict) -> bytes:
    """The mapping file: one workbook per account - Account, Columns, Assumptions, Codes, History."""
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    navy = PatternFill("solid", fgColor="12284C")
    pale = PatternFill("solid", fgColor="E8EDF5")
    wb = Workbook()
    ws = wb.active
    ws.title = "Account"
    ws["A1"] = f"Account mapping file - {profile['name']}"
    ws["A1"].font = Font(bold=True, size=14, color="FFFFFF", name="Arial")
    ws["A1"].fill = navy
    ws.merge_cells("A1:B1")
    rows = [("Account name", profile["name"]), ("Description", profile.get("description", "")), ("Line of business", profile.get("lob", "")), ("Version", profile.get("version", 1)),
            ("Updated by", profile.get("by", "")), ("Updated on", profile.get("on", "")), ("Exported from app version", APP_VERSION), ("", ""),
            ("How to use", "Edit the Columns, Assumptions and Codes sheets, save, then import this file on the Accounts page of RMS Cleansing. The Account name decides which account is updated."),
            ("Columns", "SOV column -> the RMS field it feeds. Use '- not used -' for columns you want ignored."),
            ("Assumptions", "Every setting for the account. Edit the Value column only. Yes/No, numbers and text are typed as they appear; lists use JSON."),
            ("Codes", "Construction / occupancy / roof descriptions that always get a particular code for this account.")]
    for i, (k, v) in enumerate(rows, 3):
        ws.cell(row=i, column=1, value=k).font = Font(bold=True, name="Arial", size=10)
        c = ws.cell(row=i, column=2, value=v)
        c.font = Font(name="Arial", size=10)
        c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.column_dimensions["A"].width = 26
    ws.column_dimensions["B"].width = 100

    cols = pd.DataFrame([{"SOV column": e.get("o", k), "Maps to": (FIELD_BY_KEY[e["f"]][1] if e.get("f") in FIELD_BY_KEY else NOT_USED), "Group": (FIELD_BY_KEY[e["f"]][2] if e.get("f") in FIELD_BY_KEY else "")}
                         for k, e in profile.get("columns", {}).items()], columns=["SOV column", "Maps to", "Group"])
    _write_df(wb, "Columns", cols)
    eff = profile_effective_settings(profile)
    asm = pd.DataFrame([{"Key": k, "Setting": SETTING_INFO.get(k, (k, ""))[0], "Value": _setting_value_text(eff[k]), "What it means": SETTING_INFO.get(k, ("", ""))[1],
                         "Changed from default": "Yes" if eff[k] != DEFAULTS[k] else ""} for k in PROFILE_KEYS], columns=["Key", "Setting", "Value", "What it means", "Changed from default"])
    wsa = _write_df(wb, "Assumptions", asm)
    for r_ in range(2, len(asm) + 2):
        wsa.cell(row=r_, column=3).alignment = Alignment(wrap_text=True, vertical="top")
    wsa.column_dimensions["C"].width = 55
    wsa.column_dimensions["D"].width = 70
    crow = []
    for kind, lab in (("con", "Construction"), ("occ", "Occupancy")):
        for nd, e in (profile.get("codes", {}).get(kind) or {}).items():
            crow.append({"Type": lab, "Description": e.get("d", nd), "Code": e["c"]})
    for col, d in (profile.get("codes", {}).get("sec") or {}).items():
        for desc, code in d.items():
            crow.append({"Type": col, "Description": desc, "Code": code})
    _write_df(wb, "Codes", pd.DataFrame(crow, columns=["Type", "Description", "Code"]))
    hist = pd.DataFrame([{"Version": h.get("v"), "On": h.get("on"), "By": h.get("by"), "Note": h.get("note"), "Changes": "; ".join(h.get("summary") or [])[:3000]}
                         for h in profile.get("history", [])], columns=["Version", "On", "By", "Note", "Changes"])
    _write_df(wb, "History", hist)
    bio = io.BytesIO()
    wb.save(bio)
    return bio.getvalue()


def profile_from_xlsx(data: bytes) -> dict:
    from openpyxl import load_workbook
    wb = load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    if "Account" not in wb.sheetnames:
        raise ValueError("That workbook has no 'Account' sheet - it is not an account mapping file.")
    acct = {str(r[0]).strip(): r[1] for r in wb["Account"].iter_rows(min_row=3, values_only=True) if r and r[0]}
    name = str(acct.get("Account name") or "").strip()
    if not name:
        raise ValueError("The Account sheet has no Account name.")
    columns, problems = {}, []
    if "Columns" in wb.sheetnames:
        for r in list(wb["Columns"].iter_rows(values_only=True))[1:]:
            if r and r[0]:
                f = any_to_field_key(r[1] if len(r) > 1 else "")
                if f == "":
                    problems.append(f"Column '{r[0]}': '{r[1]}' is not a known field")
                    f = "-"
                columns[canon_key(str(r[0]))] = {"o": str(r[0]).strip(), "f": f}
    settings = {}
    if "Assumptions" in wb.sheetnames:
        for r in list(wb["Assumptions"].iter_rows(values_only=True))[1:]:
            if r and r[0] and str(r[0]).strip() in PROFILE_KEYS:
                k = str(r[0]).strip()
                try:
                    v = _parse_setting(k, r[2] if len(r) > 2 else None)
                except Exception:
                    problems.append(f"Setting '{k}': could not read '{r[2]}'")
                    continue
                if v != DEFAULTS[k]:
                    settings[k] = v
    codes = {"con": {}, "occ": {}, "sec": {}}
    if "Codes" in wb.sheetnames:
        for r in list(wb["Codes"].iter_rows(values_only=True))[1:]:
            if r and r[0] and r[1] and r[2] not in (None, ""):
                t, d_, c_ = str(r[0]).strip(), str(r[1]).strip(), cell_str(r[2])
                if t.lower().startswith("con"):
                    codes["con"][norm_desc(d_)] = {"c": c_, "d": d_}
                elif t.lower().startswith("occ"):
                    codes["occ"][norm_desc(d_)] = {"c": c_, "d": d_}
                else:
                    codes["sec"].setdefault(t.upper(), {})[d_] = c_
    hist = []
    if "History" in wb.sheetnames:
        for r in list(wb["History"].iter_rows(values_only=True))[1:]:
            if r and r[0] is not None:
                hist.append({"v": r[0], "on": str(r[1] or ""), "by": str(r[2] or ""), "note": str(r[3] or ""), "summary": [x for x in str(r[4] or "").split("; ") if x]})
    try:
        ver = int(float(acct.get("Version") or 1))
    except (TypeError, ValueError):
        ver = 1
    p = new_profile(name, {"description": str(acct.get("Description") or ""), "lob": str(acct.get("Line of business") or ""), "version": ver, "columns": columns,
                           "settings": settings, "codes": codes, "history": hist})
    return p, problems


# ----------------------------------------------------------------------------------------------------------------------
# Optional geocoder (Moody's RMS Location Intelligence).  Needs LI_API_KEY.  Results are cached in the library.
# ----------------------------------------------------------------------------------------------------------------------
def _find_key(obj, names):
    if isinstance(obj, dict):
        for k, v in obj.items():
            if k.lower() in names and v not in (None, ""):
                return v
        for v in obj.values():
            r = _find_key(v, names)
            if r is not None:
                return r
    elif isinstance(obj, list):
        for v in obj:
            r = _find_key(v, names)
            if r is not None:
                return r
    return None


def geocode_one(session, host, version, key, street, city, state, zipc, country, verify=True, timeout=30):
    url = f"https://{host}/li/geocode/{version}"
    body = {"countryCode": country or "US", "countryScheme": "ISO2A"}
    if street:
        body["street"] = street
    if city:
        body["city"] = city
    if state:
        body["admin1Code"] = state
        sn = seed()["state_label"].get(state.upper())
        if sn:
            body["admin1Name"] = sn
    if zipc:
        body["postalCode"] = zipc
    r = session.post(url, json=body, headers={"Authorization": key.strip(), "Accept": "application/json", "Content-Type": "application/json"}, timeout=timeout, verify=verify)
    if r.status_code >= 400:
        return None, f"HTTP {r.status_code}: {r.text[:300]}"
    js = r.json()
    lat = _find_key(js, {"latitude", "lat"})
    lon = _find_key(js, {"longitude", "lon", "lng", "long"})
    lvl = _find_key(js, {"rmsgeocodingresolutioncode", "geocoderesolution", "resolution", "matchlevel", "geocodelevel", "locationtype"})
    try:
        return (float(lat), float(lon), str(lvl) if lvl is not None else "GEOCODED"), ""
    except (TypeError, ValueError):
        return None, f"No coordinates in the response: {json.dumps(js)[:300]}"


def geocode_missing(loc: pd.DataFrame, work: pd.DataFrame, lib: Library, key: str, host: str, version: str, verify: bool,
                    limit: int | None = None, progress=None, workers: int = 6):
    """Geocode rows that still have no coordinates. Results go into the library cache (picked up by the next build)."""
    import requests
    from concurrent.futures import ThreadPoolExecutor
    miss = work["LAT"].isna() & (loc["STREETNAME"] != "")
    keys = geo_key_series(loc["STREETNAME"], loc["CITY"], loc["STATECODE"], loc["POSTALCODE"], loc["CNTRYCODE"])[miss]
    uniq = {}
    for idx, k in keys.items():
        uniq.setdefault(k, idx)
    todo = [k for k in uniq if k not in lib.d["geo"]]
    if limit:
        todo = todo[:limit]
    errors, done, ok = [], 0, 0
    sess = requests.Session()

    def run(k):
        i = uniq[k]
        return k, geocode_one(sess, host, version, key, loc.at[i, "STREETNAME"], loc.at[i, "CITY"], loc.at[i, "STATECODE"], loc.at[i, "POSTALCODE"], loc.at[i, "CNTRYCODE"], verify)

    if todo:
        with ThreadPoolExecutor(max_workers=workers) as ex:
            for k, (res, err) in ex.map(run, todo):
                done += 1
                if res:
                    lib.d["geo"][k] = [res[0], res[1], res[2], _now()]
                    ok += 1
                elif len(errors) < 5:
                    errors.append(err)
                if progress:
                    progress(done / len(todo))
        lib.save()
    return {"requested": len(todo), "found": ok, "errors": errors, "unique_missing": len(uniq)}


# ----------------------------------------------------------------------------------------------------------------------
# Demo SOV (messy on purpose) - used by the "Try it with sample data" button and the tests
# ----------------------------------------------------------------------------------------------------------------------
def make_demo(n: int = 60, seed_: int = 7) -> pd.DataFrame:
    rng = np.random.default_rng(seed_)
    cities = [("Miami", "FL", "33101", "Dade"), ("Tampa", "Florida", "33602", "Hillsborough"), ("Houston", "TX", "77002", "Harris"),
              ("Los Angeles", "CA", "90012", "Los Angeles County"), ("Boston", "MA", "02108", "Suffolk"), ("Newark", "New Jersey", "07102", "Essex"),
              ("San Francisco", "CA", "94105-1234", "SF"), ("Charleston", "SC", "29401", "Charleston"), ("Café Town", "LA", "70112", "Orleans"),
              ("New Orleans", "LA", "7011", "Orleans")]
    cons = ["Frame", "JM", "Joisted Masonry", "Masonry non-comb", "Fire Resistive", "Reinforced Concrete", "Steel", "Tilt-up", "Wood frm",
            "Mobile Home", "Non combustible", "Light metal", "", "Unknown", "Stucco over wood"]
    occ = ["Apartments", "Office", "Retail store", "Warehouse", "Restaurant", "Hotel", "Single family dwelling", "Light manufacturing",
           "School", "Church", "Medical clinic", "Gas station", "Condo", ""]
    rows = []
    for i in range(n):
        c = cities[i % len(cities)]
        pol = f"POL{1000 + i // 6}"
        bld = float(rng.integers(5, 400) * 10000)
        rows.append({
            "Policy No": pol, "Eff Date": "01/01/2026" if i % 6 else "2026-01-01", "Exp Date": "01/01/2027",
            "Loc #": (i % 6) + 1 if i % 17 else "", "Bldg Name": f"Building {i + 1} & Annex" if i % 5 == 0 else f"Property {i + 1}",
            "Address 1": f"{100 + i * 3} Main St. Suite {i % 9}" if i % 7 else f"PO Box {200 + i}", "City": c[0], "State": c[1], "Zip": c[2], "County": c[3],
            "Building Limit": f"${bld:,.0f}", "Contents": float(rng.integers(0, 150) * 5000) if i % 11 else "", "Business Income": int(rng.integers(0, 80) * 5000),
            "Total TIV": "",
            "Construction": cons[i % len(cons)], "Occupancy": occ[i % len(occ)], "Year Built": ["1985", "1998/2005", "built 1972", "N/A", "2010", "unknown", ""][i % 7],
            "# Stories": ["1", "2", "3-4", "G+5", "", "12", "30"][i % 7], "Sq Ft": ["12,500", "2 acres", "8000", "", "950 sq m", "40000", "n/a"][i % 7],
            "Sprinklers": ["Y", "N", "Partial", "", "Yes"][i % 5], "Roof": ["Flat roof with parapets", "Gable roof high pitch (greater than 30deg)", "", "Hip Roof"][i % 4],
            "Wind Excl": "Y" if i % 9 == 0 else "N", "EQ Excl": "Y" if i % 13 == 0 else "N", "Flood Excl": "Y" if i % 4 else "N",
            "Deductible": ["5%", "10,000", "1,000/2,500", "", "25000"][i % 5], "Premium": float(rng.integers(500, 9000)),
            "Latitude": "" if i % 3 else 25.77 + i / 100, "Longitude": "" if i % 3 else -80.19 - i / 100,
        })
    df = pd.DataFrame(rows)
    tot = {c: "" for c in df.columns}                      # a totals row at the bottom - the classic SOV trap
    tot["Bldg Name"] = "TOTAL"
    tot["Building Limit"] = float(sum(float(str(x).replace("$", "").replace(",", "")) for x in df["Building Limit"]))
    df = pd.concat([df, pd.DataFrame([tot])], ignore_index=True)
    df = df.astype(object).apply(lambda c: c.map(cell_str))
    df.insert(0, "_row", np.arange(2, 2 + len(df)))
    df.insert(0, "_id", np.arange(len(df)))
    return df


# ----------------------------------------------------------------------------------------------------------------------
# UI   Upload -> Review -> Check & fix -> Export   (+ Accounts, Instructions, Library)
# ----------------------------------------------------------------------------------------------------------------------
PAGES = ["Upload", "Review", "Check", "Export"]
PAGE_LABELS = {"Upload": "Upload", "Review": "Review", "Check": "Check & fix", "Export": "Export"}
NAVY, BLUE, LINE, PALE = "#12284C", "#1F5FA8", "#D9DEE7", "#F5F7FA"

CSS = f"""
<style>
html, body, [class*="css"] {{ font-family: "Segoe UI", "Helvetica Neue", Arial, sans-serif; }}
.block-container {{ padding-top: 3.4rem; padding-bottom: 3rem; max-width: 1380px; }}
[data-testid="stSidebar"], [data-testid="collapsedControl"], [data-testid="stSidebarCollapsedControl"] {{ display: none !important; }}
footer {{ visibility: hidden; }}
.stDeployButton, [data-testid="stAppDeployButton"] {{ display: none !important; }}
.topbar {{ background: {NAVY}; color: #fff; padding: 14px 22px; border-radius: 6px; display: flex; justify-content: space-between; align-items: center; margin-bottom: 10px; }}
.topbar .t {{ font-size: 1.25rem; font-weight: 650; letter-spacing: .2px; }}
.topbar .s {{ font-size: .82rem; color: #B9C6DC; margin-top: 2px; }}
.topbar .r {{ text-align: right; font-size: .82rem; color: #DCE5F3; }}
h5 {{ color: {NAVY}; font-weight: 650; margin: .4rem 0 .5rem 0; }}
.stButton > button, .stDownloadButton > button {{ border-radius: 4px; font-weight: 600; }}
.stButton > button[kind="primary"], .stDownloadButton > button[kind="primary"],
button[data-testid="stBaseButton-primary"], button[data-testid="baseButton-primary"],
button[kind="primaryFormSubmit"], button[data-testid="stBaseButton-primaryFormSubmit"] {{ background: {NAVY}; border-color: {NAVY}; color: #fff; }}
.stButton > button[kind="primary"]:hover, button[data-testid="stBaseButton-primary"]:hover, button[kind="primaryFormSubmit"]:hover {{ background: {BLUE}; border-color: {BLUE}; color: #fff; }}
[data-baseweb="tab-highlight"] {{ background-color: {NAVY} !important; }}
button[role="tab"][aria-selected="true"] p {{ color: {NAVY} !important; font-weight: 600; }}
.kpis {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(170px, 1fr)); gap: 10px; margin: 6px 0 14px 0; }}
.kpi {{ background: #fff; border: 1px solid {LINE}; border-left: 4px solid {NAVY}; border-radius: 4px; padding: 10px 14px; }}
.kpi.good {{ border-left-color: #1E8E5A; }} .kpi.warn {{ border-left-color: #D98A00; }} .kpi.bad {{ border-left-color: #C0392B; }}
.kpi .kl {{ font-size: .68rem; letter-spacing: .6px; color: #5A6B85; text-transform: uppercase; }}
.kpi .kv {{ font-size: 1.45rem; font-weight: 650; color: {NAVY}; line-height: 1.25; }}
.kpi .ks {{ font-size: .75rem; color: #6B7A90; }}
.banner {{ padding: 10px 14px; border-radius: 4px; border: 1px solid; margin: 4px 0 12px 0; font-size: .92rem; }}
.banner.good {{ background: #EAF6F0; border-color: #A9D8C0; color: #14532D; }}
.banner.bad {{ background: #FBECEA; border-color: #E5B1AB; color: #7A1F16; }}
.banner.warn {{ background: #FFF4DD; border-color: #EBCB8B; color: #6B4A00; }}
.banner.info {{ background: {PALE}; border-color: {LINE}; color: {NAVY}; }}
.note {{ color: #5A6B85; font-size: .84rem; }}
.chk {{ font-size: .88rem; padding: 2px 0; }}
.chk b.ok {{ color: #1E8E5A; }} .chk b.no {{ color: #C0392B; }} .chk b.opt {{ color: #8793A6; }}
.pill {{ display: inline-block; padding: 1px 9px; border-radius: 10px; font-size: .72rem; font-weight: 650; letter-spacing: .3px; margin-left: 8px; vertical-align: middle; }}
.pill.Critical {{ background: #FBECEA; color: #7A1F16; }} .pill.Warning {{ background: #FFF4DD; color: #6B4A00; }} .pill.Info {{ background: {PALE}; color: #5A6B85; }}
.fixcard {{ border: 1px solid {LINE}; border-radius: 6px; padding: 14px 18px; background: #fff; margin-bottom: 8px; }}
.fixcard h4 {{ margin: 0 0 6px 0; color: {NAVY}; font-size: 1.05rem; }}
.acctbar {{ border: 1px solid {LINE}; border-left: 4px solid {BLUE}; border-radius: 4px; padding: 10px 16px; background: #fff; margin: 4px 0 12px 0; }}
.acctbar .n {{ font-weight: 650; color: {NAVY}; }}
[data-testid="stExpander"] summary p {{ font-weight: 600; color: {NAVY}; }}
</style>
"""


def _stretch():
    """Full-width kwarg that works on old and new Streamlit (1.40 uses use_container_width, 1.50+ prefers width="stretch")."""
    import inspect
    try:
        if "width" in inspect.signature(st.button).parameters:
            return {"width": "stretch"}
    except Exception:
        pass
    return {"use_container_width": True}


STRETCH = _stretch()


def show_df(df, **kw):
    try:
        return st.dataframe(df, hide_index=True, **{**STRETCH, **kw})
    except TypeError:
        return st.dataframe(df, **kw)


def money(v: float) -> str:
    v = float(v or 0)
    if abs(v) >= 1e9:
        return f"${v / 1e9:,.2f}bn"
    if abs(v) >= 1e6:
        return f"${v / 1e6:,.1f}m"
    return f"${v:,.0f}"


def kpis(items):
    html = '<div class="kpis">' + "".join(f'<div class="kpi {tone}"><div class="kl">{lab}</div><div class="kv">{val}</div><div class="ks">{sub}</div></div>'
                                          for lab, val, sub, tone in items) + "</div>"
    st.markdown(html, unsafe_allow_html=True)


def banner(text, tone="info"):
    st.markdown(f'<div class="banner {tone}">{text}</div>', unsafe_allow_html=True)


# ---- state ------------------------------------------------------------------------------------------------------------
@st.cache_resource(show_spinner=False)
def get_library() -> Library:
    return Library()


def init_state():
    ss = st.session_state
    if "lib" not in ss:
        ss["lib"] = get_library()
        ss["S"] = {**DEFAULTS, **{k: v for k, v in ss["lib"].d.get("prefs", {}).items() if k in PROFILE_KEYS}}
    for k, v in (("page", "Upload"), ("raw", None), ("raw_info", []), ("file_name", ""), ("file_id", None), ("mapping", {}), ("map_src", {}),
                 ("map_ver", 0), ("project", {**PROJECT_DEFAULTS, "prepared_by": _who()}), ("ov", {"con": {}, "occ": {}, "sec": {}}),
                 ("edit_rev", 0), ("res", None), ("res_sig", None), ("exp", {}), ("msg", None), ("file_bytes", None), ("sheets", []),
                 ("sheet_sel", []), ("sheet_dims", {}), ("header_override", 0), ("edits", {}), ("ack", {}), ("logged", set()),
                 ("fix_cid", None), ("addcols_n", 0), ("profile_ver", 0), ("profile_locked", False), ("map_samples", {}), ("acct_sel", None), ("replay", None), ("replay_result", None), ("file_sha", None)):
        ss.setdefault(k, v)


def goto(page):
    st.session_state["page"] = page


def set_project(**kw):
    """Change project fields from code. The visible field is dropped and re-reads the value on the next run (a widget's state cannot be set once the widget exists in a run)."""
    ss = st.session_state
    for f, v in kw.items():
        ss.project[f] = v
        ss.pop(f"pf_{f}", None)


def proj_input(label, field, container=None, area=False, **kw):
    """A project field. Keyed, with its state set once: a default that follows the value being edited would make Streamlit treat every edit as a new widget and drop the next one."""
    ss = st.session_state
    key = f"pf_{field}"
    if key not in ss:
        ss[key] = ss.project.get(field, "") or ""
    box = container if container is not None else st
    v = (box.text_area if area else box.text_input)(label, key=key, **kw)
    ss.project[field] = v
    return v


def flash(msg, kind="ok"):
    st.session_state["msg"] = (kind, msg)


def show_flash():
    m = st.session_state.get("msg")
    if m:
        (st.success if m[0] == "ok" else st.warning)(m[1])
        st.session_state["msg"] = None


def profiles() -> dict:
    return st.session_state.lib.profiles()


def cur_profile() -> dict:
    P = profiles()
    return P.get(st.session_state.S.get("profile", "General")) or P["General"]


def eff_ov() -> dict:
    """Code choices from the account profile plus this session's edits."""
    return merge_overrides(profile_overrides(cur_profile()), st.session_state.ov)


def get_result():
    ss = st.session_state
    S = {k: v for k, v in ss.S.items() if k not in ("ss_ff", "export_format", "export_layout", "file_loc", "file_acc")}
    sig = json.dumps([ss.file_id, sorted(ss.mapping.items()), S, ss.project, eff_ov(), ss.lib.rev, ss.raw_info, ss.edits], sort_keys=True, default=str)
    h = hashlib.md5(sig.encode()).hexdigest()
    if ss.res_sig != h or ss.res is None:
        with st.spinner("Cleansing the SOV..."):
            ss.res = build(ss.raw, ss.mapping, ss.S, ss.project, ss.lib, eff_ov(), ss.edits)
        ss.res_sig = h
        ss.exp = {}
    return ss.res


def status_counts(res):
    """FAIL / WARN counts after warnings the user has accepted."""
    ss = st.session_state
    qc = res["qc"]
    fails = int((qc["Status"] == "FAIL").sum())
    open_w = int(((qc["Status"] == "WARN") & ~qc["ID"].isin(ss.ack)).sum())
    acc_w = int(((qc["Status"] == "WARN") & qc["ID"].isin(ss.ack)).sum())
    return fails, open_w, acc_w


# ---- chrome -----------------------------------------------------------------------------------------------------------
def header():
    ss = st.session_state
    right = f"{ss.file_name or 'SOV'}<br>{len(ss.raw):,} rows loaded" if ss.raw is not None else f"Version {APP_VERSION}"
    acct = f" &nbsp;·&nbsp; rules: {rules_label()}" if ss.raw is not None else ""
    st.markdown(f'<div class="topbar"><div><div class="t">{APP_TITLE}</div><div class="s">Raw SOV in, RMS-ready LOC and ACC out &nbsp;·&nbsp; v{APP_VERSION}{acct}</div></div>'
                f'<div class="r">{right}</div></div>', unsafe_allow_html=True)


def nav():
    ss = st.session_state
    cols = st.columns([3, 3, 3, 3, 2.6, 2.3, 2.1, 2.6, 2])
    have = ss.raw is not None
    for i, p in enumerate(PAGES):
        with cols[i]:
            st.button(f"{i + 1}  {PAGE_LABELS[p]}", key=f"nav_{p}", type="primary" if ss.page == p else "secondary", disabled=(i > 0 and not have),
                      on_click=goto, args=(p,), **STRETCH)
    for j, p in enumerate(("EDW", "Exposure", "Rules", "Instructions", "Library")):
        with cols[4 + j]:
            st.button("AmTrust EDW" if p == "EDW" else p, key=f"nav_{p}", type="primary" if ss.page == p else "secondary", on_click=goto, args=(p,), **STRETCH)
    st.write("")


def footer_nav(prev, nxt, nxt_label=None):
    c1, c2, c3 = st.columns([1, 4, 2])
    if prev:
        c1.button("Back", key=f"back_{prev}", on_click=goto, args=(prev,))
    if nxt:
        c3.button(nxt_label or "Next", key=f"next_{nxt}", type="primary", on_click=goto, args=(nxt,), **STRETCH)


# ---- loading ----------------------------------------------------------------------------------------------------------
def _sheet_dims(data, name=""):
    if name.lower().endswith(".xlsb"):                       # from the sheet's dimension record: no need to read the cells twice
        try:
            bk = XlsbBook(data)
            return {n: bk.dimension(n) for n in bk.names()}
        except Exception:
            return {}
    try:
        from openpyxl import load_workbook
        wb = load_workbook(io.BytesIO(data), read_only=True, data_only=True)
        out = {}
        for sh in wb.sheetnames:
            ws = wb[sh]
            r, c = ws.max_row or 0, ws.max_column or 0
            if not r or not c:                          # reports made by other tools often do not record the size of a sheet: measure it by reading (capped)
                r = c = 0
                for i, row in enumerate(ws.iter_rows(values_only=True), 1):
                    cells = [j for j, v in enumerate(row, 1) if v not in (None, "")]
                    if cells:
                        r, c = i, max(c, max(cells))
                    if i >= 30000:
                        break
            out[sh] = (r, c)
        return out
    except Exception:
        return {}


def load_file(data: bytes, name: str, fid: str):
    ss = st.session_state
    ss.file_bytes, ss.file_name, ss.file_id = data, name, fid
    ss.file_sha = hashlib.sha256(data).hexdigest()
    ss.replay = ss.replay_result = None
    try:
        sheets = list_sheets(data, name)
    except Exception as e:                                   # damaged file, or a different kind of file with the wrong extension; file_id stays set so the page does not retry in a loop
        ss.raw, ss.sheets = None, []
        flash(f"Could not open '{name}': it does not look like a valid {name.rsplit('.', 1)[-1].upper()} file ({type(e).__name__}). Try saving it again as .xlsx or .csv.", "warn")
        return
    dims = _sheet_dims(data, name) if not name.lower().endswith((".csv", ".txt")) else {}
    ss.sheet_dims, ss.sheets = dims, sheets
    guess = sheets[0]
    if dims:
        pri = [s for s in sheets if "sov" in s.lower() or "source" in s.lower()]
        front = re.compile(r"\b(cover|read ?me|notes?|instructions?|summary|index|contents|about|legend|parameters?)\b", re.I)      # sheets that introduce a report rather than hold the data
        pool = [s for s in sheets if not front.search(s)] or sheets
        guess = pri[0] if pri else max(pool, key=lambda s: dims.get(s, (0, 0))[0] * dims.get(s, (0, 0))[1])
    ss.sheet_sel, ss.header_override = [guess], 0
    ss.edits, ss.ack, ss.logged = {}, {}, set()
    read_selected()


def read_selected():
    ss = st.session_state
    try:
        raw, info = read_sov(ss.file_bytes, ss.file_name, ss.sheet_sel, ss.header_override or None)
    except Exception as e:
        flash(f"Could not read that file: {e}", "warn")
        return
    set_raw(raw, info)


def set_raw(raw, info):
    ss = st.session_state
    ss.raw, ss.raw_info = raw, info
    ss.ov = {"con": {}, "occ": {}, "sec": {}}
    ss.res = ss.res_sig = None
    if not ss.project.get("name") or ss.project.get("name") == ss.get("auto_name"):
        ss["auto_name"] = slug(Path(ss.file_name).stem, "") if ss.file_name else ss.project.get("name", "")
        set_project(name=ss["auto_name"])
    init_mapping()
    det, score = detect_profile(_source_cols(), profiles())      # an SOV that looks like a known account selects its profile by itself
    if not ss.profile_locked and det != ss.S.get("profile") and det != "General":
        use_profile(det)
        flash(f"This SOV matches the '{det}' account ({score:.0%} of its fields), so that account's mapping file was applied. You can change it below.")


def use_profile(name: str):
    ss = st.session_state
    apply_profile_settings(ss.S, profiles().get(name))
    ss.ov = {"con": {}, "occ": {}, "sec": {}}
    ss.replay = ss.replay_result = None
    ss.profile_ver += 1
    ss.res = ss.res_sig = None
    if name != "General" and (not ss.project.get("name") or ss.project.get("name") == ss.get("auto_name")):
        ss["auto_name"] = name                            # the file name follows the account unless you typed your own
        set_project(name=name)
    if ss.raw is not None:
        init_mapping()


def _source_cols():
    return [c for c in st.session_state.raw.columns if c not in ("_row", "_id", "SOV sheet")]


def init_mapping():
    ss = st.session_state
    cols = _source_cols()
    sug = suggest_mapping(cols, ss.lib, cur_profile())
    ss.mapping = {c: sug[c][0] for c in cols}
    ss.map_src = {c: sug[c][1] for c in cols}
    ss.map_samples = {c: " | ".join([v for v in ss.raw[c].drop_duplicates().head(40).tolist() if v][:3])[:70] for c in cols}
    ss.map_ver += 1


def mapping_counts():
    ss = st.session_state
    cols = _source_cols()
    known = sum(1 for c in cols if ss.map_src.get(c) in ("Library", "Profile", "Replay"))
    confirm = sum(1 for c in cols if ss.map_src.get(c) in ("Similar", "Suggested"))
    unmapped = sum(1 for c in cols if ss.map_src.get(c) in ("", None))
    return len(cols), known, confirm, unmapped


# ---- Rules: autosave, version stamp, replay -----------------------------------------------------------------------------
def real_account(name=None) -> bool:
    ss = st.session_state
    name = name or ss.S.get("profile", "General")
    return name != "General" and not str(name).startswith("Replay:") and ss.lib.get_profile(name) is not None


def rules_label() -> str:
    ss = st.session_state
    name = ss.S.get("profile", "General")
    if real_account(name):
        p = ss.lib.get_profile(name)
        return f"{name} v{p['version']}" + ("*" if ss.lib.is_dirty(name) else "")
    return name


def sync_rules():
    """Settings and code choices are saved to the account the moment they differ from what it holds - no Save button. (Mappings are saved by the table that edits them.)"""
    ss = st.session_state
    if "lib" not in ss or "S" not in ss:
        return
    name = ss.S.get("profile", "General")
    if not real_account(name):
        return
    p = ss.lib.get_profile(name)
    now = {k: ss.S[k] for k in PROFILE_KEYS if k in ss.S}
    eff = profile_effective_settings(p)
    sett = now if any(now.get(k) != eff[k] for k in PROFILE_KEYS) else None
    has_ov = any(ss.ov.get(k) for k in ("con", "occ", "sec"))
    if sett is None and not has_ov:
        return
    descs = {}
    if ss.res is not None:
        for kind in ("con", "occ"):
            t = ss.res["tables"][kind]
            descs.update(dict(zip(t["nd"], t["desc"])))
    ss.lib.working_update(ss.S["profile"], settings=sett, codes=(ss.ov if has_ov else None), descs=descs)
    if has_ov:
        ss.ov = {"con": {}, "occ": {}, "sec": {}}


def touch_columns(changed: dict):
    ss = st.session_state
    if real_account():
        ss.lib.working_update(ss.S["profile"], columns={canon_key(c): {"o": c, "f": (f or "-")} for c, f in changed.items() if not str(c).startswith("UNNAMED")})


def commit_session_columns():
    """Every column of this SOV, as it was used, becomes part of the account's rules - so next time nothing is left to decide."""
    ss = st.session_state
    if not real_account() or ss.raw is None:
        return
    have = ss.lib.get_profile(ss.S["profile"])["columns"]
    todo = {}
    for c in _source_cols():
        if str(c).startswith("UNNAMED"):
            continue
        k, f = canon_key(c), (ss.mapping.get(c) or "-")
        if k not in have or (have[k].get("f") or "-") != f:
            todo[k] = {"o": c, "f": f}
    if todo:
        ss.lib.working_update(ss.S["profile"], columns=todo)


def session_content() -> dict:
    ss = st.session_state
    ov = eff_ov()
    return {"columns": {canon_key(c): {"o": c, "f": (ss.mapping.get(c) or "-")} for c in _source_cols()}, "settings": {k: ss.S[k] for k in PROFILE_KEYS},
            "codes": {"con": {k: {"c": v, "d": k} for k, v in ov["con"].items()}, "occ": {k: {"c": v, "d": k} for k, v in ov["occ"].items()}, "sec": ov["sec"]}}


def rules_account_block() -> dict:
    ss = st.session_state
    name = ss.S.get("profile", "General")
    if real_account(name):
        p = ss.lib.get_profile(name)
        return {"name": name, "version": ss.lib.preview_version(name), "rules_hash": rules_hash(ss.lib.current_content(name)), "description": p.get("description", ""), "lob": p.get("lob", ""),
                "state": "frozen when first downloaded" if ss.lib.is_dirty(name) else "frozen"}
    if str(name).startswith("Replay:") and ss.replay:
        a = dict(ss.replay["account"])
        a["state"] = "replayed from a Rules file; not saved to an account"
        return a
    return {"name": "General", "version": 0, "rules_hash": rules_hash(session_content()), "description": "", "lob": "", "state": "not saved to an account"}


def create_from_screen(key):
    """Name the account to keep the rules on screen."""
    ss = st.session_state
    c1, c2 = st.columns([4, 2])
    nm = c1.text_input("Account name", key=f"{key}_nm", placeholder="Name this account to keep these rules, e.g. Avant", label_visibility="collapsed")
    if c2.button("Save these rules as an account", key=f"{key}_go", type="primary", disabled=not nm.strip(), **STRETCH):
        nm = nm.strip()
        if nm in profiles() or nm == "General" or nm.startswith("Replay:"):
            flash(f"There is already an account called '{nm}'.", "warn")
        else:
            ss.lib.create_profile(nm, "")
            ss.lib.commit_profile(nm, {c: ss.mapping.get(c, "") for c in _source_cols()}, ss.S, eff_ov(), note="Created from the SOV on screen", bump=False)
            ss.ov = {"con": {}, "occ": {}, "sec": {}}
            use_profile(nm)
            ss.profile_locked = True
            flash(f"Created account '{nm}' (v1) from the rules on screen. From now on every change you make is saved to it automatically.")
        st.rerun()


def builtin_update_panel(name, key):
    """A saved copy of a built-in account lacks rules the app now ships: say so, once, and let the user choose. Nothing is changed silently."""
    ss = st.session_state
    lib = ss.lib
    diff = lib.builtin_update_pending(name)
    if not diff:
        return
    up = BUILTIN_UPDATES[name]
    banner(f"<b>{name} has new built-in rules (app {up['rev']}).</b> {up['text']} Your saved copy of {name} does not have them yet, and nothing has been changed.", "warn")
    c1, c2, c3 = st.columns([2, 1.4, 4])
    if c1.button(f"Apply the new rules to {name}", key=f"bu_apply_{key}", type="primary"):
        lib.resolve_builtin_update(name, True)
        if ss.S.get("profile") == name:
            use_profile(name)
        ss.profile_ver += 1
        flash(f"Applied the new built-in rules to {name}. They are saved as changes to its working copy and become the next version when you download.")
        st.rerun()
    if c2.button("Keep my rules", key=f"bu_keep_{key}"):
        lib.resolve_builtin_update(name, False)
        flash(f"Kept your rules for {name}. You will not be asked again.")
        st.rerun()


def rules_bar():
    """Top of Review: which rules are in force, that they save themselves, and what has changed since the last version."""
    ss = st.session_state
    name = ss.S.get("profile", "General")
    if str(name).startswith("Replay:"):
        st.markdown(f'<div class="acctbar"><span class="n">Rules file: {name[7:].strip()}</span> &nbsp;·&nbsp; running exactly as recorded. Nothing here is saved to an account.</div>', unsafe_allow_html=True)
        create_from_screen("rb")
        return
    if not real_account(name):
        st.markdown('<div class="acctbar"><span class="n">Rules: not saved</span> &nbsp;·&nbsp; this SOV does not belong to an account yet, so what you change lives only in this session.</div>', unsafe_allow_html=True)
        create_from_screen("rb")
        return
    lib = ss.lib
    p = lib.get_profile(name)
    dirty = lib.is_dirty(name)
    v = p["version"]
    builtin_update_panel(name, "rb")
    st.markdown(f'<div class="acctbar"><span class="n">Rules: {name}</span> &nbsp;·&nbsp; version v{v} &nbsp;·&nbsp; ' +
                (f'<b>changes saved automatically</b> &nbsp;·&nbsp; v{v + 1} is created when you download' if dirty else 'no changes since this version') + '</div>', unsafe_allow_html=True)
    if dirty:
        with st.expander(f"What changed since v{v}"):
            lines = content_diff(lib.frozen_content(name), lib.current_content(name))
            st.markdown("\n".join(f"- {x}" for x in lines[:60]) + (f"\n- ... and {len(lines) - 60} more" if len(lines) > 60 else ""))
            if st.button(f"Discard these changes (back to v{v})", key="rb_discard"):
                lib.discard_changes(name)
                use_profile(name)
                flash(f"Back to v{v}.")
                st.rerun()


def apply_rules_file(snap: dict):
    """Apply a Rules file to the SOV on screen. Nothing is saved to any account."""
    ss = st.session_state
    st_ = snapshot_to_state(snap, _source_cols())
    a = snap["account"]
    ss.S.update(st_["S"])
    ss.S["profile"] = f"Replay: {a.get('name', '?')} v{a.get('version', 0)}"
    ss.mapping, ss.map_src = st_["mapping"], st_["map_src"]
    ss.ov = st_["ov"]
    set_project(**{k: v for k, v in st_["project"].items() if k in PROJECT_DEFAULTS})
    ss.edits, lost = corrections_to_edits(st_["corrections"], ss.raw)
    ss.ack = st_["ack"]
    ss.replay, ss.replay_result, ss.profile_locked = snap, None, True
    ss.profile_ver += 1
    ss.map_ver += 1
    ss.res = ss.res_sig = None
    ss.exp = {}
    return st_, lost


def replay_panel():
    ss = st.session_state
    with st.expander("Re-run from a Rules file (replay an earlier output)", expanded=ss.replay is not None):
        st.markdown('<p class="note">Every output comes with a <b>Rules_Used.json</b>. Load the SOV, then that file: the app applies the exact mapping, assumptions, codes and run decisions of that run, and can prove it makes '
                    'the same files. On a renewal SOV it applies the same rules to the new data.</p>', unsafe_allow_html=True)
        up = st.file_uploader("Rules_Used.json", type=["json"], key="replay_up", label_visibility="collapsed")
        snap = None
        if up is not None:
            try:
                snap = parse_snapshot(up.getvalue())
            except ValueError as e:
                st.warning(str(e))
        if snap:
            a, inp = snap["account"], snap.get("input", {})
            st.markdown(f"**{a.get('name')}** rules v{a.get('version')} · made {snap.get('created')} by app {snap['engine']['app']} · {len(snap['columns'])} columns, {len(snap['assumptions'])} assumptions, "
                        f"{len(snap.get('run', {}).get('corrections', []))} corrections")
            if ss.raw is None:
                st.info("Load the SOV first (above), then apply the Rules file.")
            else:
                same = bool(ss.file_sha and ss.file_sha == inp.get("sha256"))
                st.markdown("This is the **same file** as the original run." if same else f"This is a **different file** from the original ({inp.get('file')}); the rules are applied to this SOV.")
            if snap["engine"]["app"] != APP_VERSION:
                st.warning(f"The Rules file was made by app {snap['engine']['app']}; this is {APP_VERSION}. Results can differ if the logic changed between versions - use 'Check it reproduces the original files'.")
            if st.button("Apply to this SOV", key="replay_apply", type="primary", disabled=ss.raw is None):
                st_, lost = apply_rules_file(snap)
                bits = [f"Applied the rules of '{a.get('name')}' v{a.get('version')}."]
                if st_["missing"]:
                    bits.append(f"{len(st_['missing'])} mapped column(s) of the original are not in this SOV: {', '.join(st_['missing'][:5])}.")
                if st_["extra"]:
                    bits.append(f"{len(st_['extra'])} column(s) of this SOV are not in the Rules file and were left unmapped: {', '.join(st_['extra'][:5])}.")
                if lost:
                    bits.append(f"{len(lost)} correction(s) could not be placed on this SOV.")
                flash(" ".join(bits), "ok" if not (st_["missing"] or st_["extra"] or lost) else "warn")
                st.rerun()
        if ss.replay is not None:
            o = ss.replay.get("outputs")
            if o and st.button("Check it reproduces the original files", key="replay_check"):
                with st.spinner("Rebuilding the files and comparing them with the originals..."):
                    ss.replay_result = replay_check(get_result(), ss.S, ss.replay)
            rr = ss.replay_result
            if rr and rr.get("recorded"):
                if rr["same"]:
                    banner(f"<b>Reproduced exactly.</b> The LOC ({rr['loc_rows'][0]:,} rows) and ACC ({rr['acc_rows'][0]:,} rows) are byte-for-byte identical to the originals.", "good")
                else:
                    which = " and ".join(n for n, k in (("LOC", "loc_same"), ("ACC", "acc_same")) if not rr[k])
                    banner(f"<b>Not identical.</b> The {which} differ from the originals (rows now / then: LOC {rr['loc_rows'][0]:,} / {rr['loc_rows'][1]:,}, ACC {rr['acc_rows'][0]:,} / {rr['acc_rows'][1]:,}). "
                           "Expected if the SOV or the app version is different.", "warn")


# ---- the assumptions editor (generated from the registry) ---------------------------------------------------------------
def _kv_df(d, a="Column", b="Value"):
    return pd.DataFrame([{a: k, b: v} for k, v in (d or {}).items()], columns=[a, b])


def _num(x):
    f = float(x)
    return int(f) if f.is_integer() else f


def render_assumption(ctx, target, k, S, frozen, src_cols):
    """One assumption as a widget (inside a form). Returns the value now shown."""
    label, help_ = SETTING_INFO[k]
    grp, kind, ch = REG[k]
    v = S[k]
    mark = "  ◆" if (frozen is not None and v != frozen.get(k, DEFAULTS[k])) else ""
    key = f"asw_{ctx}_{target}_{st.session_state.get('astok_' + ctx, '')}_{k}"          # the key carries a fingerprint of the rules: when they change underneath (apply, fix, discard, restore, update) these are NEW widgets and start from the new values
    hp = ((help_ + " ") if help_ else "") + f"App default: {fmt_value(DEFAULTS[k])}."
    if kind == "bool":
        return st.checkbox(label + mark, value=bool(v), key=key, help=hp)
    if kind == "choice":
        opts = list(ch)
        if v not in opts:
            opts = [v] + opts
        return st.selectbox(label + mark, opts, index=opts.index(v), key=key, help=hp, format_func=lambda x, ch=ch: ch.get(x, str(x)))
    if kind == "int":
        return int(st.number_input(label + mark, value=int(v), step=1, key=key, help=hp))
    if kind == "float":
        return float(st.number_input(label + mark, value=float(v), step=1.0, format="%.2f", key=key, help=hp))
    if kind == "text":
        return st.text_input(label + mark, value=str(v), key=key, help=hp)
    if kind == "list":
        return [x.strip() for x in st.text_input(label + mark, value=", ".join(str(x) for x in v), key=key, help=hp).split(",") if x.strip()]
    if kind in ("checks", "locmulti", "fieldmulti"):
        opts = list(CHECKS) if kind == "checks" else (list(LOC_COLUMNS) if kind == "locmulti" else list(FIELD_BY_KEY))
        fmt = (lambda c: f"{c} - {CHECKS[c][1]}") if kind == "checks" else ((lambda c: c) if kind == "locmulti" else (lambda f: FIELD_BY_KEY[f][1]))
        sel = st.multiselect(label + mark, opts, default=[x for x in v if x in opts], format_func=fmt, key=key, help=hp)
        return list(v) if set(sel) == set(v) else sorted(sel, key=opts.index)
    st.markdown(f"**{label}**{mark}")
    if help_:
        st.caption(help_ + f" App default: {fmt_value(DEFAULTS[k])}.")
    if kind in ("kv", "kvnum"):
        opts = {"loc_constants": LOC_COLUMNS, "acc_constants": ACC_ALL, "loc_text_copy": LOC_COLUMNS}.get(k)
        cfg = {"Column": st.column_config.SelectboxColumn("Column", options=list(opts), required=True)} if opts else {"Column": st.column_config.TextColumn("Suffix" if k == "ded_suffix_table" else "Column", required=True)}
        if kind == "kvnum":
            cfg["Value"] = st.column_config.NumberColumn("Deductible", required=True)
        ed = st.data_editor(_kv_df(v), num_rows="dynamic", hide_index=True, key=key, column_config=cfg, **STRETCH)
        out = {}
        for _, r in ed.iterrows():
            a = str(r["Column"]).strip()
            if a and a not in ("nan", "None"):
                out[a] = (_num(r["Value"]) if (kind == "kvnum" and pd.notna(r["Value"])) else ("" if pd.isna(r["Value"]) else str(r["Value"])))
        return out
    if kind == "parts":
        opts = sorted(set(src_cols) | {p_.get("col", "") for p_ in v} - {""})
        df = pd.DataFrame([{"SOV column": p_.get("col", ""), "First word only": bool(p_.get("first_word"))} for p_ in v], columns=["SOV column", "First word only"])
        ed = st.data_editor(df, num_rows="dynamic", hide_index=True, key=key, **STRETCH,
                            column_config={"SOV column": (st.column_config.SelectboxColumn("SOV column", options=opts, required=True) if opts else st.column_config.TextColumn("SOV column", required=True)),
                                           "First word only": st.column_config.CheckboxColumn("First word only")})
        return [{"col": str(r["SOV column"]), **({"first_word": True} if r["First word only"] else {})} for _, r in ed.iterrows() if str(r["SOV column"]) not in ("", "nan", "None")]
    if kind == "lobperils":
        df = pd.DataFrame([{"Peril": p, "Only for these LOB values (comma separated)": ", ".join(x)} for p, x in v.items()], columns=["Peril", "Only for these LOB values (comma separated)"])
        ed = st.data_editor(df, num_rows="dynamic", hide_index=True, key=key, **STRETCH, column_config={"Peril": st.column_config.SelectboxColumn("Peril", options=[p for p, _, _ in PERILS], required=True)})
        out = {}
        for _, r in ed.iterrows():
            vals = [x.strip() for x in str(r["Only for these LOB values (comma separated)"]).split(",") if x.strip() and x.strip() not in ("nan", "None")]
            if str(r["Peril"]) in dict((p, 1) for p, _, _ in PERILS) and vals:
                out[str(r["Peril"])] = vals
        return out
    if kind == "lobrule":
        lr = v or {}
        fields = ["(none)", "UwOfc", "Firm", "ProgName", "LOB"]
        c1, c2 = st.columns(2)
        f = c1.selectbox("Field", fields, index=fields.index(lr["field"]) if lr.get("field") in fields else 0, key=key + "_f")
        vals = c1.text_input("is one of (comma separated)", value=", ".join(str(x) for x in lr.get("values", [])), key=key + "_v")
        yes = c2.text_input("then the line of business is", value=lr.get("yes", ""), key=key + "_y")
        no = c2.text_input("otherwise it is", value=lr.get("no", ""), key=key + "_n")
        return {"field": f, "values": [x.strip() for x in vals.split(",") if x.strip()], "yes": yes, "no": no} if f != "(none)" else {}
    if kind == "rowrules":
        ed = st.data_editor(row_rules_to_df(v), num_rows="dynamic", hide_index=True, key=key, **STRETCH, column_config={
            "Rule name": st.column_config.TextColumn("Rule name", help="Optional - a name is made up from the rule if you leave it blank."),
            "Field": st.column_config.SelectboxColumn("Field", options=ROW_FIELD_OPTIONS, required=True, width="large"),
            "When": st.column_config.SelectboxColumn("When", options=list(ROW_RULE_TESTS.values()), required=True, width="medium"),
            "Value": st.column_config.TextColumn("Value", help="Not needed for 'is blank' / 'is not blank'. Not case sensitive."),
            "Then": st.column_config.SelectboxColumn("Then", options=list(ROW_RULE_ACTIONS.values()), required=True, width="medium"),
            "Set to": st.column_config.TextColumn("Set to", help="Only for 'Set the field to'. Leave empty to clear the value.")})
        return row_rules_from_df(ed)
    if kind == "textrules":
        ed = st.data_editor(text_rules_to_df(v), num_rows="dynamic", hide_index=True, key=key, **STRETCH, column_config={
            "Field": st.column_config.SelectboxColumn("Field", options=list(TEXT_FIELDS.values()), required=True, width="medium"),
            "Characters": st.column_config.SelectboxColumn("Characters", options=list(CHARS_CHOICES.values()), required=True, width="medium"),
            "Remove words": st.column_config.TextColumn("Remove words", width="medium", help="Whole words or phrases, comma separated, any case - for example Suite, Unit, Floor, Building, Bldg or County."),
            "Accents": st.column_config.CheckboxColumn("Accents", width="small", help="Accented letters become plain letters (always on for the letters / numbers and Excel-tool choices)."),
            "Max chars": st.column_config.NumberColumn("Max chars", min_value=0, step=1, format="%d", width="small", help="0 = no limit. Applied after everything else."),
            "Cut at": st.column_config.SelectboxColumn("Cut at", options=list(CUT_CHOICES.values()), required=True, width="medium"),
            "Case": st.column_config.SelectboxColumn("Case", options=list(CASE_CHOICES.values()), required=True, width="small")})
        return text_rules_from_df(ed)
    raise ValueError(k)


_AMBIG_DATE = re.compile(r"^\s*(\d{1,2})[/.-](\d{1,2})[/.-]\d{2,4}\s*$")


def date_panel(S, target, saved, on_session, ctx):
    """Inside the Dates group: what a date looks like in the files, a warning when the two date settings disagree, and a one-click UK button."""
    ss = st.session_state
    lib = ss.lib
    sample, ambiguous = pd.Timestamp(2026, 1, 9), 0
    if on_session and ss.get("res") is not None and len(ss.res["work"]):
        w = ss.res["work"]
        ok = w["inc"].dropna()
        if len(ok):
            sample = ok.iloc[0]
        for c in ("Inception (SOV)", "Expiry (SOV)"):
            if c in w.columns:
                for v in w[c].drop_duplicates().head(500):
                    m = _AMBIG_DATE.match(str(v))
                    if m and int(m.group(1)) <= 12 and int(m.group(2)) <= 12 and m.group(1) != m.group(2):
                        ambiguous += 1
    fmt = S.get("date_out", "%m/%d/%Y")
    st.markdown(f"**Example:** the date {sample.strftime('%Y-%m-%d')} is written in the files as **{sample.strftime(fmt)}** ({_CHOICES['date_out'].get(fmt, fmt)}).")
    if S.get("dayfirst") and fmt == "%m/%d/%Y":
        st.warning("You are reading SOV text dates day first, but the files are written month first (mm/dd/yyyy). 'Read SOV text dates day first' only affects reading - it does not change the files. "
                   "For UK dates in the files, set 'Date format in the files' to dd/mm/yyyy (UK).")
    elif fmt == "%d/%m/%Y" and not S.get("dayfirst") and ambiguous:
        st.info(f"The files are written dd/mm/yyyy, but {ambiguous} date(s) typed as text in this SOV (such as 03/04/2026) are read month first. If your SOV text dates are UK dates, tick 'Read SOV text dates day first'. "
                "Real Excel dates are not affected.")
    if fmt != "%d/%m/%Y":
        if st.button("Write UK dates (dd/mm/yyyy) in the files", key=f"uk_dates_{ctx}_{target}", type="primary"):
            ss[f"opengrp_{ctx}"] = "dates"
            if on_session:
                ss.S["date_out"] = "%d/%m/%Y"
            else:
                lib.working_update(target, settings={**S, "date_out": "%d/%m/%Y"})
            ss.profile_ver += 1
            flash("Dates in the files are now written dd/mm/yyyy (UK)" + (f" and saved to {target}." if saved else " - this SOV has no account yet, so it applies to this session only."))
            st.rerun()


def assumptions_panel(ctx="rv", account=None):
    """Every assumption, grouped by what it does. Apply a group and it is used at once and saved to the account."""
    ss = st.session_state
    lib = ss.lib
    cur = ss.S.get("profile", "General")
    target = account or cur
    on_session = account is None or account == cur
    S = ss.S if on_session else profile_effective_settings(lib.get_profile(target))
    saved = real_account(target)
    fc = lib.frozen_content(target) if saved else None
    frozen = fc["settings"] if fc else None
    src_cols = _source_cols() if ss.raw is not None else []
    tok = hashlib.md5((target + json.dumps({k: S[k] for k in PROFILE_KEYS}, sort_keys=True, default=str)).encode()).hexdigest()[:8]
    if ss.get(f"astok_{ctx}") != tok:                       # the rules changed (applied here, a fix, a discard, a restore, another account): new widget keys, old states dropped
        for kk in [x for x in list(ss.keys()) if x.startswith(f"asw_{ctx}_")]:
            ss.pop(kk, None)
        ss[f"astok_{ctx}"] = tok
    q = st.text_input("Find an assumption", key=f"as_find_{ctx}", placeholder="e.g. deductible, DESIGNCODE, dates, premium").strip().lower()
    st.markdown(f'<p class="note">{"Changes you apply are used immediately and saved to <b>" + target + "</b>" if saved else "This SOV has no account yet: changes apply to this session only"}. '
                f'<b>◆</b> marks a value changed since the last version. Hover a setting for its meaning and the app default.</p>', unsafe_allow_html=True)
    shown = 0
    for gid, gtitle, gdesc in RULE_GROUPS:
        keys = [k for k in GROUP_KEYS[gid] if not q or q in (SETTING_INFO[k][0] + " " + SETTING_INFO[k][1] + " " + k).lower()]
        if not keys:
            continue
        shown += 1
        n_ch = sum(1 for k in keys if frozen is not None and S[k] != frozen.get(k, DEFAULTS[k]))
        with st.expander(gtitle, expanded=bool(q) or ss.get(f"opengrp_{ctx}") == gid):
            st.caption(gdesc + (f"  ·  {n_ch} changed since the last version" if n_ch else ""))
            if gid == "dates":
                date_panel(S, target, saved, on_session, ctx)
            if gid == "text":
                tc1, tc2 = st.columns([4, 1.4], vertical_alignment="bottom")
                tpick = tc1.selectbox("Add a common cleaning rule", list(TEXT_PRESETS), key=f"tpreset_{ctx}_{target}")
                if tc2.button("Add this rule", key=f"tpreset_go_{ctx}_{target}", **STRETCH):
                    ss[f"opengrp_{ctx}"] = "text"
                    before = [normalize_text_rule(x) for x in (S.get("text_rules") or [])]
                    after = add_text_preset(before, tpick)
                    if after == before:
                        flash("That rule is already in the list.", "warn")
                    else:
                        if on_session:
                            ss.S["text_rules"] = after
                        else:
                            lib.working_update(target, settings={**S, "text_rules": after})
                        ss.profile_ver += 1
                        flash(f"Added '{tpick}'" + (f" and saved it to {target}." if saved else " - this SOV has no account yet, so it applies to this session only."))
                    st.rerun()
                st.markdown('<p class="note">One rule per field. The policy number and the location number are never changed; PO Box addresses are kept (and flagged by check Q15).</p>', unsafe_allow_html=True)
            if gid == "rows":
                pc1, pc2 = st.columns([4, 1.4], vertical_alignment="bottom")
                pick = pc1.selectbox("Add a common rule", list(ROW_RULE_PRESETS), key=f"preset_{ctx}_{target}")
                if pc2.button("Add this rule", key=f"preset_go_{ctx}_{target}", **STRETCH):
                    ss[f"opengrp_{ctx}"] = "rows"
                    have = [normalize_rule(x) for x in (S.get("row_rules") or [])]
                    rule = ROW_RULE_PRESETS[pick]
                    if rule in have:
                        flash("That rule is already in the list.", "warn")
                    else:
                        if on_session:
                            ss.S["row_rules"] = have + [rule]
                        else:
                            lib.working_update(target, settings={**S, "row_rules": have + [rule]})
                        ss.profile_ver += 1
                        flash(f"Added the rule '{rule['name']}'" + (f" and saved it to {target}." if saved else " - this SOV has no account yet, so it applies to this session only."))
                    st.rerun()
            with st.form(f"as_form_{ctx}_{target}_{gid}"):
                vals = {k: render_assumption(ctx, target, k, S, frozen, src_cols) for k in keys}
                go = st.form_submit_button("Apply and save" if saved else "Apply", type="primary")
            if go:
                changes = {k: v for k, v in vals.items() if v != S[k]}
                bad = validate_row_rules(changes["row_rules"]) if "row_rules" in changes else []
                if bad:
                    changes.pop("row_rules")                                  # a rule that cannot work is never saved
                bad_t = validate_text_rules(changes["text_rules"]) if "text_rules" in changes else []
                if bad_t:
                    changes.pop("text_rules")
                    bad = bad + bad_t
                if changes:
                    if on_session:
                        ss.S.update(changes)
                    else:
                        lib.working_update(target, settings={**S, **changes})
                    ss.profile_ver += 1
                    flash(f"Applied {len(changes)} change(s): " + ", ".join(SETTING_INFO[k][0] for k in list(changes)[:6]) + (" ..." if len(changes) > 6 else "") +
                          (f". Saved to {target}." if saved else ". Not saved - this SOV has no account yet.") + ((" Some rules were NOT saved: " + "; ".join(bad[:4])) if bad else ""), "warn" if bad else "ok")
                elif bad:
                    flash("The rules were not saved: " + "; ".join(bad[:4]), "warn")
                else:
                    flash("Nothing changed.", "warn")
                ss[f"opengrp_{ctx}"] = gid
                st.rerun()
    if not shown:
        st.markdown('<p class="note">No assumption matches that search.</p>', unsafe_allow_html=True)


# ---- Accounts: selector, save bar -------------------------------------------------------------------------------------
def profile_selector(key_prefix="up"):
    ss = st.session_state
    P = profiles()
    names = list(P)
    cur = ss.S.get("profile", "General")
    opts = ([cur] if cur not in names else []) + names                # a Rules file being replayed is shown as the rules in force; choosing an account leaves it
    sel = st.selectbox("Account (rules)", opts, index=opts.index(cur), key=f"{key_prefix}_acct_{ss.profile_ver}",
                       help="Each account is its own rules: mapping, assumptions and codes. They are applied here, and every change you make is saved to the account automatically.")
    if sel != cur:
        use_profile(sel)
        ss.profile_locked = True
        st.rerun()
    p = P.get(sel)
    if p is None:
        st.markdown(f'<p class="note"><b>{sel}</b> &middot; running exactly as recorded in a Rules file. Nothing is saved to an account.</p>', unsafe_allow_html=True)
        return
    setup = "not set up yet" if not p["columns"] and not p["settings"] else f"v{p['version']} · {sum(1 for e in p['columns'].values() if e.get('f') not in ('-', ''))} columns mapped"
    st.markdown(f'<p class="note"><b>{sel}</b> · {setup}<br>{p.get("description", "")}</p>', unsafe_allow_html=True)


def new_account_form(key="na"):
    ss = st.session_state
    P = profiles()
    nm = st.text_input("Account name", key=f"{key}_name", placeholder="e.g. Avant")
    desc = st.text_input("Description (optional)", key=f"{key}_desc")
    opts = ["Blank - General settings"] + [f"Copy of {n}" for n in P]
    if ss.raw is not None:
        opts = ["The mapping and settings I have on screen now"] + opts
    src = st.selectbox("Start from", opts, key=f"{key}_src")
    if st.button("Create account", key=f"{key}_go", type="primary", disabled=not nm.strip()):
        nm = nm.strip()
        if nm in P:
            flash(f"There is already an account called '{nm}'.", "warn")
        else:
            if src.startswith("The mapping"):
                ss.lib.create_profile(nm, desc)
                ss.lib.commit_profile(nm, {c: ss.mapping.get(c, "") for c in _source_cols()}, ss.S, eff_ov(), note="Created from the SOV on screen", description=desc, bump=False)
            elif src.startswith("Copy of"):
                ss.lib.create_profile(nm, desc, copy_from=src[len("Copy of "):])
            else:
                ss.lib.create_profile(nm, desc)
            use_profile(nm)
            ss.profile_locked = True
            flash(f"Created account '{nm}' (v1). From now on every change you make is saved to it automatically.")
        st.rerun()



# ---- Upload -----------------------------------------------------------------------------------------------------------
def page_upload():
    ss = st.session_state
    left, right = st.columns([3, 2], gap="large")
    with left:
        st.markdown("##### Drop in the raw SOV")
        up = st.file_uploader("SOV file (xlsx, xlsm, xlsb or csv)", type=["xlsx", "xlsm", "xlsb", "csv"], key="uploader", label_visibility="collapsed")
        if up is not None:
            data = up.getvalue()
            fid = hashlib.md5(data).hexdigest() + up.name
            if ss.file_id != fid:
                load_file(data, up.name, fid)
                st.rerun()
        show_flash()
        if ss.file_bytes is not None and ss.sheets and ss.file_id != "demo":
            dims = ss.sheet_dims
            fmt = (lambda s: f"{s}  ({dims[s][0]:,} rows)" if s in dims else s)
            c1, c2 = st.columns([3, 1])
            sel = c1.multiselect("Sheet(s) to read - several sheets are stacked", ss.sheets, default=ss.sheet_sel, format_func=fmt)
            ho = c2.number_input("Header row", min_value=0, value=int(ss.header_override or 0), step=1, help="0 = detect automatically")
            if sel and (sel != ss.sheet_sel or int(ho) != int(ss.header_override or 0)):
                ss.sheet_sel, ss.header_override = sel, int(ho)
                read_selected()
                st.rerun()
        if ss.raw is None:
            st.markdown('<p class="note">Drop in the SOV exactly as received. Header rows, blank rows, totals rows and text-formatted numbers are handled for you. '
                        'The account is picked automatically when the headers match a known mapping file. Not sure where to start? Open Instructions.</p>', unsafe_allow_html=True)
            b1, b2 = st.columns([1, 1])
            if b1.button("Try it with sample data"):
                ss.file_id, ss.file_name, ss.file_bytes, ss.file_sha = "demo", "demo_sov.xlsx", None, None
                demo = make_demo()
                ss.edits, ss.ack, ss.logged = {}, {}, set()
                set_raw(demo, [{"sheet": "demo", "header_row": 1, "rows": len(demo), "cols": demo.shape[1] - 2}])
                set_project(name="Demo Account", period=f"Q2 {NOW_YEAR}", lob="Property")
                st.rerun()
            b2.button("Read the instructions", on_click=goto, args=("Instructions",), key="up_instr")
        else:
            n, known, confirm, unmapped = mapping_counts()
            kpis([("Rows", f"{len(ss.raw):,}", "blank rows dropped", "good"),
                  ("Columns", f"{n}", f"header on row {', '.join(str(i['header_row']) for i in ss.raw_info)}", ""),
                  ("Recognised", f"{known}", "columns the account / library knows", "good" if known else ""),
                  ("To confirm", f"{confirm}", "guessed from the header", "warn" if confirm else "good"),
                  ("Not mapped", f"{unmapped}", "check these in Review", "warn" if unmapped else "good")])
            with st.expander("Preview the raw data"):
                show_df(ss.raw.drop(columns=["_row", "_id"]).head(8))
        with st.expander("Renewal? Teach the app from last year's cleansed file"):
            st.markdown('<p class="note">Upload last year\'s review workbook from this app, or the old Excel cleansing template. The app learns its column mappings '
                        'and construction / occupancy / roof codes for every account, so this year\'s SOV maps itself.</p>', unsafe_allow_html=True)
            ren = st.file_uploader("Last year's cleansed file", type=["xlsx", "xlsm"], key="renewal_up", label_visibility="collapsed")
            if ren is not None and st.button("Learn from this file", key="learn_btn"):
                try:
                    out = ss.lib.learn_from_cleansed(ren.getvalue())
                    flash(("Learned " + ", ".join(f"{v} {k}" for k, v in out.items() if v)) if any(out.values()) else "Nothing recognisable was found in that file.",
                          "ok" if any(out.values()) else "warn")
                    if ss.raw is not None:
                        init_mapping()
                except Exception as e:
                    flash(f"Could not read that file: {e}", "warn")
                st.rerun()
        replay_panel()
    with right:
        st.markdown("##### Account")
        profile_selector("up")
        with st.expander("New account..."):
            new_account_form("na_up")
        proj_input("Account / program name for the files", "name", help="Used in the file names, the review workbook and the export history.")
        c1, c2 = st.columns(2)
        proj_input("Period", "period", c1, placeholder=f"Q2 {NOW_YEAR}")
        proj_input("Line of business", "lob", c2, placeholder="Property")
        c3, c4 = st.columns(2)
        proj_input("Prepared by", "prepared_by", c3)
        proj_input("Checked by", "checked_by", c4)
        with st.expander("Policy dates, if the SOV has none"):
            proj_input("Inception (YYYY-MM-DD)", "inception")
            proj_input("Expiry (YYYY-MM-DD)", "expiry")
        proj_input("Notes for the data assumptions sheet", "notes", area=True, height=70)
        if ss.raw is not None:
            st.button("Start cleansing", type="primary", on_click=goto, args=("Review",), key="up_next", **STRETCH)


# ---- Review: sections -------------------------------------------------------------------------------------------------
def section(title, status, needs_attention):
    return st.expander(f"{title}  ·  {status}", expanded=needs_attention)


REQUIRED = [("Policy number", lambda u, P: "ACCNTNUM" in u),
            ("Street address or coordinates", lambda u, P: "Street_Description" in u or "Lat" in u),
            ("State and ZIP, or city", lambda u, P: ("State_Description" in u and ("Postalcode_Original" in u or "City_Description" in u)) or "Lat" in u),
            ("A value (building, contents, BI or limit)", lambda u, P: any(k in u for k in ("Building Value", "Content Value", "BI Value", "Limit")) or st.session_state.S.get("value_mode") == "fixed"),
            ("Policy dates", lambda u, P: ("Incep_Description" in u and ("Exp_Description" in u or int(st.session_state.S.get("exp_default_days") or 0) > 0)) or bool(P.get("inception") and P.get("expiry")))]
OPTIONAL = [("Construction", "Construction Description"), ("Occupancy", "Occupancy Description"), ("Year built", "Yearbuilt description"),
            ("Stories", "No of stories description"), ("Floor area", "FloorArea_Description")]


def used_fields():
    u = {}
    for c, k in st.session_state.mapping.items():
        if k:
            u.setdefault(k, []).append(c)
    return u


def missing_required():
    u, P = used_fields(), st.session_state.project
    return [lab for lab, fn in REQUIRED if not fn(u, P)]


def columns_section():
    ss = st.session_state
    cols = _source_cols()
    attn = [c for c in cols if ss.map_src.get(c) not in ("Library", "Profile", "Replay")]
    miss = missing_required()
    n, known, confirm, unmapped = mapping_counts()
    status = (f"{len(attn)} to review" if attn else f"all {n} columns recognised") + (f"  ·  missing: {', '.join(miss)}" if miss else "")
    with section("Columns", status, bool(attn) or bool(miss)):
        u = used_fields()
        chips = "".join(f'<span class="chk"><b class="{"ok" if (fn(u, ss.project)) else "no"}">{"✓" if fn(u, ss.project) else "✗"}</b> {lab} &nbsp;&nbsp;</span>' for lab, fn in REQUIRED)
        S_ = ss.S
        have = lambda k: k in u or (S_.get("use_default_codes") and k in ("Construction Description", "Occupancy Description")) or (k == "Occupancy Description" and S_.get("occ_from_con"))
        chips += "".join(f'<span class="chk"><b class="{"ok" if have(k) else "opt"}">{"✓" if have(k) else "–"}</b> {lab} &nbsp;&nbsp;</span>' for lab, k in OPTIONAL)
        st.markdown(chips, unsafe_allow_html=True)
        if attn:
            st.markdown(f'<p class="note"><b>{confirm}</b> guessed from the header, <b>{unmapped}</b> not mapped. They are used as shown. Change any that is wrong - it is saved at once; every column you export is recorded in the account, '
                        f'so next time nothing is left to decide.</p>', unsafe_allow_html=True)
        if st.button("Start again", key="reset_map"):
            init_mapping()
            st.rerun()
        show_all = st.checkbox(f"Show all {n} columns", key="map_show_all")
        vis = cols if show_all else attn
        if not vis:
            st.markdown('<p class="note">Every column was recognised. Nothing to review.</p>', unsafe_allow_html=True)
        else:
            def status_of(c):
                return {**SRC_LABELS, "Profile": "Account rules" if real_account() else "Your choice"}.get(ss.map_src.get(c), "Not mapped")
            order = sorted(vis, key=lambda c: (0 if ss.map_src.get(c) in ("Similar", "Suggested") else 1 if not ss.mapping.get(c) else 2, cols.index(c)))
            view = pd.DataFrame({"Source column": order, "Example values": [ss.map_samples.get(c, "") for c in order],
                                 "Maps to": [KEY_TO_OPTION.get(ss.mapping.get(c, ""), NOT_USED) for c in order], "Status": [status_of(c) for c in order]})
            st.markdown('<p class="note">Change a row if it is wrong. Leave a column as "not used" if you do not need it.</p>', unsafe_allow_html=True)
            ed = st.data_editor(view, key=f"map_ed_{ss.map_ver}_{int(show_all)}", hide_index=True, **STRETCH, height=min(520, 38 + 35 * len(view)),
                                disabled=["Source column", "Example values", "Status"],
                                column_config={"Source column": st.column_config.TextColumn(width="medium"), "Example values": st.column_config.TextColumn(width="large"),
                                               "Maps to": st.column_config.SelectboxColumn("Maps to", options=FIELD_OPTIONS, required=True, width="large"),
                                               "Status": st.column_config.TextColumn(width="small")})
            new = {src: OPTION_TO_KEY.get(opt, "") for src, opt in zip(ed["Source column"], ed["Maps to"])}
            changed = {c: k for c, k in new.items() if ss.mapping.get(c, "") != k}
            if changed:
                ss.mapping.update(changed)
                for c_ in changed:
                    ss.map_src[c_] = "Profile"
                touch_columns(changed)
                st.rerun()
        add_columns_panel(cols)


_COMBINE_HOW = {"first": "the first column that has a value is used (a column holding 0 counts as a value)", "sum": "the columns are added together", "join": "the columns are joined with a space",
                "list": "the columns are tried in order"}


def _col_total(c):
    ss = st.session_state
    memo = ss.setdefault("coltot", {})
    key = (ss.file_id, tuple(ss.sheet_sel), len(ss.raw), c)
    if key not in memo:
        v, _ = num_series(ss.raw[c])
        memo[key] = float(v.fillna(0).sum())
    return memo[key]


def add_columns_panel(cols):
    """Put several SOV columns into one field - for example buildprem1 + bppprem1 + olotprem1 + bincprem1 = Premium."""
    ss = st.session_state
    st.markdown("**Fields fed by more than one column**")
    by = {}
    for c in cols:
        k = ss.mapping.get(c)
        if k in FIELD_BY_KEY:
            by.setdefault(k, []).append(c)
    multi = {k: v for k, v in by.items() if len(v) > 1}
    if multi:
        lines = []
        for k, v in multi.items():
            f = FIELD_BY_KEY[k]
            tot = ""
            if f[3] == "num" and f[4] == "sum":
                tot = " = **" + format(sum(_col_total(c) for c in v), ",.0f") + "**"
            lines.append("- **" + f[1] + "** = " + " + ".join("`" + c + "`" for c in v) + tot + "  ·  " + _COMBINE_HOW[f[4]])
        st.markdown("\n".join(lines))
    else:
        st.markdown('<p class="note">None yet. A field can be fed by several columns - for example Premium by the four premium columns of a bordereau. Add them below.</p>', unsafe_allow_html=True)
    n = ss.addcols_n
    fopts = [field_option(f[0]) for f in FIELDS]
    with st.form(f"addcols_form_{n}"):
        c1, c2 = st.columns([2, 5])
        fld = c1.selectbox("Field", fopts, index=fopts.index(field_option("Premium")), key=f"addcols_f_{n}")
        pick = c2.multiselect("Columns to add", cols, key=f"addcols_c_{n}", format_func=lambda c: c + "   (now: " + (FIELD_BY_KEY[ss.mapping[c]][1] if ss.mapping.get(c) in FIELD_BY_KEY else "not used") + ")")
        go = st.form_submit_button("Add these columns to the field", type="primary")
    st.markdown('<p class="note">A column can feed one field, so adding a column moves it from the field it was on. To take a column off a field, set it to "- not used -" in the table above (tick Show all columns). The choice is saved to the account.</p>', unsafe_allow_html=True)
    if go:
        if not pick:
            flash("Pick at least one column to add.", "warn")
        else:
            key = OPTION_TO_KEY[fld]
            changed = {c: key for c in pick if ss.mapping.get(c, "") != key}
            if changed:
                ss.mapping.update(changed)
                for c_ in changed:
                    ss.map_src[c_] = "Profile"
                touch_columns(changed)
                ss.map_ver += 1
                flash("Added " + ", ".join(changed) + " to " + FIELD_BY_KEY[key][1] + (" and saved it to " + ss.S["profile"] + "." if real_account() else " (this SOV has no account yet, so it applies to this session only)."))
            else:
                flash("Those columns already feed that field.", "warn")
            ss.addcols_n += 1
            st.rerun()


def _opt(code, cb):
    lab = cb.label(code)
    return f"{code} - {lab}" if lab else str(code)


def default_codes_section(kind, title, res):
    """Accounts such as APD and DOL use one construction / occupancy for every location - nothing to review, only to confirm."""
    ss = st.session_state
    S = ss.S
    cb = res["books"][kind]
    key = "default_con" if kind == "con" else "default_occ"
    code = str(S[key])
    with section(title, f"default {code} - {cb.label(code) or 'custom'} used for every location", False):
        st.markdown(f'<p class="note">The account <b>{S["profile"]}</b> uses one {title.lower()} code for every location, so there is nothing to review here.</p>', unsafe_allow_html=True)
        opts = cb.options()
        cur = _opt(code, cb)
        if cur not in opts:
            opts = [cur] + opts
        c1, c2 = st.columns([3, 2])
        new = c1.selectbox(f"Default {title.lower()} code", opts, index=opts.index(cur), key=f"dflt_{kind}_{ss.profile_ver}")
        if new != cur:
            S[key] = new.split(" - ")[0]
            st.rerun()
        if c2.button(f"Use the SOV's {title.lower()} descriptions instead", key=f"nodflt_{kind}"):
            S["use_default_codes"] = False
            st.rerun()


def code_section(kind, title, res):
    ss = st.session_state
    if res.get("default_codes"):
        default_codes_section(kind, title, res)
        return
    cb = res["books"][kind]
    t = res["tables"][kind]
    if t.empty:
        with section(title, "no column mapped", False):
            st.info(f"No {title.lower()} column is mapped, so every location gets the unknown code ({cb.unknown}). Map one in Columns above, or use an account with default codes.")
        return
    tiv_all = float(t["tiv"].sum()) or 1.0
    explicit_unknown = t["nd"].isin(["unknown", "unk", "not known", "tbd", "na", "n a"])
    need = t[(t["conf"] < 100) | ((t["code"] == cb.unknown) & ~explicit_unknown)]
    unk_tiv = float(t.loc[t["code"] == cb.unknown, "tiv"].sum())
    status = (f"{len(need)} to review" if len(need) else f"all {len(t)} descriptions matched") + (f"  ·  {unk_tiv / tiv_all:.0%} of TIV unknown" if unk_tiv else "")
    with section(title, status, len(need) > 0):
        only = st.checkbox("Show only items to review", True, key=f"only_{kind}")
        view = (need if only else t).sort_values(["tiv", "desc"], ascending=[False, True]).reset_index(drop=True)
        if view.empty:
            st.markdown('<p class="note">Everything matched the library, the account or the official code list.</p>', unsafe_allow_html=True)
        else:
            opts = cb.options()
            extras = sorted({_opt(c, cb) for c in view["code"]} - set(opts))
            df = pd.DataFrame({"Description": view["desc"], "Code": [_opt(c, cb) for c in view["code"]], "Matched by": view["src"], "Match %": view["conf"],
                               "Locations": view["locs"], "TIV": [money(v) for v in view["tiv"]]})
            ed = st.data_editor(df, key=f"ed_{kind}_{int(only)}_{ss.edit_rev}", hide_index=True, **STRETCH, height=min(480, 40 + 35 * len(df)),
                                disabled=["Description", "Matched by", "Match %", "Locations", "TIV"],
                                column_config={"Code": st.column_config.SelectboxColumn("Code", options=opts + extras, required=True, width="large"),
                                               "Match %": st.column_config.NumberColumn(format="%d", width="small"), "Locations": st.column_config.NumberColumn(format="%d", width="small")})
            changed = 0
            for d, new_opt, old_opt in zip(df["Description"], ed["Code"], df["Code"]):
                if new_opt != old_opt:
                    ss.ov[kind][norm_desc(d)] = str(new_opt).split(" - ")[0]
                    changed += 1
            if changed:
                ss.edit_rev += 1
                st.rerun()
        st.markdown('<p class="note">A code you choose is used at once and saved to ' + (f'<b>{ss.S["profile"]}</b>' if real_account() else 'this session (name the account above to keep it)') +
                    '. Every description and the code it got are recorded in the Rules file that comes with the output.</p>', unsafe_allow_html=True)


def sec_section(res):
    ss = st.session_state
    t = res["tables"]["sec_unmapped"]
    if t.empty:
        return
    with section("Roof and other codes (optional)", f"{len(t)} descriptions without a code", False):
        st.markdown('<p class="note">Type the RMS code for each description. Roof age accepts a year.</p>', unsafe_allow_html=True)
        df = t.rename(columns={"modifier": "Field", "desc": "Description", "locs": "Locations"}).copy()
        df["Code"] = ""
        ed = st.data_editor(df, key=f"ed_sec_{ss.edit_rev}", hide_index=True, **STRETCH, disabled=["Field", "Description", "Locations"])
        changed = False
        for _, r in ed.iterrows():
            if str(r["Code"]).strip():
                ss.ov["sec"].setdefault(r["Field"], {})[r["Description"]] = str(r["Code"]).strip()
                changed = True
        if changed:
            ss.edit_rev += 1
            st.rerun()


def rows_section(res):
    ss = st.session_state
    S = ss.S
    r = res["recon"]
    tr = res.get("total_rows", [])
    n_nm = res["n_nonmod_rows"]
    bits = []
    if tr and not S.get("auto_totals", True):
        bits.append(f"{len(tr)} looks like a totals row")
    if n_nm and not S["prorate"] and not (tr and S.get("auto_totals", True) and n_nm == len(tr)):
        bits.append(f"{n_nm} without an address")
    status = "  ·  ".join(bits) if bits else (f"{r['Row difference']} left out" if r["Row difference"] else "all rows kept")
    with section("Rows", status, bool(bits)):
        with st.form("rows_form"):
            c1, c2 = st.columns(2, gap="large")
            with c1:
                ex = st.text_input("Exclude Excel rows", S.get("exclude_rows", ""), placeholder="e.g. 245, 300-304",
                                   help="Row numbers as shown in Excel. Use for totals, subtotals and notes. Applies to every sheet if several are stacked.")
                dd = st.checkbox("Remove exact duplicate rows", S["drop_duplicates"])
                pr = st.checkbox(f"Remove rows with no address and prorate their value across the rest  ({n_nm} found)", S["prorate"],
                                 help="Their building, contents and BI are spread pro rata over the remaining locations.")
            with c2:
                st.markdown("**Blanket amount**")
                st.caption("Spread an amount across all locations, e.g. a blanket BI limit.")
                b1, b2, b3 = st.columns([1.4, 1, 1])
                ba = b1.number_input("Amount", 0.0, 1e12, float(S.get("blanket_amt", 0.0)), step=100000.0)
                bo = b2.selectbox("Add to", ["Building", "Contents", "BI"], index=["Building", "Contents", "BI"].index(S.get("blanket_on", "Building")))
                bb = b3.selectbox("Spread by", ["Building", "Contents", "BI"], index=["Building", "Contents", "BI"].index(S.get("blanket_basis", "Building")))
            if st.form_submit_button("Apply", type="primary"):
                S.update({"exclude_rows": ex, "drop_duplicates": dd, "prorate": pr, "blanket_amt": float(ba), "blanket_on": bo, "blanket_basis": bb})
                st.rerun()
        st.markdown(f'<p class="note">{r["Reasons"]}</p>', unsafe_allow_html=True)



def status_strip(res):
    r = res["recon"]
    fails, open_w, acc_w = status_counts(res)
    kpis([("Locations", f"{len(res['work']):,}", f"{r['Policies']:,} policies", ""), ("Total TIV", money(r["Cleansed TIV"]), r["Currency"], ""),
          ("Must fix", f"{fails}", "critical checks failing", "bad" if fails else "good"),
          ("Worth a look", f"{open_w}", "warnings" + (f" ({acc_w} accepted)" if acc_w else ""), "warn" if open_w else "good")])
    return fails, open_w


def page_review():
    ss = st.session_state
    st.markdown("##### Review")
    show_flash()
    res = get_result()
    fails, open_w = status_strip(res)
    rules_bar()
    miss = missing_required()
    tr = res.get("total_rows", [])
    if tr:
        rows_txt = ", ".join(map(str, tr[:8])) + (" ..." if len(tr) > 8 else "")
        c1, c2 = st.columns([6, 1.2])
        if ss.S.get("auto_totals", True):
            c1.markdown(f'<div class="banner info">Excel row(s) <b>{rows_txt}</b> looked like totals (no address or policy) and were left out so the TIV is not double counted.</div>', unsafe_allow_html=True)
            c2.button("Put it back", key="keep_tot", on_click=lambda: ss.S.update({"auto_totals": False}), **STRETCH)
        else:
            c1.markdown(f'<div class="banner warn">Excel row(s) <b>{rows_txt}</b> look like totals and are included. This double counts the TIV.</div>', unsafe_allow_html=True)
            c2.button("Leave out", key="drop_tot", type="primary", on_click=lambda: ss.S.update({"auto_totals": True}), **STRETCH)
    for rr in res["recon"].get("Row rules", []):                          # what each row rule did, visible without opening anything
        if rr["note"]:
            banner(f"Row rule <b>{rr['rule']}</b> was skipped: {rr['note']}", "warn")
        elif rr["rows"]:
            banner(f"<b>{rr['rows']:,}</b> row(s) {'deleted' if rr['action'] == 'delete' else 'changed'} by the row rule <b>{rr['rule']}</b> (Excel rows {', '.join(str(x) for x in rr['excel_rows'][:8])}{' ...' if rr['rows'] > 8 else ''}).", "info")
    tcr = res["recon"].get("Text cleaning", [])
    if tcr:                                                                     # what the text cleaning rules did, visible without opening anything
        banner("<b>Text cleaning:</b> " + " ".join(text_report_sentence(x) for x in tcr), "info")
    if miss:
        banner("Still needed before the files are usable: " + ", ".join(miss) + ". Map them in Columns.", "bad")
    elif fails:
        failing = res["qc"][res["qc"]["Status"] == "FAIL"]["Check"].tolist()
        banner(f"{fails} critical issue(s) to fix: " + "; ".join(failing[:3]) + (" ..." if len(failing) > 3 else "") + ". Fix them on the next page.", "bad")
    else:
        banner("No critical issues. Review anything flagged below, then go to Check &amp; fix.", "good")
    columns_section()
    code_section("con", "Construction", res)
    code_section("occ", "Occupancy", res)
    sec_section(res)
    rows_section(res)
    st.markdown("##### Assumptions")
    assumptions_panel("rv")
    footer_nav("Upload", "Check", "Next: check & fix")


# ---- Check & fix ------------------------------------------------------------------------------------------------------
def _style_status(df):
    def colour(v):
        return {"FAIL": "background-color:#FBECEA;color:#7A1F16;font-weight:600", "WARN": "background-color:#FFF4DD;color:#7A5200",
                "PASS": "color:#1E8E5A", "INFO": "color:#5A6B85", "ACCEPTED": "color:#5A6B85", "OFF": "color:#8793A6",
                "OK": "background-color:#EAF6F0;color:#14532D", "Explained": "background-color:#FFF4DD;color:#7A5200", "CHECK": "background-color:#FFF4DD;color:#7A5200;font-weight:600",
                "MISMATCH": "background-color:#FBECEA;color:#7A1F16;font-weight:600", "SKIPPED": "color:#8793A6;font-style:italic"}.get(v, "")
    try:
        return df.style.map(colour, subset=["Status"])
    except AttributeError:
        return df.style.applymap(colour, subset=["Status"])


def _row_nos(res, ids):
    w = res["work"]
    return w.loc[w["_id"].isin(ids), "_row"].tolist()


def _set_edits(ids, fields, value):
    ss = st.session_state
    for i in ids:
        for fk in fields:
            ss.edits.setdefault(int(i), {})[fk] = value


def run_action(cid, act, res, ids, code=None):
    """One-click fixes. Everything goes through settings or row edits, so it re-runs the whole cleanse and the checks."""
    ss = st.session_state
    k = act["kind"]
    if k == "setting":
        ss.S.update(act["set"])
    elif k == "fill_down":
        ss.S["fill_down"] = sorted(set(ss.S.get("fill_down") or []) | set(act["fields"]))
    elif k == "add_rule":                                      # saved with the account: the rule is applied on every SOV from now on
        have = [normalize_rule(x) for x in (ss.S.get("row_rules") or [])]
        rule = normalize_rule(act["rule"])
        if rule not in have:
            have.append(rule)
        ss.S["row_rules"] = have
    elif k == "text_preset":                                   # saved with the account: the text rule is applied on every SOV from now on
        ss.S["text_rules"] = add_text_preset(ss.S.get("text_rules"), act["preset"])
    elif k == "exclude":
        ss.S["exclude_rows"] = ", ".join(str(x) for x in sorted(parse_row_list(ss.S.get("exclude_rows", "")) | set(_row_nos(res, ids))))
    elif k == "set_field":
        _set_edits(ids, act["fields"], act["value"])
    elif k == "expiry_plus_1y":
        w = res["work"]
        for _, r in w[w["_id"].isin(ids) & w["inc"].notna()].iterrows():
            ss.edits.setdefault(int(r["_id"]), {})["Exp_Description"] = (r["inc"] + pd.DateOffset(years=1)).strftime("%Y-%m-%d")
    elif k == "default_code" and code:
        _set_edits(ids, [act["field"]], code)
    elif k == "premium_once":                                 # the first row of each affected policy keeps the premium, the repeats become 0
        w = res["work"]
        pols = w.loc[w["_id"].isin(ids), "ACCNTNUM"].unique()
        sub = w[w["ACCNTNUM"].isin(pols)]
        first = sub.groupby("ACCNTNUM")["_id"].transform("first")
        for rid in sub.loc[sub["_id"] != first, "_id"]:
            ss.edits.setdefault(int(rid), {})["Premium"] = "0"
    ss.edit_rev += 1


def collect_edits(view: pd.DataFrame, out: pd.DataFrame, ed_cols: list) -> dict:
    """Compare the table before and after the user's typing -> {row id: {field key: new value}}. Only cells that changed."""
    found = {}
    for rid in view.index:
        for fk, lab in ed_cols:
            old, new = view.at[rid, lab], out.at[rid, lab]
            if (pd.isna(old) and pd.isna(new)) or str(old) == str(new):
                continue
            val = "" if pd.isna(new) else str(new)
            kind = EDIT_FIELDS[fk][2]
            if kind.startswith("code"):
                val = val.split(" - ")[0]
            elif kind == "num" and val:
                try:
                    val = f"{float(val):.10g}" if fk in ("Lat", "Long") else f"{float(val):.2f}".rstrip("0").rstrip(".")
                except ValueError:
                    pass
            found.setdefault(int(rid), {})[fk] = val
    return found


BULK_METHODS = {"set": "Set every row to this value", "clear": "Clear the value", "zip5": "Cut to a 5-digit ZIP (77521-2291 and 77521- become 77521)",
                "digits": "Keep the digits only", "first_n": "Keep the first N characters", "trim": "Trim spaces and stray - . , ; : / at the ends"}


def _bulk_methods(fk):
    kind = EDIT_FIELDS[fk][2]
    if kind.startswith("code"):
        return ["set"]
    if kind == "num":
        return ["set", "clear"]
    return (["zip5"] if fk == "Postalcode_Original" else []) + ["set", "clear", "trim", "first_n"] + (["digits"] if fk == "Postalcode_Original" else [])


def bulk_new_value(method, cur, value="", n=0):
    """The corrected text for one row. cur = what the SOV holds now."""
    cur = "" if cur is None or (isinstance(cur, float) and cur != cur) else str(cur)
    if method == "set":
        return str(value)
    if method == "clear":
        return ""
    if method == "zip5":
        return us_zip5(cur)
    if method == "digits":
        return re.sub(r"\D", "", cur)
    if method == "first_n":
        return cur[:max(int(n), 0)]
    if method == "trim":
        return re.sub(r"\s+", " ", cur).strip(" -.,;:/")
    return cur


def bulk_fix_panel(cid, res, ids, fields):
    """Fix EVERY affected row of an issue at once - the table below only holds the first 300 and is edited one cell at a time."""
    ss = st.session_state
    n_all = len(ids)
    with st.expander(f"Fix all {n_all:,} affected rows at once", expanded=(n_all > 300)):
        st.markdown('<p class="note">Choose what to do to the field on every affected row. You see what would change before anything is applied; it is recorded as corrections (listed below and undoable).</p>', unsafe_allow_html=True)
        fk = st.selectbox("Field", fields, format_func=lambda f: EDIT_FIELDS[f][0], key=f"bk_f_{cid}")
        label, col, kind = EDIT_FIELDS[fk]
        method = st.selectbox("What to do", _bulk_methods(fk), format_func=lambda m: BULK_METHODS[m], key=f"bk_m_{cid}_{fk}")
        value, nchars = "", 0
        if method == "set":
            if kind.startswith("code"):
                cb = res["books"][kind.split(":")[1]]
                value = st.selectbox("Code", cb.options(), key=f"bk_v_{cid}_{fk}").split(" - ")[0]
            else:
                value = st.text_input("Value", key=f"bk_v_{cid}_{fk}")
        if method == "first_n":
            nchars = int(st.number_input("Number of characters", min_value=1, value=5, step=1, key=f"bk_n_{cid}_{fk}"))
        w = res["work"]
        sub = w[w["_id"].isin(ids)]
        cur_vals = dict(zip(sub["_id"], sub[col]))
        change = {}
        for rid, cur in cur_vals.items():
            new = bulk_new_value(method, cur, value, nchars)
            if kind == "num":
                old = "" if cur is None or (isinstance(cur, float) and cur != cur) else f"{float(cur):.10g}"
                if new and parse_num(new) != parse_num(new):
                    new = old
            else:
                old = "" if cur is None or (isinstance(cur, float) and cur != cur) else str(cur)
            if str(new) != old:
                change[int(rid)] = (old, str(new))
        ex = [f"{a or '(blank)'} becomes {b or '(blank)'}" for a, b in list(change.values())[:5]]
        if method == "set" and not str(value).strip() and kind != "num":
            st.markdown('<p class="note">Type the value to set.</p>', unsafe_allow_html=True)
        elif change:
            st.markdown(f"**{len(change):,}** of {n_all:,} rows would change, for example: " + "; ".join(ex))
        else:
            st.markdown("No row would change.")
        if st.button(f"Apply to {len(change):,} rows", key=f"bk_go_{cid}", type="primary", disabled=not change or (method == "set" and kind == "num" and parse_num(value) != parse_num(value))):
            for rid, (old, new) in change.items():
                ss.edits.setdefault(rid, {})[fk] = new
            ss.edit_rev += 1
            flash(f"Applied to {len(change):,} rows: {BULK_METHODS[method].lower()} ({label}). The checks have been re-run.")
            st.rerun()


BULK_SAFE = {"setting", "fill_down", "text_preset"}              # change a setting only, never a value: ticked by default in 'Fix everything at once'


def bulk_plan(res, open_ids):
    """Every one-click fix of every open issue that would change something, in the order of the issues."""
    ss = st.session_state
    plan = []
    for cid in open_ids:
        ids = res["issues"].get(cid, [])
        for i, act in enumerate(CHECKS[cid][5]):
            k = act["kind"]
            if k in ("goto", "default_code") or not ids:
                continue
            if k == "setting" and all(ss.S.get(a_) == b_ for a_, b_ in act["set"].items()):
                continue
            if k == "fill_down" and set(act["fields"]) <= set(ss.S.get("fill_down") or []):
                continue
            plan.append({"cid": cid, "i": i, "act": act, "rows": len(ids), "on": i == 0 and k in BULK_SAFE})
    return plan


def bulk_panel(res, open_):
    """Check & fix: apply every ticked one-click fix together, and accept every open warning in one go."""
    ss = st.session_state
    plan = bulk_plan(res, open_["ID"].tolist())
    warns = [c for c, s_ in zip(open_["ID"], open_["Severity"]) if s_ != "Critical"]
    if not plan and not warns:
        return
    with st.expander(f"Fix everything at once  ·  {len(plan)} one-click fix(es), {len(warns)} open warning(s)"):
        if plan:
            st.markdown('<p class="note">Tick the fixes to apply and press the button - they are applied together and every check is re-run once. Fixes that only change a setting are ticked; fixes that change or remove rows are not.</p>', unsafe_allow_html=True)
            df = pd.DataFrame({"Apply": [p["on"] for p in plan], "Issue": [f"{p['cid']} - {CHECKS[p['cid']][1]}" for p in plan], "Fix": [p["act"]["label"] for p in plan], "Rows": [p["rows"] for p in plan]})
            sig = hashlib.md5("|".join(f"{p['cid']}{p['i']}{p['rows']}" for p in plan).encode()).hexdigest()[:8]
            ed = st.data_editor(df, key=f"bulkplan_{sig}_{ss.edit_rev}", hide_index=True, **STRETCH, disabled=["Issue", "Fix", "Rows"], height=min(420, 40 + 35 * len(df)),
                                column_config={"Apply": st.column_config.CheckboxColumn("Apply", width="small"), "Rows": st.column_config.NumberColumn(format="%d", width="small")})
            picked = [p for p, on in zip(plan, ed["Apply"]) if on]
            if st.button(f"Apply {len(picked)} ticked fix(es)", key="bulk_apply", type="primary", disabled=not picked):
                for p in picked:
                    run_action(p["cid"], p["act"], res, res["issues"].get(p["cid"], []))
                flash(f"Applied {len(picked)} fix(es). Every check has been re-run.")
                st.rerun()
        if warns:
            note = st.text_input("Note for the accepted warnings", key="bulk_ack_note", placeholder="Optional note, e.g. reviewed with the broker")
            if st.button(f"Accept all {len(warns)} open warning(s)", key="bulk_accept", help="Only warnings and information - critical checks can never be accepted. They are recorded in the review workbook and the Rules file."):
                for c_ in warns:
                    ss.ack[c_] = note.strip() or "accepted in bulk"
                flash(f"Accepted {len(warns)} warning(s).")
                st.rerun()


def _edit_table(cid, res, ids, fields):
    """Editable table of the affected rows. Edits become row-level corrections."""
    ss = st.session_state
    w = res["work"]
    sub = w[w["_id"].isin(ids)].head(300).copy()
    if sub.empty:
        return
    have_sheet = (sub["Sheet"] != "").any()
    edit_cols = [EDIT_FIELDS[f][1] for f in fields]
    ctx = ["_row"] + (["Sheet"] if have_sheet else []) + [c for c in ("ACCNTNUM", "LOCNUM") if c not in edit_cols]
    ctx += [c for c in ("Street (SOV)", "City (SOV)", "State (SOV)") if c not in edit_cols][:2] + ["TIV"]
    ed_cols, cfg = [], {}
    cbs = {"con": res["books"]["con"], "occ": res["books"]["occ"]}
    for fk in fields:
        label, col, kind = EDIT_FIELDS[fk]
        if kind.startswith("code"):
            cb = cbs[kind.split(":")[1]]
            sub[label] = [_opt(c, cb) for c in sub[col]]
            opts = cb.options() + [o for o in sub[label].unique() if o not in set(cb.options())]
            cfg[label] = st.column_config.SelectboxColumn(label, options=opts, required=True, width="large")
        elif kind == "num":
            sub[label] = pd.to_numeric(sub[col], errors="coerce")
            cfg[label] = st.column_config.NumberColumn(label, format="%.6f" if fk in ("Lat", "Long") else "%.0f", width="medium")
        else:
            sub[label] = sub[col].astype(str)
            cfg[label] = st.column_config.TextColumn(label, width="medium")
        ed_cols.append((fk, label))
    view = sub[["_id"] + ctx + [lab for _, lab in ed_cols]].rename(columns={"_row": "Excel row", "ACCNTNUM": "Policy", "LOCNUM": "Loc no.", "Street (SOV)": "Street",
                                                                          "City (SOV)": "City", "State (SOV)": "State"}).set_index("_id")
    cfg["TIV"] = st.column_config.NumberColumn("TIV", format="%.0f")
    n_all = len(ids)
    st.markdown("**Affected rows** - type the correct values and press Apply" + (f"  ·  showing the first 300 of {n_all:,}; use the one-click fixes for the rest" if n_all > 300 else ""))
    with st.form(f"fixform_{cid}_{ss.edit_rev}"):
        out = st.data_editor(view, key=f"fixed_{cid}_{ss.edit_rev}", hide_index=True, **STRETCH, height=min(460, 40 + 35 * len(view)),
                             disabled=[c for c in view.columns if c not in [lab for _, lab in ed_cols]], column_config=cfg)
        go = st.form_submit_button("Apply my changes", type="primary")
    if go:
        found = collect_edits(view, out, ed_cols)
        n_ch = 0
        for rid, d in found.items():
            ss.edits.setdefault(int(rid), {}).update(d)
            n_ch += len(d)
        if n_ch:
            ss.edit_rev += 1
            flash(f"Applied {n_ch} correction(s). The checks have been re-run.")
        else:
            flash("No changes to apply.", "warn")
        st.rerun()


def issue_panel(cid, res):
    ss = st.session_state
    sev, name, what, how, fields, actions = CHECKS[cid]
    qrow = res["qc"][res["qc"]["ID"] == cid].iloc[0]
    ids = res["issues"].get(cid, [])
    st.markdown(f'<div class="fixcard"><h4>{name}<span class="pill {sev}">{sev}</span></h4><div><b>{int(qrow["Rows"]):,}</b> row(s) affected &nbsp;·&nbsp; {cid}</div></div>', unsafe_allow_html=True)
    if sev != "Critical":
        a1, a2 = st.columns([1.6, 3], vertical_alignment="center")
        ack_note = a2.text_input("Note", key=f"ack_note_{cid}", placeholder="Optional note, e.g. confirmed with the broker", label_visibility="collapsed")
        if a1.button("✓ Accept this warning", key=f"ack_{cid}", type="primary", **STRETCH, help="The data is right as it is. It stops counting against the account and is recorded in the review workbook and the Rules file."):
            ss.ack[cid] = ack_note.strip() or "accepted"
            nxt = (ss.get("fix_next") or {}).get(cid)
            if nxt:
                ss.fix_cid = nxt                                # on to the next issue
            flash(f"Accepted {cid}." + (" Next issue." if nxt else ""))
            st.rerun()
    else:
        st.markdown('<p class="note">A critical check has to be fixed (or you export anyway, accepting the risk) - it cannot be accepted.</p>', unsafe_allow_html=True)
    st.markdown(f"**What it means.** {what}")
    st.markdown(f"**How to fix.** {how}")
    if actions:
        st.markdown("**One-click fixes**")
        for i, act in enumerate(actions):
            k = act["kind"]
            if k == "setting" and all(ss.S.get(a_) == b_ for a_, b_ in act["set"].items()):          # already on: say so, rather than show a button that changes nothing
                st.markdown(f'<p class="note">✓ {act["label"]} - already switched on, so the rows still listed hold something this rule cannot read. Use <b>Fix all affected rows at once</b> below.</p>', unsafe_allow_html=True)
                continue
            if k == "default_code":
                cb = res["books"]["con" if act["field"] == "BLDGCLASS" else "occ"]
                c1, c2 = st.columns([3, 2])
                pick = c1.selectbox(act["label"], cb.options(), key=f"dc_{cid}_{ss.edit_rev}")
                if c2.button(f"Apply to all {len(ids):,} rows", key=f"act_{cid}_{i}", disabled=not ids):
                    run_action(cid, act, res, ids, code=pick.split(" - ")[0])
                    flash(f"Set {len(ids):,} row(s) to {pick}.")
                    st.rerun()
            elif k == "goto":
                st.button(act["label"], key=f"act_{cid}_{i}", on_click=goto, args=(act["page"],))
            else:
                label = act["label"] + (f"  ({len(ids):,} rows)" if k in ("exclude", "set_field", "expiry_plus_1y", "premium_once", "add_rule", "text_preset") else "")
                if st.button(label, key=f"act_{cid}_{i}", type="primary" if i == 0 else "secondary"):
                    run_action(cid, act, res, ids)
                    flash(f"Done: {act['label'].lower()}. The checks have been re-run.")
                    st.rerun()
    if fields and ids:
        bulk_fix_panel(cid, res, ids, fields)
        _edit_table(cid, res, ids, fields)
    if sev != "Critical":
        with st.expander("More: this check never applies to the account"):
            st.markdown('<p class="note">Switch the check off for the whole account. It is saved with the account\'s rules and is listed in the Rules file.</p>', unsafe_allow_html=True)
            if st.button(f"Switch {cid} off for {ss.S['profile']}", key=f"off_{cid}"):
                ss.S["skip_checks"] = sorted(set(ss.S.get("skip_checks") or []) | {cid})
                flash(f"{cid} is switched off for {ss.S['profile']}" + (" and saved with its rules." if real_account() else " for this session."))
                st.rerun()


def corrections_panel(res):
    ss = st.session_state
    n_cells = sum(len(v) for v in ss.edits.values())
    with st.expander(f"Corrections made  ·  {n_cells}"):
        if not n_cells:
            st.markdown('<p class="note">Nothing yet. Corrections you make on this page are listed here, can be undone, and are written to the review workbook.</p>', unsafe_allow_html=True)
            return
        rowmap = dict(zip(ss.raw["_id"], ss.raw["_row"]))
        recs = [{"Undo": False, "Excel row": rowmap.get(i), "Field": (EDIT_FIELDS.get(fk) or (FIELD_BY_KEY[fk][1],))[0], "New value": v, "_i": i, "_f": fk}
                for i, d in ss.edits.items() for fk, v in d.items()]
        df = pd.DataFrame(recs)
        ed = st.data_editor(df.drop(columns=["_i", "_f"]), key=f"corr_{ss.edit_rev}", hide_index=True, **STRETCH, disabled=["Excel row", "Field", "New value"], height=min(360, 40 + 35 * len(df)))
        c1, c2, c3 = st.columns([1.4, 1.4, 4])
        if c1.button("Undo ticked", key="undo_ticked", disabled=not ed["Undo"].any()):
            for j in ed.index[ed["Undo"]]:
                i, fk = int(df.at[j, "_i"]), df.at[j, "_f"]
                ss.edits.get(i, {}).pop(fk, None)
                if not ss.edits.get(i):
                    ss.edits.pop(i, None)
            ss.edit_rev += 1
            st.rerun()
        if c2.button("Undo all", key="undo_all"):
            ss.edits = {}
            ss.S["fill_down"] = []
            ss.edit_rev += 1
            st.rerun()


def fix_tab(res):
    ss = st.session_state
    qc = res["qc"]
    show_info = st.checkbox("Also show informational checks", False, key="fix_info")
    pool = qc[(qc["Status"].isin(["FAIL", "WARN"])) | ((qc["Status"] == "INFO") & show_info)]
    open_ = pool[~pool["ID"].isin(ss.ack)]
    accepted = pool[pool["ID"].isin(ss.ack)]
    order = {"Critical": 0, "Warning": 1, "Info": 2}
    open_ = open_.assign(_o=open_["Severity"].map(order)).sort_values(["_o", "ID"])
    options = open_["ID"].tolist()
    bulk_panel(res, open_)
    ss["fix_next"] = {c: (options[i + 1] if i + 1 < len(options) else (options[i - 1] if i else None)) for i, c in enumerate(options)}
    if not options:
        banner("<b>Nothing left to fix.</b> Every critical check passes and every warning is fixed or accepted.", "good")
    else:
        word = {"Critical": "Must fix", "Warning": "Worth a look", "Info": "Info"}
        lab = {r["ID"]: f"{word[r['Severity']]}  ·  {r['Check']}  ({int(r['Rows']):,})" for _, r in open_.iterrows()}
        if ss.fix_cid not in options:
            ss.fix_cid = options[0]
        left, right = st.columns([2.2, 3.8], gap="large")
        with left:
            st.markdown(f"**{len(options)} to work through**")
            rk = "fixsel_" + hashlib.md5("|".join(options).encode()).hexdigest()[:8]
            sel = st.radio("Issues", options, index=options.index(ss.fix_cid), format_func=lambda i: lab[i], key=rk, label_visibility="collapsed")
            ss.fix_cid = sel
        with right:
            issue_panel(sel, res)
    if len(accepted):
        with st.expander(f"Accepted warnings  ·  {len(accepted)}"):
            for _, r in accepted.iterrows():
                c1, c2 = st.columns([6, 1])
                c1.markdown(f"**{r['ID']}** {r['Check']} ({int(r['Rows']):,} rows) &nbsp;·&nbsp; <span class='note'>{ss.ack.get(r['ID'], '')}</span>", unsafe_allow_html=True)
                if c2.button("Reopen", key=f"reopen_{r['ID']}"):
                    ss.ack.pop(r["ID"], None)
                    st.rerun()
    corrections_panel(res)


def compare_with_last(res):
    ss = st.session_state
    acct = slug(ss.project.get("name", ""), "").lower()
    if not acct:
        return
    prev = [h for h in ss.lib.history() if h.get("account") == acct and h.get("kind") == "export"]
    if not prev:
        return
    h = prev[0]
    r = res["recon"]
    dl = (len(res["work"]) - h["locations"]) / h["locations"] if h.get("locations") else 0
    dt_ = (r["Cleansed TIV"] - h["tiv"]) / h["tiv"] if h.get("tiv") else 0
    tone = "warn" if abs(dt_) > 0.10 or abs(dl) > 0.10 else "info"
    banner(f"<b>Compared with the last export of this account</b> ({h['on'][:10]}, {h.get('period') or 'no period'}, app v{h.get('app', '?')}): "
           f"locations {h['locations']:,} &rarr; {len(res['work']):,} ({dl:+.1%}), TIV {money(h['tiv'])} &rarr; {money(r['Cleansed TIV'])} ({dt_:+.1%}).", tone)


def page_check():
    ss = st.session_state
    st.markdown("##### Check & fix")
    show_flash()
    res = get_result()
    w, qc, r = res["work"], res["qc"], res["recon"]
    fails, open_w, acc_w = status_counts(res)
    geo = w["LAT"].notna().mean() if len(w) else 0
    n_cells = sum(len(v) for v in ss.edits.values())
    if fails:
        banner(f"<b>Needs attention.</b> {fails} critical check(s) failing. Work through them below, or export anyway if you accept the risk.", "bad")
    elif open_w:
        banner(f"<b>Ready for RMS.</b> No critical issues. {open_w} warning(s) are worth a look.", "good")
    else:
        banner("<b>Ready for RMS.</b> Every critical check passes" + (f" and {acc_w} warning(s) were accepted." if acc_w else " and there are no open warnings."), "good")
    kpis([("Locations", f"{len(w):,}", f"{r['Policies']:,} policies", ""), ("Total TIV", money(r["Cleansed TIV"]), r["Currency"], ""),
          ("Must fix", f"{fails}", "critical checks", "bad" if fails else "good"), ("Worth a look", f"{open_w}", "open warnings", "warn" if open_w else "good"),
          ("Corrections", f"{n_cells}", "made by you", ""), ("Coordinates", f"{geo:.0%}", "of locations", "good" if geo > .95 else "")])
    compare_with_last(res)
    tabs = st.tabs(["Fix issues", "Exposure", "Reconciliation", "Control totals", "All checks", "Coordinates (optional)"])
    with tabs[0]:
        fix_tab(res)
    with tabs[1]:
        c1, c2 = st.columns(2, gap="large")
        with c1:
            st.markdown("**Top 10 locations by TIV**")
            show_df(top_concentration(w).style.format({"TIV": "{:,.0f}", "% of TIV": "{:.1f}"}))
            st.markdown("**TIV by state**")
            by = w.groupby("ST")["TIV"].sum().sort_values(ascending=False).head(15)
            if len(by):
                st.bar_chart(by)
        with c2:
            for kind, lab in (("con", "construction"), ("occ", "occupancy")):
                t = res["tables"][kind]
                if len(t):
                    d = t.assign(label=t["code"] + " " + t["label"].str.slice(0, 22)).groupby("label")["tiv"].sum().sort_values(ascending=False).head(12)
                    st.markdown(f"**TIV by {lab} code**")
                    st.bar_chart(d)
            if res.get("default_codes"):
                st.markdown(f'<p class="note">The account uses one construction ({ss.S["default_con"]}) and occupancy ({ss.S["default_occ"]}) code for every location, so there is no split by code.</p>', unsafe_allow_html=True)
    with tabs[2]:
        rows = [("SOV rows", f"{r['SOV rows']:,}"), ("Cleansed rows", f"{r['Cleansed rows']:,}"), ("Difference in location count", f"{r['Row difference']:,}"),
                ("SOV TIV (mapped value columns)", f"{r['SOV TIV (mapped value columns)']:,.0f}"), ("Cleansed TIV", f"{r['Cleansed TIV']:,.0f}"),
                ("Difference in TIV", f"{r['TIV difference']:,.0f}"), ("Prorated TIV", f"{r['Prorated TIV']:,.0f}"), ("Prorated TIV (%)", f"{r['Prorated %']:.2f}%"),
                ("Blanket TIV added", f"{r['Blanket TIV']:,.0f}"), ("Building", f"{r['Building']:,.0f}"), ("Contents", f"{r['Contents']:,.0f}"), ("Business income", f"{r['BI']:,.0f}"),
                ("Reason", r["Reasons"])]
        show_df(pd.DataFrame(rows, columns=["Item", "Value"]))
    with tabs[3]:
        st.markdown('<p class="note">Locations, accounts, TIV and premium from the SOV as received, through the cleansed data, to the final LOC and ACC files as they will be exported '
                    '(with the file settings chosen on Export).</p>', unsafe_allow_html=True)
        fc = st.session_state.get("final_cache")
        if (fc and fc["key"] == _final_key()) or len(res["work"]) <= 20000:
            show_control_totals(get_final(res)["ct"])
        else:                                                  # big file: preparing the final files takes a while, so only when asked (every tab runs on every rerun)
            st.markdown(f'<p class="note">This is a large file ({len(res["work"]):,} locations). Preparing the final files for the totals takes about {max(5, int(len(res["work"]) / 1000 * 0.25))} seconds, '
                        f'so it is done on request. It is always done on the Export page.</p>', unsafe_allow_html=True)
            if st.button("Calculate control totals", key="ct_calc", type="primary"):
                get_final(res)
                st.rerun()
    with tabs[4]:
        only = st.checkbox("Hide passing checks", True)
        t = qc.copy()
        t.loc[t["ID"].isin(ss.ack) & ~t["Status"].isin(["PASS", "OFF"]), "Status"] = "ACCEPTED"
        t = t[t["Status"] != "PASS"] if only else t
        show_df(_style_status(t[["ID", "Check", "Severity", "Status", "Rows", "Example rows", "Note"]]))
        ids = sorted({x for s_ in w["Issues"] for x in s_.split() if x})
        pick = st.selectbox("Show the locations behind a check", ["All with issues"] + ids)
        tt = w[w["Issues"] != ""] if pick == "All with issues" else w[w["Issues"].str.contains(pick)]
        cols = ["_row", "ACCNTNUM", "LOCNUM", "Street (SOV)", "City (SOV)", "State (SOV)", "ZIP (SOV)", "TIV", "Issues"]
        st.caption(f"{len(tt):,} location(s)")
        show_df(tt[cols].rename(columns={"_row": "Excel row"}).head(2000))
        if len(tt):
            st.download_button("Download these rows (CSV)", csv_bytes(tt[cols].rename(columns={"_row": "Excel row"})), "issues.csv", "text/csv")
    with tabs[5]:
        geo_tab(res)
    footer_nav("Review", "Export", "Next: export")


def geo_tab(res):
    ss = st.session_state
    w, loc = res["work"], res["loc"]
    miss = int((w["LAT"].isna() & (loc["STREETNAME"] != "")).sum())
    st.markdown(f"**{miss:,}** location(s) with an address but no coordinates. RMS geocodes these itself at import, so this step is optional. "
                f"Coordinates already in the SOV are never overwritten, and results are cached so each address is only looked up once.")
    st.markdown('<p class="note">Uses the Moody\'s RMS Location Intelligence geocoder. Not tested against your tenant yet - run <b>Test one address</b> first and check the answer.</p>', unsafe_allow_html=True)
    c1, c2, c3 = st.columns(3)
    key = c1.text_input("LI API key", os.environ.get("LI_API_KEY", ""), type="password", help="Or set LI_API_KEY in the app's environment variables.")
    host = c2.text_input("Host", os.environ.get("RMS_HOST", "api-euw1.rms.com"))
    ver = c3.selectbox("Geocode version", ["latest", "25.0", "24.0", "23.0", "22.0"])
    verify = st.checkbox("Verify SSL certificate", os.environ.get("SSL_VERIFY", "1") not in ("0", "false", "False"))
    b1, b2 = st.columns([1, 1])
    idx = w.index[w["LAT"].isna() & (loc["STREETNAME"] != "")]
    if b1.button("Test one address", disabled=(not key or not len(idx))):
        import requests
        i = idx[0]
        out, err = geocode_one(requests.Session(), host, ver, key, loc.at[i, "STREETNAME"], loc.at[i, "CITY"], loc.at[i, "STATECODE"], loc.at[i, "POSTALCODE"], loc.at[i, "CNTRYCODE"], verify)
        st.write(f"{loc.at[i, 'STREETNAME']}, {loc.at[i, 'CITY']} {loc.at[i, 'STATECODE']} {loc.at[i, 'POSTALCODE']}")
        st.success(f"Latitude {out[0]:.6f}, longitude {out[1]:.6f}, level {out[2]}") if out else st.error(err)
    lim = b2.number_input("Max addresses this run", 1, 50000, min(500, max(miss, 1)))
    if st.button("Geocode missing locations", type="primary", disabled=(not key or not miss)):
        bar = st.progress(0.0, text="Geocoding...")
        out = geocode_missing(loc, w, ss.lib, key, host, ver, verify, limit=int(lim), progress=lambda f: bar.progress(min(f, 1.0), text=f"Geocoding... {f:.0%}"))
        bar.empty()
        if out["errors"]:
            st.warning(f"{out['found']} of {out['requested']} found. First errors: " + " | ".join(out["errors"]))
        else:
            flash(f"Geocoded {out['found']} of {out['requested']} addresses.")
        st.rerun()


# ---- Export -----------------------------------------------------------------------------------------------------------
def _final_key():
    ss = st.session_state
    S = ss.S
    return (ss.res_sig, bool(S.get("ss_ff")), S.get("ss_scope"), S.get("copies_designcode"), bool(S.get("copies_sitelim_zero")), S.get("export_layout"))


def get_final(res):
    """The final LOC and ACC exactly as exported, with their control totals. Cached per result and file settings."""
    ss = st.session_state
    S = ss.S
    key = _final_key()
    fc = ss.get("final_cache")
    if not fc or fc["key"] != key:
        with st.spinner("Preparing the final LOC and ACC files..."):
            loc, acc = final_frames(res, S)
            ss["final_cache"] = {"key": key, "loc": loc, "acc": acc, "ct": control_totals(res, loc, acc, S)}
    return ss["final_cache"]


def show_control_totals(ct):
    banner(ct["headline"], "good" if ct["ok"] and not ct["review"] else ("bad" if not ct["ok"] else "warn"))
    sm, dt = ct_display(ct)
    show_df(_style_status(sm))
    for _, r_ in sm.iterrows():
        if r_["Explanation"]:
            st.markdown(f"- **{r_['Measure']}** ({r_['Status']}): {r_['Explanation']}")
    with st.expander("File detail and integrity checks", expanded=not ct["ok"]):
        show_df(_style_status(dt))
    st.markdown('<p class="note">SOV figures leave out totals rows. <b>Cleansed minus SOV</b> is explained by the rows left out and the account\'s assumptions; '
                '<b>Cleansed minus final</b> must be zero - the final figures are re-read from the LOC and ACC files themselves.</p>', unsafe_allow_html=True)


def log_export(kind, key):
    ss = st.session_state
    if key in ss.logged or ss.res is None:
        return
    ss.logged.add(key)
    res, r = ss.res, ss.res["recon"]
    fails, open_w, acc_w = status_counts(res)
    fc = ss.get("final_cache")
    ct = fc["ct"] if fc else None
    name = ss.S.get("profile", "General")
    rv = 0
    if real_account(name):
        rv, _ = ss.lib.freeze(name, f"Download of {ss.file_name or 'the SOV'} ({kind})")      # the first download freezes the working copy as the next version
    snap = (ss.exp or {}).get("snap") or {}
    o = snap.get("outputs") or {}
    ss.lib.log_export({"kind": "export", "account": slug(ss.project.get("name", ""), "").lower(), "name": ss.project.get("name", ""), "period": ss.project.get("period", ""),
                       "lob": ss.project.get("lob", ""), "profile": name, "profile_version": rv or (snap.get("account") or {}).get("version", 0), "rules_hash": (snap.get("account") or {}).get("rules_hash", ""),
                       "file": ss.file_name, "locations": int(len(res["work"])), "policies": int(r["Policies"]), "tiv": float(r["Cleansed TIV"]), "fails": fails, "warns": open_w, "accepted": acc_w,
                       "premium": float(ct["final_premium"]) if ct else float(res["control"]["cleansed_premium"]), "control_ok": bool(ct["ok"]) if ct else None,
                       "loc_sha256": (o.get("loc") or {}).get("sha256", ""), "acc_sha256": (o.get("acc") or {}).get("sha256", ""),
                       "corrections": int(sum(len(v) for v in ss.edits.values())), "files": kind})


def page_export():
    ss = st.session_state
    st.markdown("##### Export")
    show_flash()
    res = get_result()
    S, P = ss.S, ss.project
    fails, open_w, acc_w = status_counts(res)
    if fails:
        banner(f"{fails} critical check(s) are still failing. You can still download, but RMS may reject the files.", "bad")
    else:
        banner("Ready for RMS." + (f" {open_w} open warning(s)." if open_w else ""), "good")
    c1, c2 = st.columns([2, 3], gap="large")
    with c1:
        pv = ss.profile_ver                                    # new account -> the controls start from that account's settings
        for k_, v_ in ((f"exp_ssff_{pv}", bool(S["ss_ff"])), (f"exp_fmt_{pv}", S.get("export_format", "csv") if S.get("export_format") in ("csv", "txt") else "csv"),
                       (f"exp_lay_{pv}", S.get("export_layout", "full") if S.get("export_layout") in LAYOUT_LABELS else "full")):
            if k_ not in ss:                                  # state set once, no moving default: a default that follows the choice made would drop every second change
                ss[k_] = v_
        sf = st.checkbox("Add storm-surge (SS) and fire-following (FF) copies", key=f"exp_ssff_{pv}",
                         help="As the original 'Create SS FF' step: _SS copies keep the flood terms as windstorm, _FF copies keep the fire terms as earthquake, with matching ACC rows.")
        fmt = st.selectbox("File format", ["csv", "txt"], key=f"exp_fmt_{pv}", format_func=lambda x: {"csv": "CSV (comma separated, .csv)", "txt": "TXT (tab separated, .txt)"}[x])
        lay = st.selectbox("Columns", list(LAYOUT_LABELS), key=f"exp_lay_{pv}", format_func=lambda x: LAYOUT_LABELS[x])
        S["ss_ff"], S["export_format"], S["export_layout"] = sf, fmt, lay
        inc_final = st.checkbox("Include the final LOC and ACC in the review workbook", True, help="Every row, exactly as exported. Untick for a smaller, faster workbook (the files are in the ZIP anyway).")
        inc_raw = st.checkbox("Include the raw SOV in the review workbook", False)
    commit_session_columns()                                   # the mapping as used becomes part of the account before the rules are stamped on the output
    F = get_final(res)
    names = export_names(P, S)
    acct = rules_account_block()
    base = file_base(P)
    names["rules_json"] = f"{base}_Rules_Used.json"
    names["rules_xlsx"] = f"{base}_Rules_{slug(acct['name'], 'account')}" + (f"_v{acct['version']}" if acct.get("version") else "") + ".xlsx"
    key = (F["key"], fmt, names["loc"], names["acc"], acct["version"], acct["rules_hash"], tuple(sorted(ss.ack.items())), tuple(sorted(ss.map_src.items())))
    if ss.exp.get("key") != key:
        with st.spinner(f"Preparing the {fmt.upper()} files and the Rules file ({len(F['loc']):,} LOC rows)..."):
            lb, ab = csv_bytes(F["loc"], fmt), csv_bytes(F["acc"], fmt)
            snap = build_snapshot(S, ss.mapping, ss.map_src, ss.map_samples, res, P, ss.raw, ss.raw_info, ss.file_name, ss.file_sha, len(ss.file_bytes) if ss.file_bytes else None, acct, ss.edits, ss.ack,
                                  _outputs_block(S, names, F["loc"], F["acc"], lb, ab), F["ct"])
            ss.exp = {"key": key, "loc_csv": lb, "acc_csv": ab, "ct_csv": ct_csv(F["ct"]), "snap": snap,
                      "snap_json": json.dumps(snap, indent=1, ensure_ascii=False, default=str).encode("utf-8"), "rules_xlsx": profile_to_xlsx(snapshot_to_profile(snap))}
    E, ct = ss.exp, F["ct"]
    with c2:
        kpis([("LOC rows", f"{len(F['loc']):,}", f"{len(res['work']):,} locations" + (" + SS / FF copies" if sf else ""), ""),
              ("ACC rows", f"{len(F['acc']):,}", f"{ct['final_accounts']:,} accounts", ""), ("TIV", money(ct["final_tiv"]), res["recon"]["Currency"], ""),
              ("Premium", money(ct["final_premium"]), res["recon"]["Currency"], "")])
    st.markdown("**Rules used**")
    if real_account(S.get("profile")):
        banner(f"These files are made with <b>{acct['name']} v{acct['version']}</b> (fingerprint <b>{acct['rules_hash']}</b>)." +
               (f" You have changed the rules since v{acct['version'] - 1}; downloading saves them as v{acct['version']}." if ss.lib.is_dirty(S["profile"]) else " The rules are unchanged since that version."), "info")
    else:
        banner("These rules are <b>not saved to an account</b>. The Rules file still records everything, so the files can be rebuilt - and you can name an account on Review to keep the rules.", "warn")
    with st.expander("How these files were made (plain English)"):
        last = None
        for topic, text in E["snap"]["description"]:
            if topic != last:
                st.markdown(f"**{topic}**")
                last = topic
            st.markdown(f"- {text}")
    st.markdown("**Control totals**")
    show_control_totals(ct)
    st.markdown("**Downloads**")
    d1, d2, d3, d4, d5 = st.columns(5)
    opts = (inc_final, inc_raw)
    if E.get("xlsx") and E.get("xlsx_opts") != opts:            # the workbook on hand was built with other options: drop it (and the zip that holds it)
        E.pop("xlsx", None)
        E.pop("zip_key", None)
    cells = (len(F["loc"]) * len(F["loc"].columns) + len(F["acc"]) * len(F["acc"].columns)) if inc_final else 0
    if d3.button("Build review workbook"):
        with st.spinner("Building the workbook" + (f" (about {max(3, int(cells / 1e6 * 1.6))} seconds)..." if cells > 5e6 else "...")):
            E["xlsx"] = make_workbook(res, P, ss.mapping, ss.raw_info, F["loc"], F["acc"], ss.raw if inc_raw else None, ss.file_name, ss.ack, None, ct=ct, include_final=inc_final, snap=E["snap"])
            E["xlsx_opts"] = opts
    files = {names["loc"]: E["loc_csv"], names["acc"]: E["acc_csv"], "Control_Totals.csv": E["ct_csv"], names["rules_json"]: E["snap_json"], names["rules_xlsx"]: E["rules_xlsx"]}
    if E.get("xlsx"):
        files[names["xlsx"]] = E["xlsx"]
    zk = tuple(files)
    if E.get("zip_key") != zk:
        with st.spinner("Preparing the ZIP package..."):
            E["zip"], E["zip_key"] = make_zip(files), zk
    # every download button is drawn only now, when everything is ready: Streamlit interrupts a running script on any click, so a button shown early could be clicked mid-preparation
    d1.download_button("LOC file", E["loc_csv"], names["loc"], names["mime"], type="primary", on_click=log_export, args=("LOC", key + ("loc",)))
    d2.download_button("ACC file", E["acc_csv"], names["acc"], names["mime"], type="primary", on_click=log_export, args=("ACC", key + ("acc",)))
    if E.get("xlsx"):
        d3.download_button(f"Download workbook ({len(E['xlsx']) / 1e6:,.0f} MB)" if len(E["xlsx"]) > 5e6 else "Download workbook (.xlsx)", E["xlsx"], names["xlsx"],
                           "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", on_click=log_export, args=("workbook", key + ("xlsx",)))
    d4.download_button("RMS package (.zip)", E["zip"], names["zip"], "application/zip", on_click=log_export, args=("package", key + ("zip",)))
    d5.download_button("Rules file (.json)", E["snap_json"], names["rules_json"], "application/json", on_click=log_export, args=("rules", key + ("rules",)))
    st.markdown('<p class="note">The ZIP holds the LOC and ACC, the control totals, the <b>Rules file</b> (Rules_Used.json) and the same rules as an Excel mapping file, and the review workbook if you built it. '
                'Load the SOV and the Rules file on Upload to rebuild exactly these files. File names come from the account; the extension follows the file format above. '
                + (f'The workbook will hold {len(F["loc"]):,} LOC and {len(F["acc"]):,} ACC rows (about {max(1, int(cells * 2.7 / 1e6))} MB, built in about {max(3, int(cells / 1e6 * 1.6))} seconds). ' if inc_final and cells > 5e6 else '')
                + 'Each download is recorded in the Library history.</p>', unsafe_allow_html=True)
    t1, t2 = st.tabs(["LOC preview", "ACC preview"])
    with t1:
        show_df(F["loc"].head(200))
    with t2:
        show_df(F["acc"].head(200))
    st.button("Back", key="exp_back", on_click=goto, args=("Check",))


# ---- Accounts -----------------------------------------------------------------------------------------------------------
def _import_profile_file(up):
    ss = st.session_state
    try:
        if up.name.lower().endswith(".json"):
            p, problems = profile_from_json(up.getvalue()), []
        else:
            p, problems = profile_from_xlsx(up.getvalue())
    except Exception as e:
        flash(f"Could not read that mapping file: {e}", "warn")
        return
    existing = ss.lib.get_profile(p["name"])
    if existing and (existing.get("edited") or not existing.get("builtin")):
        p["version"] = max(int(p["version"]), int(existing["version"])) + 1
    p["by"], p["on"] = _who(), _now()
    p["history"].append({"v": p["version"], "on": _now(), "by": _who(), "note": f"Imported from {up.name}", "summary": []})
    ss.lib.put_profile(p)
    ss.lib._set_frozen(p["name"])
    ss.acct_sel = p["name"]
    ss.profile_ver += 1
    flash(f"Imported '{p['name']}' (version {p['version']}): {len(p['columns'])} columns, {len(p['settings'])} assumptions, "
          f"{sum(len(v) for k, v in p['codes'].items() if k != 'sec') + sum(len(v) for v in p['codes'].get('sec', {}).values())} codes." + (f" {len(problems)} item(s) skipped: " + "; ".join(problems[:3]) if problems else ""))


def page_rules():
    ss = st.session_state
    lib = ss.lib
    st.markdown("##### Rules - one rule set per account")
    show_flash()
    P = profiles()
    names = list(P)
    if ss.acct_sel not in names:
        ss.acct_sel = ss.S.get("profile") if ss.S.get("profile") in names else names[0]
    left, right = st.columns([2, 6], gap="large")
    with left:
        def lab(n):
            return n + ("" if (P[n]["columns"] or P[n]["settings"]) else "  (not set up)") + ("  ●" if lib.is_dirty(n) else "")
        sel = st.radio("Accounts", names, index=names.index(ss.acct_sel), format_func=lab, key=f"rl_radio_{ss.profile_ver}", label_visibility="collapsed")
        ss.acct_sel = sel
        st.caption("● = changes saved since the last version")
        with st.expander("New account..."):
            new_account_form("na_rl")
        with st.expander("Import a mapping file or a Rules file"):
            up = st.file_uploader("Mapping file (.xlsx) or Rules_Used.json / backup (.json)", type=["xlsx", "json"], key="acct_up", label_visibility="collapsed")
            if up is not None and st.button("Import", key="acct_imp", type="primary"):
                _import_profile_file(up)
                st.rerun()
    p = P[sel]
    dirty = lib.is_dirty(sel)
    stored = lib._stored_or_new(sel) or p
    with right:
        n_cols = sum(1 for e in p["columns"].values() if e.get("f") not in ("-", ""))
        eff = profile_effective_settings(p)
        n_codes = sum(len(v) for k, v in p["codes"].items() if k != "sec") + sum(len(v) for v in p["codes"].get("sec", {}).values())
        kpis([("Version", f"v{p['version']}", (f"changes saved - v{p['version'] + 1} on next download" if dirty else "no changes since"), "warn" if dirty else "good"),
              ("Columns", f"{len(p['columns'])}", f"{n_cols} mapped, {len(p['columns']) - n_cols} not used", ""),
              ("Assumptions", f"{len(PROFILE_KEYS)}", f"{sum(1 for k in PROFILE_KEYS if eff[k] != DEFAULTS[k])} differ from the app's defaults", ""),
              ("Codes", f"{n_codes}", "construction / occupancy / roof", "")])
        builtin_update_panel(sel, "rl")
        c1, c2, c3, c4 = st.columns([1.7, 1.7, 1.4, 1.6])
        if ss.raw is not None:
            c1.button("Use for this SOV", key="acct_use", type="primary", disabled=(ss.S.get("profile") == sel), on_click=lambda: (use_profile(sel), ss.update({"profile_locked": True}), flash(f"Applied '{sel}' to this SOV.")), **STRETCH)
        c2.download_button("Rules file (.xlsx)", profile_to_xlsx(p), f"{slug(sel, 'account')}_rules_v{p['version']}.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", **STRETCH)
        c3.download_button("Backup (.json)", profile_to_json(p), f"{slug(sel, 'account')}_rules_v{p['version']}.json", "application/json", **STRETCH)
        if p["builtin"] and p["edited"]:
            if c4.button("Reset to built-in", key="acct_reset", **STRETCH):
                lib.delete_profile(sel)
                if ss.S.get("profile") == sel:
                    use_profile(sel)
                ss.profile_ver += 1
                flash(f"'{sel}' is back to its built-in rules.")
                st.rerun()
        elif not p["builtin"]:
            if c4.button("Delete account", key="acct_del", **STRETCH):
                lib.delete_profile(sel)
                if ss.S.get("profile") == sel:
                    use_profile("General")
                ss.acct_sel = None
                ss.profile_ver += 1
                flash(f"Deleted '{sel}'.")
                st.rerun()
        st.markdown(f'<p class="note">{p.get("description", "")}</p>', unsafe_allow_html=True)
        tabs = st.tabs(["How it works", "Mapping", "Assumptions", "Codes", "Versions", "Details"])
        with tabs[0]:
            cols = _cols_by_field([{"header": e.get("o"), "field": e.get("f")} for e in p["columns"].values()])
            cur_topic = None
            for topic, text in describe_rules(eff, cols):
                if topic != cur_topic:
                    st.markdown(f"**{topic}**")
                    cur_topic = topic
                st.markdown(f"- {text}")
            st.markdown('<p class="note">This description is generated from the account\'s rules, so it can never disagree with what the app does. The same text is in the Rules Used sheet of every review workbook.</p>', unsafe_allow_html=True)
        with tabs[1]:
            cdf = pd.DataFrame([{"SOV column": e.get("o", k), "Maps to": KEY_TO_OPTION.get(e.get("f"), NOT_USED)} for k, e in p["columns"].items()], columns=["SOV column", "Maps to"])
            if cdf.empty:
                st.markdown('<p class="note">No columns yet. Load a SOV for this account on Upload, or add rows here. Every column of a SOV you export is recorded here automatically.</p>', unsafe_allow_html=True)
            st.markdown('<p class="note">Change a row and it is saved at once. A column mapped to "not used" is ignored. Several columns can feed one field (for example Building value) - they are added.</p>', unsafe_allow_html=True)
            ed = st.data_editor(cdf, num_rows="dynamic", hide_index=True, key=f"rl_cols_{sel}_{ss.edit_rev}_{ss.profile_ver}", **STRETCH, height=min(560, 60 + 35 * max(len(cdf), 3)),
                                column_config={"SOV column": st.column_config.TextColumn(required=True), "Maps to": st.column_config.SelectboxColumn("Maps to", options=FIELD_OPTIONS, required=True, width="large")})
            new = {canon_key(r["SOV column"]): {"o": str(r["SOV column"]).strip(), "f": OPTION_TO_KEY.get(r["Maps to"], "-")} for _, r in ed.iterrows() if str(r["SOV column"]).strip() not in ("", "nan", "None")}
            if {k: v["f"] for k, v in new.items()} != {k: (e.get("f") or "-") for k, e in p["columns"].items()}:
                lib.working_update(sel, columns=new, replace_columns=True)
                ss.edit_rev += 1
                if sel == ss.S.get("profile") and ss.raw is not None:
                    init_mapping()
                flash(f"Mapping saved to {sel}.")
                st.rerun()
        with tabs[2]:
            assumptions_panel("rl", account=sel)
        with tabs[3]:
            crow = [{"Type": "Construction" if kind == "con" else "Occupancy", "Description": e.get("d", nd), "Code": e["c"]} for kind in ("con", "occ") for nd, e in (p["codes"].get(kind) or {}).items()]
            crow += [{"Type": col, "Description": d_, "Code": c_} for col, d in (p["codes"].get("sec") or {}).items() for d_, c_ in d.items()]
            if crow:
                show_df(pd.DataFrame(crow))
            else:
                st.markdown('<p class="note">No codes of its own. A code you choose on Review is saved here as you choose it.</p>', unsafe_allow_html=True)
        with tabs[4]:
            if dirty:
                lines = content_diff(lib.frozen_content(sel), lib.current_content(sel))
                st.markdown(f"**Changed since v{p['version']}** (saved; v{p['version'] + 1} is created when an output is downloaded)\n\n" + "\n".join(f"- {x}" for x in lines[:60]))
                if st.button(f"Discard these changes (back to v{p['version']})", key=f"rl_discard_{sel}"):
                    lib.discard_changes(sel)
                    if sel == ss.S.get("profile"):
                        use_profile(sel)
                    ss.profile_ver += 1
                    flash(f"Back to v{p['version']}.")
                    st.rerun()
            fp = {k: s.get("hash", "") for k, s in (stored.get("snapshots") or {}).items()}
            hrows = [{"Version": f"v{h.get('v')}", "When": h.get("on"), "By": h.get("by"), "Note": h.get("note"), "Fingerprint": fp.get(str(h.get("v")), ""), "What changed": "; ".join(h.get("summary") or [])}
                     for h in reversed(p["history"])]
            show_df(pd.DataFrame(hrows))
            snaps = sorted((int(k) for k in (stored.get("snapshots") or {})), reverse=True)
            if snaps:
                c1, c2 = st.columns(2)
                vsel = c1.selectbox("Version", snaps, format_func=lambda v: f"v{v}", key=f"rl_v_{sel}")
                if c1.button("Restore this version as the working copy", key=f"rl_restore_{sel}"):
                    lib.restore_version(sel, vsel)
                    if sel == ss.S.get("profile"):
                        use_profile(sel)
                    ss.profile_ver += 1
                    flash(f"The rules of v{vsel} are the working copy again; they become v{lib.preview_version(sel)} when you next download.")
                    st.rerun()
                pv = lib.profile_at(sel, vsel)
                if pv:
                    c2.download_button(f"Download v{vsel} as an Excel rules file", profile_to_xlsx(pv), f"{slug(sel, 'account')}_rules_v{vsel}.xlsx",
                                       "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key=f"rl_dlv_{sel}_{vsel}")
                st.markdown(f'<p class="note">The last {KEEP_SNAPSHOTS} versions can be restored; the history above keeps them all.</p>', unsafe_allow_html=True)
        with tabs[5]:
            with st.form(f"acct_meta_{sel}_{p['version']}"):
                m1, m2 = st.columns([3, 1])
                desc = m1.text_area("What this account is", p.get("description", ""), height=90)
                lobv = m2.text_input("Line of business", p.get("lob", ""))
                if st.form_submit_button("Save details"):
                    q = copy.deepcopy(stored)
                    q["description"], q["lob"] = desc, lobv
                    lib.put_profile(q)
                    flash("Details saved.")
                    st.rerun()
            dn = st.text_input("Make a copy of these rules named", key=f"acct_dup_{sel}", placeholder=f"{sel} 2027")
            if st.button("Duplicate", key=f"acct_dupgo_{sel}", disabled=not dn.strip()):
                if dn.strip() in P or dn.strip() == "General" or dn.strip().startswith("Replay:"):
                    flash(f"There is already an account called '{dn.strip()}'.", "warn")
                else:
                    lib.create_profile(dn.strip(), copy_from=sel)
                    ss.acct_sel = dn.strip()
                    ss.profile_ver += 1
                    flash(f"Created '{dn.strip()}' as a copy of {sel}.")
                st.rerun()


# ---- Instructions -----------------------------------------------------------------------------------------------------
def page_instructions():
    ss = st.session_state
    st.markdown("##### Instructions")
    tabs = st.tabs(["Quick start", "The pages", "How rules work", "Fixing issues", "Every check", "Every assumption", "FAQ", "Version history", "AmTrust EDW"])
    with tabs[0]:
        st.markdown("""
**RMS Cleansing turns a raw SOV (statement of values) into the two files RMS needs - a location file (LOC) and an account file (ACC) - and records exactly how, so the same files can be made again.**

1. **Upload** the SOV exactly as received (xlsx, xlsm, xlsb or csv). The **account** (APD, DOL, Affordable Homes, Avant ...) is picked for you when the headers match its rules; otherwise choose one, or carry on and name the account later.
2. **Review** only what the app was not sure about: columns it could not place, construction / occupancy it had to guess, rows it left out.
3. Change what is wrong - a column mapping, a code, any **assumption**. It is **used at once and saved to the account at once**. There is no Save button.
4. **Check & fix** works through every error and warning with plain-English help, one-click fixes and an editable table of the affected rows.
5. **Export**. The first download freezes the account's rules as a numbered version (for example v5), and every output carries it: the LOC and ACC, the control totals, a **Rules file** (Rules_Used.json) and the review workbook with a **Rules Used** sheet.

**The golden rules**
- **Rules belong to the account.** Whatever you change - a mapping, an assumption, a code - is that account's rule from then on and applies to every SOV of the account.
- **Run decisions belong to the run**: rows you excluded, corrections you typed, warnings you accepted. They are recorded in that run's Rules file but are not carried to the next SOV.
- Anything in red must be fixed before RMS import. Amber is worth a look; if it is right, *accept* it with a note.
- To repeat a run, or to prove an old output, load the SOV and its Rules file on Upload.
""")
    with tabs[1]:
        st.markdown("""
| Page | What you do there |
|---|---|
| **1 Upload** | Drop in the SOV. Pick the sheet and header row if the app got them wrong. Choose the account or let it be detected. **Re-run from a Rules file** replays an earlier output. *Renewal?* teaches the app from last year's cleansed file. |
| **2 Review** | The **rules bar** says which rules (account and version) are in force, that changes save themselves, and what changed since the last version. **Columns** - confirm or change how SOV columns map. **Construction / Occupancy** - confirm RMS codes. **Rows** - exclude rows, remove duplicates, spread a blanket amount. **Assumptions** - every assumption, grouped; press *Apply and save* on a group and it is used at once. |
| **3 Check & fix** | **Fix issues** is the working screen. **Exposure**, **Reconciliation**, **Control totals** (locations, accounts, TIV and premium from the SOV to the final files), **All checks**, and an optional **Coordinates** geocoder. |
| **4 Export** | Choose SS/FF copies, file format and column layout. See which rules version made the files, how they were made in plain English, and the control totals. Download LOC, ACC, the Rules file, the review workbook and the zip. |
| **Rules** | One page per account: **How it works** (plain English), **Mapping**, **Assumptions**, **Codes**, **Versions** (compare, restore, download as Excel), **Details**. Import a mapping file or a Rules file. |
| **Library** | Shared reference data the app *suggests* from (column names, code lists), backups, and the export history with each output's rules version and file fingerprints. |
""")
    with tabs[2]:
        rows = [{"Account": n, "What it is": p.get("description", "")} for n, p in profiles().items()]
        esc = lambda t: str(t).replace("|", "/")
        st.markdown("""
An **account** is its **rules** - three things, all explicit:
- **Mapping** - for every SOV column, the field it feeds (or "not used").
- **Assumptions** - every setting (79 of them), grouped by what they do. Each shows its meaning and the app's default. They are stored in full, so a later change to an app default can never alter an old account.
- **Codes** - the construction, occupancy and roof code chosen for a description.

**Saved as you go.** A mapping row, a code choice or an assumption group saves to the account the moment you apply it. The account then has a *working copy* ahead of its last version: the rules bar says "version v4 - changes saved automatically" and lists what changed, and **&#9670;** marks each changed assumption.

**Versions are made for you.** The first time you download after a change, the working copy is frozen as the next version (v5). The history records what changed, who and when. You can **discard** changes (back to the last version), **restore** any of the last 25 versions, or **download** one as an Excel rules file. Experimenting costs nothing.

**Every output says which rules made it.** Each download set contains `Rules_Used.json` and the review workbook has a **Rules Used** sheet. They hold: the account and version, a fingerprint of the rules, how the account is processed in plain English, **every** assumption as used (marked where it differs from the app's default), every SOV column and where its mapping came from, the construction / occupancy code chosen for every description, your run decisions, a fingerprint of the input file and of each output file, and the control totals. The ZIP also has the same rules as an Excel mapping file.

**Replay.** On Upload, load the SOV, then the Rules file, then *Apply to this SOV*. The app uses exactly that mapping, those assumptions, those codes and those run decisions - not the account's current ones, not whatever the library has learned since. *Check it reproduces the original files* rebuilds the LOC and ACC and compares them byte for byte with the recorded fingerprints. Nothing is saved to any account. On a **renewal** SOV the same rules apply to the new data; columns the file does not know are flagged.

**A SOV with no account.** Until you name an account, your changes live in the session only (the rules bar says so). Type a name and press *Save these rules as an account* and they are kept as v1. The Rules file records everything either way.

**A Rules file is also a backup.** Import it on the Rules page to restore its account (at its version) or make a new one.

**Sharing.** Accounts are shared by everyone who uses the app (they live in the Library folder). Two people editing the same account at the same moment overwrite each other, so agree who maintains an account.

**Built-in accounts.** APD, DOL, Affordable Homes and Avant come with the rules found in your own files, tested against them. If you change one, your version replaces it; *Reset to built-in* goes back.

**What the Excel rules file looks like:** *Columns* (SOV column | Maps to), *Assumptions* (Key | Setting | **Value** | What it means - edit the Value column), *Codes*, *History*. Import it on the Rules page.
""")
        esc2 = ["| Account | What it is |", "|---|---|"] + [f"| **{esc(r['Account'])}** | {esc(r['What it is'])} |" for r in rows]
        st.markdown("\n".join(esc2))
    with tabs[3]:
        st.markdown("""
**On Check & fix, pick an issue from the list on the left.** For each one you get:

1. **What it means** and **how to fix it**, in plain English.
2. **One-click fixes** - for example *Leave these rows out*, *Renumber 1, 2, 3 within each policy*, *Fill blanks from the row above*, *Set all of these to construction 44*. They change a setting or a whole group of rows and re-run every check.
3. **An editable table of the affected rows.** Type the right value and press **Apply my changes**. Only the cells you change become corrections.
4. **Accept this warning** (amber and info only) when the data is right as it is, or **Switch the check off** for the account if it never applies (it is saved with the account's rules).

**Corrections made** lists every change with an *Undo* tick box, and *Undo all*.

**Fix many rows at once.** Under the one-click fixes, *Fix all N affected rows at once* sets, clears, trims or cuts the field on *every* affected row - not only the 300 shown in the table. It shows how many rows would change, with an example, before you apply it (for a ZIP: *Cut to a 5-digit ZIP*). Above the list, *Fix everything at once* lists every one-click fix with a tick box and applies the ticked ones together; *Accept all open warnings* accepts every warning and information item in one go (critical checks can never be accepted).
""")
    with tabs[4]:
        esc = lambda t: str(t).replace("|", "/")
        lines = ["This table is generated from the same list the app uses to run the checks, so it is always current.", "", "| ID | Severity | Check | What it means | How to fix | One-click fixes |", "|---|---|---|---|---|---|"]
        for cid, v in CHECKS.items():
            lines.append(f"| {cid} | {v[0]} | **{esc(v[1])}** | {esc(v[2])} | {esc(v[3])} | {esc('; '.join(a['label'] for a in v[5]) or '-')} |")
        st.markdown("\n".join(lines))
    with tabs[5]:
        esc = lambda t: str(t).replace("|", "/")
        lines = ["Every assumption, grouped as in the editor. Each account stores all of them.", ""]
        for gid, gtitle, gdesc in RULE_GROUPS:
            lines += [f"**{gtitle}** - {gdesc}", "", "| Setting | What it does | App default |", "|---|---|---|"]
            for k in GROUP_KEYS[gid]:
                lab, hlp = SETTING_INFO[k]
                lines.append(f"| {esc(lab)} | {esc(hlp)} | {esc(fmt_value(DEFAULTS[k]))} |")
            lines.append("")
        st.markdown("\n".join(lines))
    with tabs[6]:
        store_note = ("This folder is permanent." if ss.lib.persistent else
                      "**This folder is temporary** - ask IT for a permanent folder and set it as STORE_DIR, and keep each output's Rules file (and the Excel rules file from the Rules page) meanwhile.")
        st.markdown(f"""
**Where is my work saved?** Mappings, assumptions and codes are saved to the account in the Library file in `{ss.lib.dir}` the moment you apply them. {store_note}
Your SOV, corrections and accepted warnings are only in this browser session; they are written into the Rules file and the review workbook when you download. Download the Rules file to keep them.

**I changed an assumption by mistake.** The rules bar shows *What changed since v4* with *Discard these changes*. Or open Rules > Versions and restore any earlier version.

**How do I know which rules made a file?** The ZIP has `Rules_Used.json`; the workbook has a *Rules Used* sheet; the Library history lists the version and file fingerprints of every export. The version number is in the top bar too (a * means unsaved-to-a-version changes).

**Can I get the same files again later?** Yes: load the same SOV and the Rules file on Upload, press *Apply to this SOV*, then *Check it reproduces the original files*. It does not depend on what the account or library holds now. If the app version has changed, the check tells you whether the logic differences matter.

**Why did the app leave a row out?** Rows with a value but no address or policy number are treated as totals and left out so the TIV is not double counted. Review shows them with a *Put it back* button.

**The mapping is wrong for a column.** Change it in Review > Columns (or Rules > Mapping). It is saved at once.

**A code is wrong.** Change it in Review > Construction (or Occupancy). It is saved to the account at once.

**A new SOV from a known account has a new column.** It is flagged on Review. Map it (or leave it); when you export, every column used is recorded in the account.

**What are the control totals?** Four figures - locations, accounts, TIV and premium - at three stages: the SOV as received, the cleansed data, and the final LOC and ACC files (re-read from the files themselves). The cleansed figures must equal the final figures exactly; any difference from the SOV must be explained by rows left out or the account's assumptions. They are on Check & fix and Export, the first sheet of the review workbook, Control_Totals.csv in the ZIP and the export history.

**Can I upload an Excel binary workbook?** Yes - .xlsb works like .xlsx.

**The workbook is large / slow.** The review workbook holds every row of the final LOC and ACC, so an APD-size LOC (160,000 rows) gives a workbook of about 50-70 MB that takes 20-30 seconds to build. Untick *Include the final LOC and ACC in the review workbook* on Export for a small one; the ZIP always has the full files.

**How do I delete rows automatically (row rules)?** Open Review > Assumptions > *Row rules*. A rule says: *where [field] [test] [value], delete the row* - or *set the field to* a value. Pick a common one from *Add a common rule*, or write your own in the table. Rules run first, in the order listed, and are saved with the account. *Policy suffix* is the text after the second hyphen of the policy number (PD5 in CIC1006608-00-PD5). The rows removed, their Excel row numbers and why the totals differ from the SOV are shown in the reconciliation, the control totals, the review workbook and the Rules file. A rule that cannot run (for example its field is not mapped) is skipped and says so.

**Avant: how are non-PD policies removed?** The built-in Avant account has the row rule *Remove non-PD policies*: any row whose policy suffix does not start with PD is deleted (CIC1006608-00-PD5 and CIC1003197-04-PD1-NY stay; -NT, -EX, -MI and policies with no suffix go). If you saved Avant before 2.7.0 the Rules page offers the new built-in rules with one button, and changes nothing until you press it.

**ZIP codes: 77521-2291 should be 77521.** The assumption *ZIP codes cut to 5 digits* does this for US ZIP codes (it also reads 775212291, 77521 2291 and a stray 77521-, and pads 2108 to 02108). It is on by default and on for Avant. If the ZIP check (Q14) still flags rows, the ZIP holds something the rule cannot read: use *Fix all affected rows at once* on that issue (for example *Cut to a 5-digit ZIP*).

**Negative premium (check Q27).** A negative premium is usually a cancellation. Press *Set negative premiums to 0* or *Delete rows with a negative premium*: the choice is saved as a row rule with the account, applied every time, and the control totals explain the difference from the SOV.

**Currency.** Map a SOV column to the field *Currency* (headers such as Currency or CCY are found automatically). Codes, symbols and names ($, GBP, Pounds, EUR) are understood. It fills every currency column of the LOC and the ACC; rows with no currency use the account's *Currency when the SOV has none*. Values are not converted. The Working sheet and the control totals show the currency, and check Q38 flags one it cannot read.

**How do I accept a warning?** Press *Accept this warning* at the top of the issue (type a note beside it if you like). It is recorded and the next issue opens.

**How do I get UK dates (dd/mm/yyyy) in the files?** Review > Assumptions > *Dates* > set **Date format in the files** to *dd/mm/yyyy (UK)*, or press *Write UK dates*. The group shows a live example from your SOV (2026-01-09 becomes 09/01/2026). The DOL account does this by default. The other setting, *Read SOV text dates day first*, is only about dates typed as text in the SOV (03/04/2026); it never changes the files. Real Excel dates are never ambiguous.

**The app opened the wrong sheet (a Cover Page).** It now picks the data sheet by measuring each sheet and ignoring sheets called Cover, Notes, Readme, Summary and the like. You can still choose the sheet by hand on Upload.

**How do I clean names and addresses (letters, numbers and spaces only, no commas, a maximum length)?** Open Review > Assumptions > *Text cleaning*. There is one rule per field - location name, street address, city, county, account / insured name. Each rule says which *characters* stay, which *words* to remove (Suite, Unit, Floor, Building ...), whether accents go, a *maximum length* (cut at a whole word, or at the exact length) and the *case*. Pick a common one from *Add a common cleaning rule* (for example *Letters, numbers and spaces only*) or edit the table. It is saved with the account. A field with a text rule uses it instead of the *Address text* setting. What changed (how many values, and which step) is shown on Review, in the Data Assumptions sheet and in the Rules file.

**What exactly does 'Letters, numbers and spaces only' do?** Accents become plain letters (Café Müller becomes Cafe Muller); hyphens become spaces (Smith-Jones becomes Smith Jones); apostrophes and full stops are dropped (O'Brien becomes OBrien, Co. becomes Co); & becomes *and*; a comma inside a number is deleted (1,200 Main St becomes 1200 Main St) and any other comma becomes a space (so St,Apt does not glue); tabs, line breaks and non-breaking spaces become one space, and extra spaces are trimmed. *Letters, numbers, spaces and hyphens* is the same but keeps hyphens.

**Are policy numbers cleaned too?** Never. The policy number, the location number and anything built from them (a location name that is the policy number, the VIN fallback policy + number, an account name that falls back to the policy number) are left exactly as they are. Only the SOV's own name and address text is cleaned.

**What about PO Box addresses?** They are kept as they are. Check Q15 flags them so you can replace them with the physical address if you have it.

**What does 'cut at a whole word' mean?** A name longer than the maximum is shortened to the last whole word that fits (Mike Stepchinski LLC Texas Diesel Performance and Automotive Service LLC at 58 becomes Mike Stepchinski LLC Texas Diesel Performance and). Choose *At the exact length* for the Excel tool's behaviour (it cut with Left$, even in the middle of a word).

**What does the Excel tool do that the app does not?** The app's *As the Excel tool* option removes the same 30 special characters, the same accents and the Suite / Unit / Floor / Building words. Differences, on purpose: PO Box is kept (the Excel tool removed the words and left the number); tabs, line breaks and non-breaking spaces become spaces instead of being glued or kept; upper-case accents (Ñ) are handled; German letters become the plain letter (Müller becomes Muller, not Mueller); the curly apostrophe (Gary's) is removed like the straight one; Bldg is removed (the Excel tool's pattern misspelt it).

**How do I add columns to a field (for example four premium columns)?** Review > Columns > *Fields fed by more than one column*. Pick the field, pick the SOV columns, press *Add these columns to the field*. Premium, building, contents and BI values are added together; for text fields the first column with a value is used. The panel shows each field with its columns and, for numbers, the total, so you can check it against the SOV. It is saved to the account. A column can feed one field, so adding it moves it from the field it was on.

**Affordable Homes: which raw columns are used?** Building = build1 + openlot1, contents = bpp1 + inlmar1, BI = businc1, premium = buildprem1 + bppprem1 + olotprem1 + bincprem1, stated TIV (a check) = section1, deductible = ded1 (the deductible column is ignored), and a % in wind1 is the windstorm and tornado deductible. This is the same as the 202606 workbook. If you saved Affordable Homes earlier, the Rules page offers these with one button.

**What does the geocoder do?** It is optional - RMS geocodes addresses itself on import. It is untested against your RMS tenant; use *Test one address* first.

**Something looks wrong.** Check the version below, then tell the app owner the version, the SOV and the Rules file.
""")
    with tabs[7]:
        st.markdown(f"**Current version: {APP_VERSION}** ({APP_DATE}) &nbsp;·&nbsp; build `{BUILD}`")
        for v, d, items in CHANGELOG:
            st.markdown(f"**{v}** - {d}")
            st.markdown("\n".join(f"- {i}" for i in items))
        st.download_button("Download CHANGELOG.md", changelog_markdown().encode("utf-8"), "CHANGELOG.md", "text/markdown")
        c = ss.lib.counts()
        st.markdown(f'<p class="note">Library: {ss.lib.file} &nbsp;·&nbsp; {len(profiles())} accounts, {c["col_map"]:,} column mappings, {c["con"]:,} construction and {c["occ"]:,} occupancy descriptions, {c["history"]:,} exports logged.</p>', unsafe_allow_html=True)

    with tabs[8]:
        st.markdown("""
**AmTrust EDW** turns the quarterly EDW rollup (the *CPP Rollup* CSV) into the RMS LOC and ACC files, and shows the same file as an exposure dashboard. It is separate from the SOV flow. Six steps, in this order or any order:
1. **Load & transform.** Drop in the rollup CSV, check the quarter used in the file names, press *Transform* (about 30 seconds). Lookups must be loaded first (step 3, once).
2. **Dashboard.** Needs no lookups. Pick a *view*: **Map** (3D hexagons, heat map, or every location as a point), **Exposure profile** (year built, stories, floor area, roof age, location size, construction, occupancy, deductible), **Portfolio mix** (profit centre x product, term, company, state, region), **Perils & terms**, **Pipeline** (written and renewal months), **Concentrations** (largest policies, locations, ZIPs), **Explorer** (any field by any other) and **Data** (download the filtered rows and every table). Filters at the top apply to every view; charts can be split by profit centre, product, new / renewal or region.
3. **Lookups.** Load `loc_file_lookups.xlsx` and `acc_file_lookups.xlsx` once. They are kept in the store and used until you replace them.
4. **Review & fix.** For every problem you can: **skip** the check (mark it as looked at, rows stay in the files); for an occupancy with no code **give a code**, **skip** (codes left blank) or **delete its locations**; **delete rows** - ticked ones, all rows of a check, the duplicates except the first or the largest, or by rule (a policy, a state, a product, rows with no value); and **restore** anything deleted. Tick *also delete the other locations of the same policy* to take whole policies. Deleting changes only the run - never your EDW file - and the reconciliation lists the rows and the TIV left out.
5. **Reconcile.** Locations, policies, TIV by peril, policy lines by peril, the storm-surge (_SS) and fire-following (_FF) copies, premium and integrity, each worked out from the EDW rows themselves.
6. **Export.** *Prepare the RMS files*, then download the LOC, the ACC, the ZIP package, the reconciliation workbook and (on request) the quarterly QA workbook.
**New or renewal.** The rollup has no flag. The last two digits of the policy number are the term: 00 is new business, 01 and above are renewals (51,723 of the 141,673 July 2026 locations end in 00). Check this matches how you define new business.
**What the files contain.** Tab-delimited `LOC_EDW_<quarter>.txt` and `ACC_EDW_<quarter>.txt`. **YEARBUILT is a date (01/01/yyyy)**, not a four-digit year; where the EDW has no usable year it is left blank, as the script does (or 31/12/9999 if you prefer). Dates are yyyy-mm-dd as the script writes them, or dd/mm/yyyy or mm/dd/yyyy.
**Why might the export be blocked?** An occupancy description with no code that you have neither given a code, skipped nor deleted. You can still export with those left blank by ticking the box on Export.
**Premium.** Each peril line of a policy carries the whole policy premium, as in the script. Added up across the ACC it is several times the EDW premium (about 3.5 times on the July 2026 rollup); Reconcile shows both figures.
**The map is blank.** The map tiles come from a public tile service. If your network blocks it, choose *None* as the basemap - the hexagons, heat and points still draw.
**Lookups on the network drive.** Posit Connect cannot see the drive. After you add occupancy codes in the app, download the merged `loc_file_lookups.xlsx` on the Lookups step and put it back on the drive so Excel stays the master.
""")


# ---- Library ----------------------------------------------------------------------------------------------------------
def page_library():
    ss = st.session_state
    lib = ss.lib
    st.markdown("##### Library")
    show_flash()
    cnt = lib.counts()
    kpis([("Accounts", f"{len(lib.profiles()):,}", f"{len(lib.d['profiles'])} saved by you", ""), ("Column mappings", f"{cnt['col_map']:,}", "shared by every account", ""),
          ("Construction", f"{cnt['con']:,}", "descriptions", ""), ("Occupancy", f"{cnt['occ']:,}", "descriptions", ""), ("Roof and other", f"{cnt['sec']:,}", "codes", ""),
          ("Exports logged", f"{cnt['history']:,}", "history", "")])
    banner(f"Stored in <b>{lib.file}</b>. " + ("" if lib.persistent else f"<b>Warning:</b> {lib.note} Use Backup below after each session."), "info" if lib.persistent else "bad")
    c1, c2 = st.columns(2, gap="large")
    with c1:
        st.markdown("**Bring in your existing Repository workbook**")
        up = st.file_uploader("Repository .xlsx / .xlsm", type=["xlsx", "xlsm"], key="repo_up", label_visibility="collapsed")
        if up is not None and st.button("Merge into library", type="primary"):
            try:
                out = lib.import_repository(up.getvalue())
                flash("Merged: " + ", ".join(f"{v} {k}" for k, v in out.items()))
            except Exception as e:
                flash(f"Could not read that workbook: {e}", "warn")
            st.rerun()
        st.download_button("Export library as Repository workbook", lib.export_repository(), "Repository_export.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    with c2:
        st.markdown("**Backup and restore** (includes every account)")
        st.download_button("Download backup (.json)", lib.backup_bytes(), f"rms_library_{dt.date.today():%Y%m%d}.json", "application/json")
        rb = st.file_uploader("Restore from backup", type=["json"], key="restore_up", label_visibility="collapsed")
        if rb is not None and st.button("Restore this backup"):
            ok = lib.restore(rb.getvalue())
            flash("Library restored." if ok else "That file is not a library backup.", "ok" if ok else "warn")
            st.rerun()
    tabs = st.tabs(["History", "Column mappings", "Construction", "Occupancy", "Roof and other"])
    with tabs[0]:
        h = lib.history()
        if not h:
            st.markdown('<p class="note">No exports yet. Each download on the Export page is recorded here with the account, the app version and the totals.</p>', unsafe_allow_html=True)
        else:
            d = pd.DataFrame([{"When": e["on"], "By": e["by"], "Account": e.get("name", ""), "Period": e.get("period", ""), "Account": e.get("profile", ""),
                               "Rules": (f"v{e['profile_version']}" if e.get("profile_version") else ""), "Rules fingerprint": e.get("rules_hash", ""),
                               "Locations": e.get("locations"), "Policies": e.get("policies"), "TIV": e.get("tiv"), "Premium": e.get("premium"),
                               "Control totals": {True: "Agree", False: "DO NOT AGREE"}.get(e.get("control_ok"), ""), "Must fix": e.get("fails"), "Open warnings": e.get("warns"),
                               "Corrections": e.get("corrections"), "LOC sha256": (e.get("loc_sha256") or "")[:12], "Files": e.get("files"), "App": e.get("app")} for e in h])
            show_df(d.style.format({"TIV": "{:,.0f}", "Premium": "{:,.0f}", "Locations": "{:,.0f}", "Policies": "{:,.0f}"}, na_rep=""))
            st.download_button("Download history (CSV)", csv_bytes(d), "export_history.csv", "text/csv")
    with tabs[1]:
        q = st.text_input("Search", key="q_cols")
        rows = [{"SOV header": e["o"], "Maps to": FIELD_BY_KEY[e["f"]][1] if e["f"] in FIELD_BY_KEY else "- not used -", "By": e["by"], "On": e["on"]} for e in lib.d["col_map"].values()]
        d = pd.DataFrame(rows, columns=["SOV header", "Maps to", "By", "On"])
        show_df(d[d["SOV header"].str.contains(q, case=False, na=False)] if q else d)
    for tab, kind in ((tabs[2], "con"), (tabs[3], "occ")):
        with tab:
            q = st.text_input("Search", key=f"q_{kind}")
            d = pd.DataFrame([{"Description": e["d"], "Code": e["c"], "By": e["by"], "On": e["on"]} for e in lib.d[kind].values()], columns=["Description", "Code", "By", "On"])
            show_df(d[d["Description"].str.contains(q, case=False, na=False)] if q else d)
    with tabs[4]:
        q = st.text_input("Search", key="q_sec")
        d = pd.DataFrame([{"Field": e["m"], "Description": e["d"], "Code": e["c"], "By": e["by"], "On": e["on"]} for e in lib.d["sec"].values()], columns=["Field", "Description", "Code", "By", "On"])
        show_df(d[d["Description"].str.contains(q, case=False, na=False)] if q else d)
    with st.expander("Reset"):
        st.markdown('<p class="note">This resets the shared library (mappings and codes) to the Repository seed. Your accounts are kept.</p>', unsafe_allow_html=True)
        if st.checkbox("I want to reset the library back to the repository seed") and st.button("Reset library"):
            keep = {"profiles": lib.d["profiles"], "history": lib.d["history"], "prefs": lib.d["prefs"]}
            lib.d = lib._fresh()
            lib.d.update(keep)
            lib.save(merge=False)
            flash("Library reset. Accounts were kept.")
            st.rerun()


# ---- AmTrust EDW rollup -> RMS LOC and ACC, and the exposure dashboard ---------------------------------------------------------
#   Engines: edw_transform.py (the EDW_Data_Cleansing.py rules, checked against the script byte for byte) and edw_dashboard.py (the dashboard maths).
#   Steps: Load & transform -> Dashboard -> Lookups -> Review & fix -> Reconcile -> Export.
#   Review & fix can skip a check, give / skip an occupancy code, or delete rows (one by one, by check, by rule); deleted rows are left out of the files AND the reconciliation says so.
EDW_LOC_LK, EDW_ACC_LK = "loc_file_lookups.xlsx", "acc_file_lookups.xlsx"
_fragment = getattr(st, "fragment", None) or (lambda f: f)
OCC_ACTIONS = ["Give a code", "Skip - leave blank", "Delete these locations"]


# ---- stored lookups ---------------------------------------------------------------------------------------------------
def _edw_dir() -> Path:
    p = st.session_state.lib.dir / "edw_lookups"
    p.mkdir(parents=True, exist_ok=True)
    return p


def _edw_overlay() -> list:
    f = _edw_dir() / "occupancy_additions.json"
    try:
        return json.loads(f.read_text(encoding="utf-8")) if f.exists() else []
    except Exception:
        return []


def _edw_save_overlay(items: list):
    f = _edw_dir() / "occupancy_additions.json"
    tmp = f.with_suffix(".tmp")
    tmp.write_text(json.dumps(items, ensure_ascii=False, indent=1), encoding="utf-8")
    os.replace(tmp, f)


def _edw_lookups():
    """-> (lookups, error text). Cached on the fingerprint of both workbooks and the occupancy codes added in the app."""
    ss = st.session_state
    fl, fa = _edw_dir() / EDW_LOC_LK, _edw_dir() / EDW_ACC_LK
    if not (fl.exists() and fa.exists()):
        return None, "Load the two lookup workbooks on the Lookups tab first."
    lb, ab, ov = fl.read_bytes(), fa.read_bytes(), _edw_overlay()
    key = (_sha(lb), _sha(ab), json.dumps(ov, sort_keys=True))
    c = ss.get("edw_lk_cache")
    if c and c[0] == key:
        return c[1], None
    try:
        lk = edw_mod.load_lookups(lb, ab, ov)
    except edw_mod.EdwError as e:
        return None, str(e)
    except Exception as e:
        return None, f"Could not read the lookup workbooks: {e}"
    ss["edw_lk_cache"] = (key, lk)
    return lk, None


# ---- the file, the deleted rows, the run ----------------------------------------------------------------------------------
def _edw_quarter_from_name(name: str) -> str:
    """20261001 AmTrust Property ... -> '2026 09' (the quarter that ended the day before the rollup date, as the script's rollup_quarter)."""
    m = re.match(r"\s*(\d{4})(\d{2})(\d{2})", name or "")
    if not m:
        return ""
    try:
        d = dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3))) - dt.timedelta(days=1)
    except ValueError:
        return ""
    return f"{d.year} {d.month:02d}"


def _edw_load_file(up):
    ss = st.session_state
    data = up.getvalue()
    sig = _sha(data)
    if ss.get("edw_sig") == sig:
        return
    try:
        raw = pd.read_csv(io.BytesIO(data), encoding="utf-8-sig")
    except Exception as e:
        flash(f"Could not read that file as a CSV: {e}", "warn")
        return
    miss = [c for c in edw_mod.REQUIRED_EDW_COLUMNS if c not in raw.columns]
    ss.update(edw_raw=raw, edw_name=up.name, edw_sig=sig, edw_res=None, edw_res_key=None, edw_export={}, edw_missing=miss, edw_quarter=_edw_quarter_from_name(up.name),
              edw_excl={}, edw_skip_occ=set(), edw_skip_chk=set(), edw_dash_cache=None)
    for k in [k for k in ss.keys() if str(k).startswith("dsh_")]:
        ss.pop(k, None)
    if miss:
        flash("That file is missing EDW column(s): " + ", ".join(miss) + ". Is it the CPP Rollup export?", "warn")
    else:
        flash(f"Loaded {up.name}: {len(raw):,} rows, {raw['PolicyNumber'].nunique():,} policies.")
    st.rerun()


def _edw_excl() -> dict:
    ss = st.session_state
    if not isinstance(ss.get("edw_excl"), dict):
        ss["edw_excl"] = {}
    return ss["edw_excl"]


def _edw_raw_used() -> pd.DataFrame:
    """The rows that go into the transformation: the file minus the rows deleted on Review & fix. The original index is kept (it is the file row number - 2)."""
    raw, ex = st.session_state.edw_raw, _edw_excl()
    return raw.drop(index=list(ex)) if ex else raw


def _edw_delete_rows(idx, reason: str, whole_policy: bool = False) -> int:
    """Delete rows (by raw index) from the run. With whole_policy every other location of the same policies goes too. Returns how many rows were newly deleted."""
    raw, ex = st.session_state.edw_raw, _edw_excl()
    idx = [int(i) for i in idx]
    add = {i: reason for i in idx}
    if whole_policy and idx:
        pols = set(raw.loc[idx, "PolicyNumber"])
        for i in raw.index[raw["PolicyNumber"].isin(pols)]:
            add.setdefault(int(i), reason + " (same policy)")
    n0 = len(ex)
    for k, v in add.items():
        ex.setdefault(k, v)
    return len(ex) - n0


def _edw_run_key() -> str:
    ss = st.session_state
    return hashlib.md5(json.dumps([ss.get("edw_sig"), ss.get("edw_lk_cache", [None])[0], sorted(_edw_excl())], default=str).encode()).hexdigest()


def _edw_run():
    """Run the transformation now (about 30 seconds for a quarter's rollup)."""
    ss = st.session_state
    lk, err = _edw_lookups()
    if err:
        flash(err, "warn")
        return
    bar = st.progress(0.0, text="Starting...")
    try:
        res = edw_mod.transform_edw(_edw_raw_used(), lk, {"quarter": ss.get("edw_quarter", "")}, progress=lambda m, f=None: bar.progress(min(float(f or 0), 1.0), text=m))
    except edw_mod.EdwError as e:
        bar.empty()
        flash(str(e), "warn")
        return
    bar.empty()
    ss.edw_res, ss.edw_res_key, ss.edw_export = res, _edw_run_key(), {}
    ex = _edw_excl()
    flash(f"Transformed {res['rows']:,} locations in {res['policies']:,} policies into {len(res['loc']):,} LOC and {len(res['acc']):,} ACC rows." + (f" {len(ex):,} row(s) left out." if ex else ""))


def _edw_blocked(res) -> bool:
    """Unmapped occupancies that have not been given a code and have not been skipped."""
    sk = st.session_state.get("edw_skip_occ", set())
    uo = res["unmapped_occ"]
    return bool(len(uo)) and any(str(d) not in sk for d in uo.iloc[:, 0])


def _edw_counts(res) -> dict:
    """Checks that still need attention (skipped ones and skipped occupancies do not count)."""
    ss = st.session_state
    ck = res["checks"]
    skip = set(ss.get("edw_skip_chk", set()))
    if len(res["unmapped_occ"]) and not _edw_blocked(res):
        skip.add("E05")
    live = ck[~ck["ID"].isin(skip)]
    return {"fails": int((live["Status"] == "FAIL").sum()), "warns": int((live["Status"] == "WARN").sum()), "skipped": int((ck["ID"].isin(skip) & (ck["Status"] != "PASS")).sum()),
            "recon": int((res["recon"]["Status"] == "CHECK").sum()), "blocked": _edw_blocked(res)}


def _edw_stale() -> bool:
    ss = st.session_state
    return ss.get("edw_res") is not None and ss.get("edw_res_key") != _edw_run_key()


def _edw_fmt_recon(rec: pd.DataFrame) -> pd.DataFrame:
    d = rec.copy()
    for c in ("EDW", "RMS files", "Difference"):
        d[c] = [(f"{v:,.2f}" if f == "num2" else f"{v:,.0f}") for v, f in zip(d[c], d["fmt"])]
    return d.drop(columns="fmt")


def _edw_suggest(desc: str, lk: dict):
    """A starting point for an unmapped occupancy: the ATC code the SOV engine would pick, and the AIR code the lookup already pairs with that ATC code."""
    try:
        code, src, conf = CodeBook("occ", st.session_state.lib, {}, "0").resolve(desc)
        if conf < 75 or not str(code).isdigit() or str(code) == "0":
            return None, None, conf
        occ = lk["loc_usertxt2"]
        same = occ.loc[occ["OCCTYPE"] == int(code), "AIROccupancyCode"].dropna()
        return int(code), (int(same.mode().iloc[0]) if len(same) else None), conf
    except Exception:
        return None, None, 0


def _edw_merged_lookup_bytes() -> bytes:
    """The stored loc_file_lookups.xlsx with the occupancy codes added in the app appended to loc_usertxt2 - to keep Excel as the master copy."""
    from openpyxl import load_workbook
    wb = load_workbook(io.BytesIO((_edw_dir() / EDW_LOC_LK).read_bytes()))
    ws = wb["loc_usertxt2"]
    have = {str(r[0].value) for r in ws.iter_rows(min_row=2, max_col=1) if r[0].value is not None}
    for o in _edw_overlay():
        if str(o["PropertyClassCodeDescription"]) not in have:
            ws.append([o["PropertyClassCodeDescription"], o.get("OCCSCHEME") or "ATC", o.get("OCCTYPE"), o.get("AIROccupancyCode")])
    bio = io.BytesIO()
    wb.save(bio)
    return bio.getvalue()


def _edw_tiv(raw: pd.DataFrame) -> pd.Series:
    n = lambda c: pd.to_numeric(raw[c], errors="coerce").fillna(0)  # noqa: E731
    return n("BuildingAndIBLimit") + n("ContentsAndIBLimit") + n("OtherCoverageLimit") + n("BusinessIncomeExposure")


# ---- tab 1: load ------------------------------------------------------------------------------------------------------------
def _edw_tab_load():
    ss = st.session_state
    lk, err = _edw_lookups()
    c1, c2 = st.columns([3, 2], gap="large")
    with c1:
        st.markdown("**The quarterly EDW rollup** (the *AmTrust Property Limit Profile - CPP Rollup* CSV)")
        up = st.file_uploader("EDW rollup CSV", type=["csv"], key="edw_up", label_visibility="collapsed")
        if up is not None:
            _edw_load_file(up)
        raw = ss.get("edw_raw")
        if raw is not None and not ss.get("edw_missing"):
            tiv = float(_edw_tiv(raw).sum())
            kpis([("Locations", f"{len(raw):,}", ss.edw_name[:34], ""), ("Policies", f"{raw['PolicyNumber'].nunique():,}", "unique policy numbers", ""),
                  ("TIV", money(tiv), "before any peril rules", ""), ("Premium", money(float(raw['PropertyPremium'].sum())), "sum of the rows", "")])
            st.markdown('<p class="note">Open the <b>Dashboard</b> step for the exposure picture of this file - it needs no lookups.</p>', unsafe_allow_html=True)
        if err:
            banner(err, "warn" if "Load the two" in err else "bad")
    with c2:
        st.markdown("**File settings**")
        ss.setdefault("edw_quarter", "")
        st.text_input("Quarter for the file names", key="edw_quarter", help="LOC_EDW_<quarter>.txt and ACC_EDW_<quarter>.txt, as the script names them. Taken from the rollup date (20261001 gives 2026 09).")
        st.selectbox("File format", list(edw_mod.FILE_FORMATS), key="edw_filefmt", format_func=lambda x: edw_mod.FILE_FORMATS[x],
                     help="The LOC, ACC and summary files. RMS imports either; the script writes tab-delimited .txt.")
        st.selectbox("Dates in the files", list(edw_mod.DATE_FORMATS), key="edw_datefmt", format_func=lambda x: edw_mod.DATE_FORMATS[x],
                     help="INCEPTDATE, EXPIREDATE and YEARBUILT are all dates. The script writes yyyy-mm-dd.")
        st.selectbox("Unknown year built", list(edw_mod.UNKNOWN_YEAR_CHOICES), key="edw_unkyear", format_func=lambda x: edw_mod.UNKNOWN_YEAR_CHOICES[x],
                     help="YEARBUILT is always a date (01/01/yyyy). Where the EDW has no usable year the script leaves it blank.")
    ready = ss.get("edw_raw") is not None and not ss.get("edw_missing") and lk is not None
    stale = _edw_stale()
    ex = _edw_excl()
    if stale:
        banner("The EDW file, the lookups or the deleted rows have changed since the last run. Run the transformation again.", "warn")
    if ex:
        st.markdown(f'<p class="note"><b>{len(ex):,} row(s) are deleted</b> on Review &amp; fix and will be left out of the files.</p>', unsafe_allow_html=True)
    if st.button("Transform to RMS LOC and ACC", type="primary", disabled=not ready, key="edw_go", **STRETCH):
        _edw_run()
        st.rerun()
    res = ss.get("edw_res")
    if res is not None:
        k = _edw_counts(res)
        kpis([("LOC rows", f"{len(res['loc']):,}", f"{res['rows']:,} locations + SS / FF copies", ""), ("ACC rows", f"{len(res['acc']):,}", f"{res['policies']:,} policies", ""),
              ("Must fix", f"{k['fails']}", "critical checks failing", "bad" if k["fails"] else "good"), ("Worth a look", f"{k['warns']}", "warnings", "warn" if k["warns"] else "good"),
              ("Reconciliation", "Agrees" if not k["recon"] else f"{k['recon']} to check", "EDW vs the RMS files", "good" if not k["recon"] else "warn")])
        if k["blocked"]:
            banner(f"<b>Occupancy descriptions have no code.</b> On Review &amp; fix give them a code, skip them or delete their locations - the export stays blocked until then.", "bad")
        elif k["fails"]:
            banner(f"<b>{k['fails']} critical check(s) failing.</b> Look at them on Review &amp; fix - fix, delete the rows, or skip the check once you have looked.", "bad")
        else:
            banner("<b>Transformed.</b> No critical checks left to fix. Review the warnings and the reconciliation, then export.", "good")
        with st.expander("What the transformation did (rule for rule as EDW_Data_Cleansing.py, with these changes)"):
            st.markdown("\n".join(f"- {c}" for c in edw_mod.CHANGES))
            st.markdown('<p class="note">YEARBUILT is a date (01/01/yyyy) as in the script, not a four-digit year. On the July 2026 rollup, with nothing deleted, the LOC and ACC files are byte-for-byte identical to the script\'s own output.</p>', unsafe_allow_html=True)


# ---- tab 3: lookups ---------------------------------------------------------------------------------------------------------
def _edw_tab_lookups():
    ss = st.session_state
    lib = ss.lib
    if not lib.persistent:
        banner(f"<b>Warning:</b> {lib.note} The lookups below would be lost on a restart. Set STORE_DIR to a permanent folder.", "bad")
    st.markdown('<p class="note">The script read these two workbooks from the network drive. Posit Connect cannot see that drive, so load them here once. They are kept in the app\'s store and used for every run until you replace them. '
                'Keep Excel as the master: after changing codes in the app, download the merged workbook below and put it back on the drive.</p>', unsafe_allow_html=True)
    lk, err = _edw_lookups()
    c1, c2 = st.columns(2, gap="large")
    for col, kind, fname, title in ((c1, "loc", EDW_LOC_LK, "Location lookups"), (c2, "acc", EDW_ACC_LK, "Account lookups")):
        with col:
            f = _edw_dir() / fname
            st.markdown(f"**{title}** - `{fname}`")
            if f.exists():
                st.markdown(f"Stored · {len(f.read_bytes()) / 1e3:,.0f} KB · saved {dt.datetime.fromtimestamp(f.stat().st_mtime):%d %b %Y %H:%M} · fingerprint `{_sha(f.read_bytes())[:10]}`")
            else:
                st.markdown("*Not loaded yet.*")
            up = st.file_uploader(f"Replace {fname}", type=["xlsx"], key=f"edw_lkup_{kind}", label_visibility="collapsed")
            if up is not None and st.button(f"Save {fname}", key=f"edw_lksave_{kind}", type="primary"):
                data = up.getvalue()
                tmp = (_edw_dir() / (fname + ".tmp"))
                tmp.write_bytes(data)
                try:                                                        # never store a workbook the engine cannot use
                    other = (_edw_dir() / (EDW_ACC_LK if kind == "loc" else EDW_LOC_LK))
                    if other.exists():
                        edw_mod.load_lookups(data if kind == "loc" else other.read_bytes(), other.read_bytes() if kind == "loc" else data)
                    else:
                        for sheet, need in edw_mod.LOOKUP_SHEETS[kind].items():
                            d_ = edw_mod._read_sheet(data, sheet)
                            if [c for c in need if c not in d_.columns]:
                                raise edw_mod.EdwError(f"Sheet '{sheet}' is missing column(s).")
                except Exception as e:
                    tmp.unlink(missing_ok=True)
                    flash(f"Not saved - {e}", "warn")
                else:
                    os.replace(tmp, _edw_dir() / fname)
                    ss.pop("edw_lk_cache", None)
                    flash(f"Saved {fname}. Run the transformation again.")
                st.rerun()
    if err and "Load the two" not in err:
        banner(err, "bad")
    if lk:
        cnt = lk["_counts"]
        kpis([("Product types", f"{cnt['loc_userdef2']:,}", "USERID2", ""), ("Construction", f"{cnt['loc_usertxt1']:,}", "BLDGCLASS", ""), ("Occupancy", f"{cnt['loc_usertxt2']:,}", "OCCTYPE", ""),
              ("Profit centres", f"{cnt['acc_userdef1']:,}", "USERDEF1", ""), ("Companies", f"{cnt['acc_usertxt2']:,}", "USERTXT2", "")])
        for n_ in lk["_notes"]:
            st.markdown(f"- {n_}")
    ov = _edw_overlay()
    st.markdown(f"**Occupancy codes added in the app**  ·  {len(ov)}")
    if ov:
        df = pd.DataFrame(ov)
        show_df(df)
        rm = st.multiselect("Remove", df["PropertyClassCodeDescription"].tolist(), key="edw_ov_rm", label_visibility="collapsed", placeholder="Choose any to remove")
        b1, b2 = st.columns(2)
        if b1.button("Remove the chosen codes", key="edw_ov_rmgo", disabled=not rm):
            _edw_save_overlay([o for o in ov if o["PropertyClassCodeDescription"] not in rm])
            ss.pop("edw_lk_cache", None)
            flash(f"Removed {len(rm)} code(s). Run the transformation again.")
            st.rerun()
        if (_edw_dir() / EDW_LOC_LK).exists():
            b2.download_button("Download loc_file_lookups.xlsx with these added", _edw_merged_lookup_bytes(), "loc_file_lookups_merged.xlsx",
                               "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary")
    else:
        st.markdown('<p class="note">None. When an EDW file has an occupancy that is not in the lookup, you give it a code on Review &amp; fix and it appears here.</p>', unsafe_allow_html=True)


# ---- tab 4: review & fix ----------------------------------------------------------------------------------------------------
_RULE_OPS = ["equals", "is one of (comma separated)", "contains", "starts with", "is blank", "is 0", "is at most", "is at least"]
_RULE_FIELDS = ["PolicyNumber", "InsuredName", "ProductType", "ProfitCenterDistribution", "CompanyName", "LOB", "ProgramName", "UwOfc", "RiskState", "RiskCity", "RiskZip",
                "ConstructionDescription", "PropertyClassCodeDescription", "YearBuilt", "NumberOfStories", "BuildingArea", "PolicyEffDate", "PolicyExpDate", "PropertyPremium",
                "Location TIV (the four values added)"]


def _edw_rule_mask(raw: pd.DataFrame, field: str, op: str, val: str) -> pd.Series:
    col = _edw_tiv(raw) if field.startswith("Location TIV") else raw[field]
    if pd.api.types.is_float_dtype(col):
        s = col.round().astype("Int64").astype(str).replace("<NA>", "").str.strip()      # 2018.0 reads as 2018
    else:
        s = col.astype(str).str.strip()
    v = (val or "").strip()
    if op == "is blank":
        return col.isna() | s.isin(["", "nan", "NULL", "NA"])
    if op == "is 0":
        return pd.to_numeric(col, errors="coerce").eq(0)
    if op in ("is at most", "is at least"):
        try:
            x = float(v.replace(",", ""))
        except ValueError:
            return pd.Series(False, index=raw.index)
        n = pd.to_numeric(col, errors="coerce")
        return n.le(x) if op == "is at most" else n.ge(x)
    if not v:
        return pd.Series(False, index=raw.index)
    if op == "equals":
        return s.str.lower().eq(v.lower())
    if op == "is one of (comma separated)":
        return s.str.lower().isin({x.strip().lower() for x in v.split(",") if x.strip()})
    if op == "contains":
        return s.str.contains(v, case=False, regex=False)
    return s.str.lower().str.startswith(v.lower())


def _edw_review_cols(raw):
    return [c for c in ("PolicyNumber", "LocationNum", "BuildingNum", "InsuredName", "RiskAddress", "RiskCity", "RiskState", "RiskZip", "ProductType", "PropertyClassCodeDescription",
                        "ConstructionDescription", "YearBuilt", "PolicyEffDate", "PolicyExpDate", "PropertyPremium") if c in raw.columns]


def _edw_tab_review():
    ss = st.session_state
    res = ss.get("edw_res")
    raw = ss.get("edw_raw")
    if res is None or raw is None:
        st.markdown('<p class="note">Run the transformation in step 1.</p>', unsafe_allow_html=True)
        _edw_deleted_panel()
        return
    lk, _ = _edw_lookups()
    ex = _edw_excl()
    if _edw_stale():
        banner("You have changed something since the last run (rows deleted or restored, lookups, file). The checks below are from the last run.", "warn")
        if st.button("Run the transformation again now", type="primary", key="edw_rerun_top"):
            _edw_run()
            st.rerun()
    st.markdown('<p class="note">For each problem you can <b>fix it in the source</b>, <b>delete the rows</b> (they are left out of the LOC and ACC files and the reconciliation says how many), or <b>skip</b> it - '
                'mark it as looked at and leave the rows as they are. Nothing is changed in your EDW file.</p>', unsafe_allow_html=True)

    # ---- unmapped occupancy -------------------------------------------------------------------------------------------------
    uo = res["unmapped_occ"]
    skip_occ = ss.setdefault("edw_skip_occ", set())
    pending = uo[~uo.iloc[:, 0].astype(str).isin(skip_occ)] if len(uo) else uo
    if len(uo):
        st.markdown(f"**{len(pending)} occupancy description(s) with no code**" + (f"  ·  {len(uo) - len(pending)} skipped" if len(uo) > len(pending) else ""))
        if len(pending):
            st.markdown("Choose what to do with each: **give a code** (added to the lookup), **skip** (the locations are exported with OCCSCHEME, OCCTYPE and AIROccupancyCode blank) or **delete these locations**.")
            rows = []
            for _, r in pending.iterrows():
                code, air, conf = _edw_suggest(r.iloc[0], lk) if lk else (None, None, 0)
                rows.append({"Action": OCC_ACTIONS[0] if code else OCC_ACTIONS[1], "Description": r.iloc[0], "Locations": int(r["Locations"]), "TIV": float(r["TIV"]),
                             "Suggested": (f"ATC {code}  (match {conf}%)" if code else "no suggestion"), "OCCSCHEME": "ATC", "OCCTYPE": code, "AIROccupancyCode": air})
            df = pd.DataFrame(rows)
            with st.form("edw_occ_form"):
                ed = st.data_editor(df, hide_index=True, key=f"edw_occ_ed_{ss.get('edw_res_key')}", **STRETCH, disabled=["Description", "Locations", "TIV", "Suggested"],
                                    column_config={"Action": st.column_config.SelectboxColumn("Action", options=OCC_ACTIONS, required=True, width="medium"), "TIV": st.column_config.NumberColumn(format="%.0f"),
                                                   "Description": st.column_config.TextColumn(width="large"),
                                                   "OCCSCHEME": st.column_config.SelectboxColumn("OCCSCHEME", options=edw_mod.OCC_SCHEMES, required=True),
                                                   "OCCTYPE": st.column_config.NumberColumn("OCCTYPE (ATC)", min_value=0, step=1, format="%d"),
                                                   "AIROccupancyCode": st.column_config.NumberColumn("AIR code", min_value=0, step=1, format="%d")})
                whole = st.checkbox("When deleting, also delete the other locations of the same policies", False, key="edw_occ_whole")
                go = st.form_submit_button("Apply and run again", type="primary")
            st.markdown('<p class="note">Suggestions use the same keyword and code-list matching as the SOV engine - a starting point, check each one. The AIR code is the one the lookup already pairs with that ATC code.</p>', unsafe_allow_html=True)
            if go:
                add, skipped, deleted, missing = [], [], 0, 0
                for _, r in ed.iterrows():
                    desc = r["Description"]
                    if r["Action"] == OCC_ACTIONS[0]:
                        if pd.notna(r["OCCTYPE"]):
                            add.append({"PropertyClassCodeDescription": desc, "OCCSCHEME": r["OCCSCHEME"] or "ATC", "OCCTYPE": int(r["OCCTYPE"]),
                                        "AIROccupancyCode": (None if pd.isna(r["AIROccupancyCode"]) else int(r["AIROccupancyCode"]))})
                        else:
                            missing += 1
                    elif r["Action"] == OCC_ACTIONS[1]:
                        skipped.append(desc)
                    else:
                        idx = raw.index[raw["PropertyClassCodeDescription"].astype(str) == str(desc)]
                        deleted += _edw_delete_rows(idx, f"Unmapped occupancy: {str(desc)[:60]}", whole)
                if add:
                    cur = {o["PropertyClassCodeDescription"]: o for o in _edw_overlay()}
                    for a in add:
                        cur[a["PropertyClassCodeDescription"]] = a
                    _edw_save_overlay(list(cur.values()))
                    ss.pop("edw_lk_cache", None)
                skip_occ.update(skipped)
                if add or skipped or deleted:
                    if add or deleted:
                        _edw_run()
                    flash(f"{len(add)} code(s) added, {len(skipped)} skipped, {deleted:,} row(s) deleted." + (f" {missing} row(s) had no OCCTYPE and were left as they were." if missing else ""))
                else:
                    flash("Nothing to apply - give an OCCTYPE, or choose Skip or Delete.", "warn")
                st.rerun()
        if skip_occ & set(uo.iloc[:, 0].astype(str)):
            undo = st.multiselect("Skipped occupancies - bring back to the list", sorted(skip_occ & set(uo.iloc[:, 0].astype(str))), key="edw_occ_undo", placeholder="Choose any to bring back")
            if undo and st.button("Bring them back", key="edw_occ_undo_go"):
                skip_occ.difference_update(undo)
                st.rerun()

    ucon = res["unmapped_con"]
    if len(ucon):
        st.markdown(f"**{len(ucon)} construction description(s) with no code** - BLDGCLASS is blank for these. Add them to `loc_usertxt1` in the lookup workbook and load it again, or delete the locations.")
        t = ucon.assign(TIV=ucon["TIV"].map(lambda v: f"{v:,.0f}"))
        show_df(t)
        pick = st.multiselect("Delete the locations of these construction descriptions", ucon.iloc[:, 0].astype(str).tolist(), key="edw_con_del", placeholder="Choose any")
        if pick and st.button(f"Delete the locations of {len(pick)} description(s)", key="edw_con_del_go"):
            idx = raw.index[raw["ConstructionDescription"].astype(str).isin(pick)]
            n_ = _edw_delete_rows(idx, "Unmapped construction: " + ", ".join(p[:30] for p in pick[:3]))
            flash(f"{n_:,} row(s) deleted. Run the transformation again.")
            st.rerun()

    # ---- the checks ---------------------------------------------------------------------------------------------------------
    ck = res["checks"].copy()
    skip_chk = ss.setdefault("edw_skip_chk", set())
    open_ids = [i for i in ck.loc[ck["Status"] != "PASS", "ID"]]
    st.markdown("**Checks**")
    only = st.checkbox("Hide passing checks", True, key="edw_hide_pass")
    show = ck.copy()
    show.loc[show["ID"].isin(skip_chk), "Status"] = "SKIPPED"
    t = show if not only else show[show["Status"] != "PASS"]
    show_df(_style_status(t[["ID", "Severity", "Check", "Status", "Rows", "EDW file rows (first 10)", "Note"]]))
    sel = st.multiselect("Skip these checks (mark as looked at - the rows stay in the files)", open_ids, default=[i for i in open_ids if i in skip_chk], key=f"edw_skip_ms_{ss.get('edw_res_key')}",
                         format_func=lambda i: f"{i} - {ck.set_index('ID').loc[i, 'Check']}", placeholder="None skipped")
    if set(sel) != (skip_chk & set(open_ids)):
        ss.edw_skip_chk = (skip_chk - set(open_ids)) | set(sel)
        st.rerun()

    # ---- the rows behind a check --------------------------------------------------------------------------------------------
    masks = res.get("masks", {})
    ids = [i for i in ck.loc[ck["Rows"] > 0, "ID"] if i in masks]
    if ids:
        st.markdown("**Fix or delete the rows behind a check**")
        pick = st.selectbox("Check", ids, format_func=lambda i: f"{i} - {ck.set_index('ID').loc[i, 'Check']}  ({int(ck.set_index('ID').loc[i, 'Rows']):,} rows)", key="edw_pick", label_visibility="collapsed")
        m = masks[pick]
        idxs = res["src_index"][m]
        cols = _edw_review_cols(raw)
        view = raw.loc[idxs, cols].copy()
        view.insert(0, "EDW file row", idxs + 2)
        view.insert(0, "Delete", False)
        cap = 2000
        shown = view.head(cap)
        if len(view) > cap:
            st.caption(f"{len(view):,} rows - the first {cap:,} are listed. 'Delete all' acts on every one of the {len(view):,}.")
        ed = st.data_editor(shown, hide_index=True, key=f"edw_rows_{pick}_{ss.get('edw_res_key')}", **STRETCH, disabled=[c for c in shown.columns if c != "Delete"],
                            column_config={"Delete": st.column_config.CheckboxColumn("Delete", default=False)})
        whole = st.checkbox("Also delete the other locations of the same policy", False, key="edw_whole")
        b1, b2, b3, b4 = st.columns(4)
        ticked = ed.loc[ed["Delete"], "EDW file row"].astype(int) - 2 if len(ed) else []
        if b1.button(f"Delete the {len(ticked)} ticked row(s)", disabled=(len(ticked) == 0), key="edw_del_ticked", **STRETCH):
            n_ = _edw_delete_rows(ticked, f"{pick}: {ck.set_index('ID').loc[pick, 'Check']}", whole)
            flash(f"{n_:,} row(s) deleted. Run the transformation again to see the effect.")
            st.rerun()
        if b2.button(f"Delete all {len(idxs):,} rows", key="edw_del_all", **STRETCH):
            n_ = _edw_delete_rows(idxs, f"{pick}: {ck.set_index('ID').loc[pick, 'Check']}", whole)
            flash(f"{n_:,} row(s) deleted. Run the transformation again to see the effect.")
            st.rerun()
        if pick == "E04":
            kdf = pd.DataFrame({"idx": idxs, "key": res["keys"][m], "tiv": _edw_tiv(raw.loc[idxs]).to_numpy()})
            if b3.button("Keep first, delete the rest", key="edw_dup_first", **STRETCH):
                drop = kdf[kdf.duplicated("key", keep="first")]["idx"]
                n_ = _edw_delete_rows(drop, "E04: duplicate account + location number (kept the first)", whole)
                flash(f"{n_:,} duplicate row(s) deleted. Run the transformation again.")
                st.rerun()
            if b4.button("Keep largest TIV, delete the rest", key="edw_dup_big", **STRETCH):
                drop = kdf.sort_values("tiv", ascending=False, kind="stable")
                drop = drop[drop.duplicated("key", keep="first")]["idx"]
                n_ = _edw_delete_rows(drop, "E04: duplicate account + location number (kept the largest TIV)", whole)
                flash(f"{n_:,} duplicate row(s) deleted. Run the transformation again.")
                st.rerun()
        else:
            label = "Un-skip this check" if pick in skip_chk else "Skip this check"
            if b3.button(label, key="edw_skip_btn", **STRETCH):
                (skip_chk.discard if pick in skip_chk else skip_chk.add)(pick)
                st.rerun()
        st.download_button("Download these rows (CSV)", raw.loc[idxs].assign(**{"EDW file row": idxs + 2}).to_csv(index=False).encode("utf-8"), f"edw_{pick}_rows.csv", "text/csv", key="edw_pick_dl")

    # ---- delete by rule -----------------------------------------------------------------------------------------------------
    with st.expander("Delete rows by rule (a policy, a state, a product, rows with no value ...)"):
        r1, r2, r3 = st.columns([2, 2, 2])
        field = r1.selectbox("Field", [f for f in _RULE_FIELDS if f.startswith("Location TIV") or f in raw.columns], key="edw_rule_field")
        op = r2.selectbox("Is", _RULE_OPS, key="edw_rule_op")
        val = r3.text_input("Value", key="edw_rule_val", disabled=op in ("is blank", "is 0"), placeholder="for example WBP208376500, or NY, or 0")
        whole = st.checkbox("Delete the whole policy (every location of the policies that match)", False, key="edw_rule_whole")
        mk = _edw_rule_mask(raw, field, op, val)
        mk &= ~raw.index.isin(list(ex))
        hit = raw.index[mk]
        if whole and len(hit):
            hit = raw.index[raw["PolicyNumber"].isin(set(raw.loc[hit, "PolicyNumber"])) & ~raw.index.isin(list(ex))]
        st.markdown(f"**{len(hit):,} row(s)** match" + (f" · TIV {money(float(_edw_tiv(raw.loc[hit]).sum()))} · {raw.loc[hit, 'PolicyNumber'].nunique():,} policies" if len(hit) else ""))
        if len(hit):
            show_df(raw.loc[hit[:200], _edw_review_cols(raw)].assign(**{"EDW file row": hit[:200] + 2}))
            if st.button(f"Delete these {len(hit):,} rows", type="primary", key="edw_rule_go"):
                n_ = _edw_delete_rows(hit, f"Rule: {field} {op} {val}".strip())
                flash(f"{n_:,} row(s) deleted. Run the transformation again.")
                st.rerun()

    _edw_deleted_panel()


def _edw_deleted_panel():
    ss = st.session_state
    ex = _edw_excl()
    raw = ss.get("edw_raw")
    if raw is None:
        return
    with st.expander(f"Deleted rows  ·  {len(ex):,}", expanded=bool(ex)):
        if not ex:
            st.markdown('<p class="note">Nothing deleted. Rows you delete are listed here and can be restored.</p>', unsafe_allow_html=True)
            return
        idx = pd.Index(sorted(ex))
        d = raw.loc[idx, _edw_review_cols(raw)].copy()
        d.insert(0, "Reason", [ex[i] for i in idx])
        d.insert(0, "EDW file row", idx + 2)
        d["TIV"] = _edw_tiv(raw.loc[idx]).to_numpy()
        kpis([("Rows deleted", f"{len(ex):,}", f"{raw.loc[idx, 'PolicyNumber'].nunique():,} policies", ""), ("TIV left out", money(float(d["TIV"].sum())), "of the file's TIV", "")])
        show_df(d.head(1000))
        reasons = d["Reason"].value_counts()
        pick = st.multiselect("Restore the rows deleted for these reasons", reasons.index.tolist(), format_func=lambda r: f"{r}  ({reasons[r]:,})", key="edw_restore_ms", placeholder="Choose any")
        c1, c2, c3 = st.columns(3)
        if c1.button("Restore the chosen", disabled=not pick, key="edw_restore_go", **STRETCH):
            for i in [i for i in idx if ex[i] in pick]:
                ex.pop(i, None)
            flash("Restored. Run the transformation again.")
            st.rerun()
        if c2.button("Restore all", key="edw_restore_all", **STRETCH):
            ex.clear()
            flash("All rows restored. Run the transformation again.")
            st.rerun()
        c3.download_button("Download the deleted rows (CSV)", d.to_csv(index=False).encode("utf-8"), "edw_deleted_rows.csv", "text/csv", **STRETCH)


# ---- tab 5: reconcile ---------------------------------------------------------------------------------------------------------
def _edw_tab_recon():
    ss = st.session_state
    res = ss.get("edw_res")
    if res is None:
        st.markdown('<p class="note">Run the transformation in step 1.</p>', unsafe_allow_html=True)
        return
    rec = res["recon"]
    bad = int((rec["Status"] == "CHECK").sum())
    ex = _edw_excl()
    if ex:
        raw = ss.edw_raw
        banner(f"<b>{len(ex):,} row(s) were deleted before the run</b> ({money(float(_edw_tiv(raw.loc[list(ex)]).sum()))} of TIV). The figures below reconcile the files to the rows that were <i>not</i> deleted.", "info")
    banner("The RMS files agree with the EDW on every measure." if not bad else f"<b>{bad} measure(s) to look at.</b> Each is explained in its note; the policy-line differences are policies split by differing attributes (check E18).",
           "good" if not bad else "warn")
    st.markdown('<p class="note">Worked out from the EDW rows themselves, independently of the transformation: TIV by peril, policy lines by peril, the storm-surge and fire-following copies, premium and integrity. '
                'Premium is shown two ways because each peril line carries the whole policy premium, as in the script.</p>', unsafe_allow_html=True)
    show_df(_style_status(_edw_fmt_recon(rec)))


# ---- tab 6: export ------------------------------------------------------------------------------------------------------------
def _edw_export_files(res, opts, quarter):
    ss = st.session_state
    names = edw_mod.file_names(quarter, opts.get("file_format", "txt"))
    loc, acc = edw_mod.to_rms_bytes(res["loc"], opts), edw_mod.to_rms_bytes(res["acc"], opts)
    raw, ex = ss.edw_raw, _edw_excl()
    summary = edw_mod.export_summary(res, _edw_raw_used(), loc, acc, quarter, opts, source_name=ss.get("edw_name", ""), deleted_rows=len(ex),
                                     deleted_tiv=float(_edw_tiv(raw.loc[list(ex)]).sum()) if ex else 0.0, app_version=APP_VERSION)
    return {"names": names, "loc": loc, "acc": acc, "summary_df": summary, "summary": edw_mod.summary_bytes(summary, opts)}


def _edw_recon_workbook(res, quarter, summary=None) -> bytes:
    ss = st.session_state
    raw, ex = ss.edw_raw, _edw_excl()
    rec = _edw_fmt_recon(res["recon"])
    info = pd.DataFrame([["Quarter", quarter], ["Engine", f"edw_transform {edw_mod.EDW_VERSION} ({edw_mod.EDW_DATE})"], ["App", f"{APP_VERSION} ({APP_DATE})"], ["Created", _now()],
                         ["Rows in the EDW file", f"{len(raw):,}"], ["Rows deleted on Review & fix", f"{len(ex):,}"],
                         ["TIV of the deleted rows", f"{float(_edw_tiv(raw.loc[list(ex)]).sum()):,.0f}" if ex else "0"], ["Checks skipped", ", ".join(sorted(ss.get("edw_skip_chk", set()))) or "none"],
                         ["Occupancies skipped (codes left blank)", "; ".join(sorted(ss.get("edw_skip_occ", set()))) or "none"],
                         ["EDW locations used", f"{res['rows']:,}"], ["EDW policies used", f"{res['policies']:,}"], ["LOC rows", f"{len(res['loc']):,}"], ["ACC rows", f"{len(res['acc']):,}"]] +
                        [[k, f"{v:,} rows"] for k, v in res["lookup_counts"].items()] + [["Lookup note", n_] for n_ in res["lookup_notes"]], columns=["Item", "Value"])
    sheets = ([sheet_from_df("Summary", summary.astype({"Value": str}), widths={0: 12, 1: 56, 2: 44}, autofilter=False)] if summary is not None else []) + [
              sheet_from_df("Info", info, widths={0: 36, 1: 70}, autofilter=False), sheet_from_df("Reconciliation", rec, widths={0: 34, 1: 56, 2: 18, 3: 18, 4: 16, 5: 10, 6: 90}),
              sheet_from_df("Checks", res["checks"], widths={0: 8, 1: 10, 2: 40, 3: 9, 4: 8, 5: 40, 6: 100})]
    if len(res["unmapped_occ"]):
        sheets.append(sheet_from_df("Unmapped occupancy", res["unmapped_occ"], widths={0: 70}))
    if len(res["unmapped_con"]):
        sheets.append(sheet_from_df("Unmapped construction", res["unmapped_con"], widths={0: 50}))
    if ex:
        idx = pd.Index(sorted(ex))
        d = raw.loc[idx].copy()
        d.insert(0, "Reason", [ex[i] for i in idx])
        d.insert(0, "EDW file row", idx + 2)
        sheets.append(sheet_from_df("Deleted rows", d))
    return write_xlsx(sheets)


def _edw_qa_workbook(files, quarter) -> bytes:
    tabs = edw_mod.qa_tables(files["acc"], files["loc"], quarter)
    return write_xlsx([sheet_from_df(n_[:31], df, autofilter=len(df) > 0) for n_, df in tabs.items()])


def _edw_log(kind, key):
    ss = st.session_state
    if key in ss.logged or ss.get("edw_res") is None:
        return
    ss.logged.add(key)
    res = ss.edw_res
    rec = res["recon"].set_index("Measure")
    tiv = float(rec.loc[[m for m in rec.index if m.startswith("Fire")][0], "RMS files"]) if any(m.startswith("Fire") for m in rec.index) else 0.0
    k = _edw_counts(res)
    ss.lib.log_export({"kind": "export", "account": "amtrust edw", "name": "AmTrust EDW", "period": ss.get("edw_quarter", ""), "profile": "AmTrust EDW", "file": ss.get("edw_name", ""),
                       "locations": int(res["rows"]), "policies": int(res["policies"]), "tiv": tiv, "fails": k["fails"], "warns": k["warns"], "control_ok": bool(k["recon"] == 0), "files": kind})


def _edw_tab_export():
    ss = st.session_state
    res = ss.get("edw_res")
    if res is None:
        st.markdown('<p class="note">Run the transformation in step 1.</p>', unsafe_allow_html=True)
        return
    quarter = ss.get("edw_quarter", "")
    opts = {"date_format": ss.get("edw_datefmt", "%Y-%m-%d"), "unknown_year": ss.get("edw_unkyear", "blank"), "file_format": ss.get("edw_filefmt", "txt")}
    k = _edw_counts(res)
    ok_to_go = True
    if _edw_stale():
        banner("You have deleted or restored rows, or changed a lookup, since the last run. Run the transformation again (step 1, or Review &amp; fix) before exporting.", "warn")
    if k["blocked"]:
        banner("<b>Export is blocked:</b> some occupancy descriptions have no code. On Review &amp; fix give them a code, skip them or delete their locations.", "bad")
        ok_to_go = st.checkbox("Export anyway - OCCSCHEME, OCCTYPE and AIROccupancyCode stay blank for those locations", False, key="edw_force")
    elif k["fails"]:
        banner(f"{k['fails']} critical check(s) are failing. You can still download, but RMS may reject the files (for example, the same account and location number twice).", "warn")
    else:
        banner("Ready for RMS.", "good")
    ex = _edw_excl()
    if ex:
        st.markdown(f'<p class="note"><b>{len(ex):,} row(s) deleted</b> on Review &amp; fix are not in these files. They are listed on the Deleted rows sheet of the reconciliation workbook.</p>', unsafe_allow_html=True)
    fn = edw_mod.file_names(quarter, opts["file_format"])
    st.markdown(f"Files will be named **{fn['loc']}**, **{fn['acc']}** and **{fn['summary']}** ({'comma-separated' if opts['file_format'] == 'csv' else 'tab-delimited'}), "
                f"dates as **{edw_mod.DATE_FORMATS[opts['date_format']]}**, unknown year built **{edw_mod.UNKNOWN_YEAR_CHOICES[opts['unknown_year']].lower()}**. Change these in step 1.")
    key = (ss.get("edw_res_key"), json.dumps(opts, sort_keys=True), quarter)
    E = ss.get("edw_export") or {}
    if E.get("key") != key:
        E = {"key": key}
        ss.edw_export = E
    if "files" not in E:
        if st.button("Prepare the RMS files", type="primary", disabled=not ok_to_go, key="edw_prep"):
            with st.spinner(f"Writing {len(res['loc']):,} LOC and {len(res['acc']):,} ACC rows..."):
                E["files"] = _edw_export_files(res, opts, quarter)
                E["recon"] = _edw_recon_workbook(res, quarter, E["files"]["summary_df"])
                N = E["files"]["names"]
                pkg = {N["loc"]: E["files"]["loc"], N["acc"]: E["files"]["acc"], N["summary"]: E["files"]["summary"], f"EDW_Reconciliation_{quarter or 'EDW'}.xlsx": E["recon"]}
                E["zip"] = make_zip(pkg)
            st.rerun()
        return
    F = E["files"]
    mime = F["names"]["mime"]
    d1, d2, d5, d3, d4 = st.columns(5)
    d1.download_button("LOC file", F["loc"], F["names"]["loc"], mime, type="primary", on_click=_edw_log, args=("LOC", key + ("loc",)))
    d2.download_button("ACC file", F["acc"], F["names"]["acc"], mime, type="primary", on_click=_edw_log, args=("ACC", key + ("acc",)))
    d5.download_button("Summary file", F["summary"], F["names"]["summary"], mime, type="primary")
    d3.download_button("RMS package (.zip)", E["zip"], f"EDW_RMS_package_{quarter or 'EDW'}.zip", "application/zip", on_click=_edw_log, args=("package", key + ("zip",)))
    d4.download_button("Reconciliation (.xlsx)", E["recon"], f"EDW_Reconciliation_{quarter or 'EDW'}.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    st.markdown("**Quarterly QA workbook** (the edw_quarterly_checks.py report: ACC summary, policy types, perils by state and account, dates, building and occupancy classes, file checks)")
    if "qa" not in E:
        if st.button("Build the QA workbook", key="edw_qa"):
            with st.spinner("Reading the files back and summarising them (about a minute)..."):
                E["qa"] = _edw_qa_workbook(F, quarter)
            st.rerun()
    else:
        st.download_button("Download the QA workbook (.xlsx)", E["qa"], f"EDW_Cleansing_QA_{(quarter or 'EDW').replace(' ', '-')}.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    t0, t1, t2 = st.tabs(["Summary", "LOC preview", "ACC preview"])
    with t0:
        show_df(F["summary_df"].astype({"Value": str}))
    with t1:
        show_df(edw_mod.format_dates(res["loc"].head(200), opts["date_format"], opts["unknown_year"]))
    with t2:
        show_df(edw_mod.format_dates(res["acc"].head(200), opts["date_format"], opts["unknown_year"]))


# ---- tab 2: the exposure dashboard --------------------------------------------------------------------------------------------
DASH_VIEWS = ["Map", "Exposure profile", "Portfolio mix", "Perils & terms", "Pipeline", "Concentrations", "Explorer", "Data"]
BASEMAPS = {"Light": "https://basemaps.cartocdn.com/gl/positron-gl-style/style.json", "Dark": "https://basemaps.cartocdn.com/gl/dark-matter-gl-style/style.json",
            "Streets": "https://basemaps.cartocdn.com/gl/voyager-gl-style/style.json", "None (no tiles - use if the map stays blank)": None}
DASH_MEASURES = {**dash_mod.MEASURES, "Avg TIV per location": "Avg TIV", "Premium per $1k TIV": "Rate per $1k TIV"} if dash_mod else {}
_RATIO_MEASURES = ("Avg TIV", "Rate per $1k TIV")
_TABLE_FMT = {"Locations": "{:,.0f}", "Policies": "{:,.0f}", "TIV": "${:,.0f}", "Building": "${:,.0f}", "Contents": "${:,.0f}", "BI": "${:,.0f}", "Premium": "${:,.0f}", "Avg TIV": "${:,.0f}",
              "% of TIV": "{:.1f}%", "Rate per $1k TIV": "{:.2f}", "Locations covered": "{:,.0f}", "Locations not covered": "{:,.0f}", "% of locations": "{:.1f}%", "TIV covered": "${:,.0f}"}


def _chart(ch):
    if ch is None:
        st.caption("Nothing to show for these filters.")
        return
    try:
        st.altair_chart(ch, **STRETCH)
    except TypeError:
        st.altair_chart(ch, use_container_width=True)


def _tbl(t: pd.DataFrame, **kw):
    f = {c: _TABLE_FMT[c] for c in t.columns if c in _TABLE_FMT}
    try:
        show_df(t.style.format(f, na_rep=""), **kw)
    except Exception:
        show_df(t, **kw)


def _edw_dash_data():
    ss = st.session_state
    raw = ss.get("edw_raw")
    if raw is None or "PolicyNumber" not in raw.columns:
        return None
    ex = _edw_excl()
    leave = bool(ss.get("dsh_leave", True)) and bool(ex)
    key = (ss.get("edw_sig"), hashlib.md5(json.dumps(sorted(ex)).encode()).hexdigest() if leave else "all")
    c = ss.get("edw_dash_cache")
    if not c or c[0] != key:
        with st.spinner("Preparing the dashboard (a few seconds)..."):
            d = dash_mod.prepare(raw.drop(index=list(ex)) if leave else raw)
        ss.edw_dash_cache = (key, d)
        return d
    return c[1]


def _dash_reset(keys):
    for k in keys:
        st.session_state[k] = [] if isinstance(st.session_state.get(k), list) else ("" if isinstance(st.session_state.get(k), str) else False)


def _dash_filters(d):
    """The filter bar. Returns the filter dict for dash_mod.filter_mask."""
    opts = lambda col: [str(c) for c in d[col].cat.categories]  # noqa: E731
    f = {}
    c1, c2, c3, c4 = st.columns(4)
    f["Profit centre"] = c1.multiselect("Profit centre", opts("Profit centre"), key="dsh_pc", placeholder="All")
    f["Product"] = c2.multiselect("Product", opts("Product"), key="dsh_prod", placeholder="All")
    f["Business"] = c3.multiselect("New or renewal", ["New", "Renewal"], key="dsh_biz", placeholder="All",
                                   help="Read from the policy number: the last two digits are the term - 00 is new business, 01 and above are renewals. The rollup has no new / renewal flag of its own.")
    f["Region"] = c4.multiselect("Region", opts("Region"), key="dsh_reg", placeholder="All")
    keys = ["dsh_pc", "dsh_prod", "dsh_biz", "dsh_reg"]
    with st.expander("More filters"):
        m1, m2, m3, m4 = st.columns(4)
        f["State"] = m1.multiselect("State", opts("State"), key="dsh_state", placeholder="All")
        f["Company"] = m2.multiselect("Company", opts("Company"), key="dsh_comp", placeholder="All")
        f["Line"] = m3.multiselect("Line (LOB)", opts("Line"), key="dsh_line", placeholder="All")
        f["Construction"] = m4.multiselect("Construction", opts("Construction"), key="dsh_con", placeholder="All")
        n1, n2, n3, n4 = st.columns(4)
        f["Year built"] = n1.multiselect("Year built", dash_mod.YB_LABELS, key="dsh_yb", placeholder="All")
        f["Stories"] = n2.multiselect("Stories", dash_mod.STORY_LABELS, key="dsh_sty", placeholder="All")
        f["TIV band"] = n3.multiselect("Location TIV", [str(c) for c in d["TIV band"].cat.categories], key="dsh_tivb", placeholder="All")
        f["cover"] = n4.multiselect("Must have cover for", ["EQ", "Flood", "Wind", "Terror"], key="dsh_cover", placeholder="Any",
                                    format_func=lambda x: {"EQ": "Earthquake", "Flood": "Flood", "Wind": "Wind / hail", "Terror": "Terrorism"}[x])
        p1, p2, p3 = st.columns([2, 2, 2])
        f["text"] = p1.text_input("Policy number or insured contains", key="dsh_text")
        f["occupancy"] = p2.text_input("Occupancy contains", key="dsh_occ")
        f["coords"] = p3.checkbox("Only locations with coordinates", key="dsh_coords")
        eff = d["Effective"].dropna()
        if len(eff):
            dr = st.date_input("Policy starts between", value=(eff.min().date(), eff.max().date()), min_value=eff.min().date(), max_value=eff.max().date(), key="dsh_dates")
            if isinstance(dr, (tuple, list)) and len(dr) == 2 and (dr[0] > eff.min().date() or dr[1] < eff.max().date()):
                f["start"] = (dr[0], dr[1])
        keys += ["dsh_state", "dsh_comp", "dsh_line", "dsh_con", "dsh_yb", "dsh_sty", "dsh_tivb", "dsh_cover", "dsh_text", "dsh_occ", "dsh_coords"]
        st.button("Reset all filters", key="dsh_reset", on_click=lambda: (_dash_reset(keys), st.session_state.pop("dsh_dates", None)))
        if st.session_state.get("edw_excl"):
            st.checkbox("Leave out the rows deleted on Review & fix", True, key="dsh_leave")
    return f


def _dash_kpis(df, d):
    t = dash_mod.totals(df)
    full = float(d["TIV"].sum()) or 1.0
    kpis([("Locations", f"{t['locations']:,}", f"{t['locations'] / max(len(d), 1) * 100:.0f}% of the file", ""), ("Policies", f"{t['policies']:,}", f"{t['coords']:.1f}% of locations have coordinates", ""),
          ("TIV", money(t["tiv"]), f"{t['tiv'] / full * 100:.1f}% of the file", ""), ("Premium", money(t["premium"]), f"${t['rate']:.2f} per $1,000 of TIV", ""),
          ("Average TIV", money(t["avg"]), "per location", ""), ("Building / contents / BI", f"{t['building'] / max(t['tiv'], 1) * 100:.0f} / {t['contents'] / max(t['tiv'], 1) * 100:.0f} / {t['bi'] / max(t['tiv'], 1) * 100:.0f}%", "share of TIV", "")])


def _measure_pick(key_prefix, allow_ratio=True, split_opts=True):
    c1, c2 = st.columns([2, 2])
    labs = [k for k, v in DASH_MEASURES.items() if allow_ratio or v not in _RATIO_MEASURES]
    m = c1.selectbox("Measure", labs, key=f"{key_prefix}_m")
    mcol = DASH_MEASURES[m]
    sp = None
    if split_opts:
        spl = c2.selectbox("Split by", ["None", "Profit centre", "Product", "Business (new / renewal)", "Region"], key=f"{key_prefix}_sp", disabled=mcol in _RATIO_MEASURES)
        sp = None if (spl == "None" or mcol in _RATIO_MEASURES) else dash_mod.DIMENSIONS[spl]
    return mcol, sp


def _chart_block(df, total, dim_label, mcol, split, order=None, horizontal=False, top=None, height=270, title=None):
    col = dash_mod.DIMENSIONS[dim_label]
    sp = None if split == col else split
    x = df
    if top:
        keep = df.groupby(col, observed=True)[mcol if mcol in dash_mod.SUMMED else "TIV"].sum().nlargest(top).index
        x = df[df[col].isin(keep)]
    s = dash_mod.summarize(x, [col] + ([sp] if sp else []), total)
    st.markdown(f"**{title or dim_label}**")
    if not len(s):
        st.caption("Nothing to show for these filters.")
        return s
    _chart(dash_mod.bar_chart(s, col, mcol, split=sp, order=order, horizontal=horizontal, height=height if not horizontal else max(height, 24 * min(len(s) if not sp else s[col].nunique(), 40) + 40),
                              labels=(sp is None)))
    return s


def _dash_map(df):
    import pydeck as pdk
    ss = st.session_state
    c1, c2, c3 = st.columns([2.2, 1.6, 1.6])
    mode = c1.radio("Map", ["3D hexagons", "Heat map", "Every location"], horizontal=True, key="dsh_mapmode", label_visibility="collapsed")
    base = c2.selectbox("Basemap", list(BASEMAPS), key="dsh_base")
    ramp = c3.selectbox("Colours", list(dash_mod.RAMPS), key="dsh_ramp") if mode != "Every location" else None
    located = int(df["Has coords"].sum())
    if not located:
        st.info("None of these locations has usable coordinates.")
        return
    view = dash_mod.fit_view(df["Lon"], df["Lat"])
    tip_style = {"style": {"backgroundColor": NAVY, "color": "white", "fontSize": "12px", "borderRadius": "4px", "padding": "6px 9px"}}
    layers, legend_html, table = [], "", None
    pitch = 0
    if mode == "3D hexagons":
        a, b, c, e = st.columns(4)
        metric = a.selectbox("Measure", ["TIV", "Premium", "Locations"], key="dsh_hexm")
        size = b.slider("Hexagon size (km)", 5, 100, 25, 5, key="dsh_hexsize", help="Centre to corner. Equal-area hexagons.")
        scale = c.selectbox("Height / colour scale", ["sqrt", "linear", "log"], key="dsh_hexscale", help="sqrt lifts the smaller concentrations so they are not lost next to the big ones.")
        tilt = e.checkbox("3D columns", True, key="dsh_tilt")
        cells = dash_mod.hex_cells(df, size)
        sc = dash_mod.style_cells(cells, metric, scale, ramp)
        hmult = st.slider("Column height", 1, 20, 8, key="dsh_hexh") if tilt else 0
        pitch = 45 if tilt else 0
        layers.append(pdk.Layer("ColumnLayer", data=sc[["lon", "lat", "norm", "colour", "place", "tiv_s", "prem_s", "locs_s", "pols_s"]], get_position="[lon, lat]", get_elevation="norm", elevation_scale=float(size * 1000 * hmult), radius=float(size * 1000),
                                disk_resolution=6, coverage=0.9, extruded=bool(tilt), get_fill_color="colour", pickable=True, auto_highlight=True))
        mx = float(sc["value"].max())
        lab = (lambda v: dash_mod.fmt_money(v)) if metric != "Locations" else (lambda v: f"{v:,.0f}")
        grad = ", ".join(f"rgb({r},{g},{b_})" for r, g, b_, _ in dash_mod.ramp_colours(np.linspace(0, 1, 6), ramp).tolist())
        legend_html = (f'<div style="display:flex;align-items:center;gap:10px;font-size:.8rem;color:#5A6B85"><span>0</span><div style="flex:0 0 260px;height:10px;border-radius:5px;background:linear-gradient(90deg,{grad})"></div>'
                       f'<span>{lab(mx)} in the largest hexagon · {len(sc):,} hexagons of {size} km · {metric} · {scale} scale</span></div>')
        table = sc.sort_values("value", ascending=False).head(15)
    elif mode == "Heat map":
        a, b = st.columns(2)
        metric = a.selectbox("Measure", ["TIV", "Premium", "Locations"], key="dsh_heatm")
        rad = b.slider("Spread (pixels)", 10, 90, 35, 5, key="dsh_heatr")
        cells = dash_mod.hex_cells(df, 8)
        sc = dash_mod.style_cells(cells, metric, "sqrt", ramp)
        layers.append(pdk.Layer("HeatmapLayer", data=sc[["lon", "lat", "norm"]], get_position="[lon, lat]", get_weight="norm", radius_pixels=int(rad), intensity=2.2, threshold=0.03, aggregation="SUM",
                                color_range=dash_mod.ramp_colours(np.linspace(0, 1, 6), ramp)[:, :3].tolist()))
        legend_html = f'<div style="font-size:.8rem;color:#5A6B85">Heat of {metric} (square-root weighted so smaller concentrations still show) · hover is not available on the heat map - use 3D hexagons for numbers.</div>'
        table = dash_mod.style_cells(dash_mod.hex_cells(df, 25), metric, "sqrt", ramp).sort_values("value", ascending=False).head(15)
    else:
        a, b, c = st.columns(3)
        by = a.selectbox("Colour by", ["Profit centre", "Product", "Business (new / renewal)", "Region", "Location TIV band", "Year built", "Stories", "Construction", "None"], key="dsh_ptcol")
        size_tiv = b.checkbox("Size by TIV", True, key="dsh_ptsize")
        cap = c.selectbox("Points drawn", ["All", "100,000 (largest TIV)", "50,000 (largest TIV)", "25,000 (largest TIV)"], key="dsh_ptcap", help="Every location is a point. A smaller number keeps the map quick on a slow connection.")
        mx = None if cap == "All" else int(cap.split(" ")[0].replace(",", ""))
        pts, leg, shown, total = dash_mod.point_frame(df, dash_mod.DIMENSIONS[by] if by != "None" else None, size_tiv, mx)
        for hexc, g in pts.groupby("hex", sort=False):                 # one layer per colour: the colour is sent once, not with every point
            rgb = [int(hexc[i:i + 2], 16) for i in (1, 3, 5)] + [195]
            cols_ = ["lon", "lat", "rad", "n", "c", "v"] if size_tiv else ["lon", "lat", "n", "c", "v"]
            layers.append(pdk.Layer("ScatterplotLayer", data=g[cols_], get_position="[lon, lat]", get_radius=("rad" if size_tiv else 2.6), radius_units="pixels", get_fill_color=rgb, pickable=True,
                                    stroked=False, radius_min_pixels=1.2, radius_max_pixels=12))
        legend_html = '<div style="display:flex;flex-wrap:wrap;gap:14px;font-size:.82rem;color:#33415C">' + "".join(
            f'<span><span style="display:inline-block;width:10px;height:10px;border-radius:5px;background:{h};margin-right:5px"></span>{k}</span>' for k, h in leg.items()) + \
            f'<span style="color:#5A6B85">· {shown:,} of {total:,} located locations drawn</span></div>'
    html = ("<b>{place} area</b><br/>TIV {tiv_s}<br/>Premium {prem_s}<br/>{locs_s} locations · {pols_s} policies" if mode == "3D hexagons" else "<b>{n}</b><br/>{c} · TIV {v}")
    deck_kw = dict(layers=layers, initial_view_state=pdk.ViewState(latitude=view["latitude"], longitude=view["longitude"], zoom=view["zoom"], pitch=pitch, bearing=0), tooltip={"html": html, **tip_style})
    style = BASEMAPS[base]
    deck = pdk.Deck(map_provider="carto", map_style=style, **deck_kw) if style else pdk.Deck(map_provider=None, **deck_kw)
    try:
        st.pydeck_chart(deck, height=640)
    except TypeError:
        st.pydeck_chart(deck)
    st.markdown(legend_html, unsafe_allow_html=True)
    nolo = len(df) - located
    st.markdown(f'<p class="note">{located:,} of {len(df):,} locations ({located / max(len(df), 1) * 100:.1f}%) have usable coordinates and are drawn; {nolo:,} have none. The map tiles come from a public tile service - if the map is blank behind the columns, choose <i>None</i> as the basemap.</p>', unsafe_allow_html=True)
    if table is not None and len(table):
        tot = float(df["TIV"].sum()) or 1.0
        t = pd.DataFrame({"Largest concentrations": table["Place"].fillna("").values, "Centre (lat, lon)": [f"{a:.2f}, {b:.2f}" for a, b in zip(table["lat"], table["lon"])], "Locations": table["Locations"].values,
                          "Policies": table["Policies"].values, "TIV": table["TIV"].values, "% of TIV": table["TIV"].values / tot * 100, "Premium": table["Premium"].values})
        _tbl(t)


def _dash_profile(df, total):
    mcol, sp = _measure_pick("dshp")
    g1, g2 = st.columns(2, gap="large")
    with g1:
        _chart_block(df, total, "Year built", mcol, sp, order=dash_mod.YB_LABELS)
        _chart_block(df, total, "Floor area", mcol, sp, order=dash_mod.AREA_LABELS)
        _chart_block(df, total, "Location TIV band", mcol, sp, order=[str(c) for c in df["TIV band"].cat.categories], title="Location size (TIV per location)")
        _chart_block(df, total, "Construction", mcol, sp, horizontal=True)
    with g2:
        _chart_block(df, total, "Stories", mcol, sp, order=dash_mod.STORY_LABELS)
        _chart_block(df, total, "Roof age", mcol, sp, order=dash_mod.ROOF_LABELS, title="Roof age at policy start (where the roof year is known)")
        _chart_block(df, total, "Deductible", mcol, sp, order=dash_mod.DED_LABELS, title="Deductible (all other perils amount)")
        _chart_block(df, total, "Occupancy", mcol, sp, horizontal=True, top=15, title="Occupancy - 15 largest")
    with st.expander("The numbers behind these charts"):
        for lab in ("Year built", "Stories", "Floor area", "Roof age", "Location TIV band", "Deductible", "Construction"):
            st.markdown(f"**{lab}**")
            _tbl(dash_mod.summarize(df, dash_mod.DIMENSIONS[lab], total))


def _dash_mix(df, total):
    mcol, sp = _measure_pick("dshm")
    a, b = st.columns([1.15, 1], gap="large")
    with a:
        st.markdown("**Profit centre x product**")
        pv = dash_mod.pivot(df, "Profit centre", "Product", mcol if mcol not in _RATIO_MEASURES else "TIV")
        _chart(dash_mod.heat_chart(pv, "Profit centre", mcol if mcol not in _RATIO_MEASURES else "TIV", 300))
    with b:
        _chart_block(df, total, "Profit centre", mcol, dash_mod.DIMENSIONS["Business (new / renewal)"] if sp is None and mcol not in _RATIO_MEASURES else sp, horizontal=True,
                     title="Profit centre - new and renewal" if sp is None else "Profit centre")
    a, b = st.columns(2, gap="large")
    with a:
        _chart_block(df, total, "Term", mcol, sp, order=[str(c) for c in df["Term"].cat.categories], title="Term - new business and number of renewals")
    with b:
        _chart_block(df, total, "Company", mcol, sp, horizontal=True)
    a, b = st.columns([1.5, 1], gap="large")
    with a:
        _chart_block(df, total, "State", mcol, sp, horizontal=True, top=20, title="State - 20 largest", height=520)
    with b:
        _chart_block(df, total, "Region", mcol, sp)
        _chart_block(df, total, "Line (LOB)", mcol, sp)
    with st.expander("The numbers behind these charts"):
        for lab in ("Profit centre", "Product", "Business (new / renewal)", "Term", "Company", "Region", "State"):
            st.markdown(f"**{lab}**")
            _tbl(dash_mod.summarize(df, dash_mod.DIMENSIONS[lab], total))
        st.markdown("**Profit centre x product (TIV)**")
        show_df(dash_mod.pivot(df, "Profit centre", "Product", "TIV").style.format({c: "${:,.0f}" for c in dash_mod.pivot(df, "Profit centre", "Product", "TIV").columns[1:]}))


def _dash_perils(df, total):
    st.markdown("**What is covered**")
    ct = dash_mod.cover_table(df)
    a, b = st.columns([1.2, 1], gap="large")
    with a:
        _tbl(ct)
    with b:
        import altair as alt
        c2 = ct.assign(v=ct["TIV covered"] / dash_mod.unit_for(ct["TIV covered"].max())[0], lab=ct["% of TIV"].map("{:.1f}%".format))
        div, suf = dash_mod.unit_for(ct["TIV covered"].max())
        ch = alt.Chart(c2).mark_bar(color=dash_mod.BLUE, cornerRadiusEnd=2).encode(y=alt.Y("Cover:N", sort=None, axis=alt.Axis(title=None)), x=alt.X("v:Q", axis=alt.Axis(title=f"TIV covered (${suf})")),
                                                                              tooltip=["Cover:N", alt.Tooltip("lab:N", title="% of TIV")])
        _chart(dash_mod._style(ch + alt.Chart(c2).mark_text(align="left", dx=4, fontSize=10, color="#33415C").encode(y=alt.Y("Cover:N", sort=None), x="v:Q", text="lab:N"), 190))
    st.markdown("**Where it is covered**")
    mcol, sp = _measure_pick("dshc", allow_ratio=False)
    peril = st.radio("Show cover for", ["Earthquake", "Flood", "Wind / hail", "Terrorism"], horizontal=True, key="dshc_peril")
    flag = {"Earthquake": "EQ covered", "Flood": "Flood covered", "Wind / hail": "Wind covered", "Terrorism": "Terror covered"}[peril]
    x = df[df[flag]]
    a, b = st.columns(2, gap="large")
    with a:
        _chart_block(x, total, "State", mcol, sp, horizontal=True, top=15, title=f"{peril} cover - 15 largest states")
    with b:
        _chart_block(x, total, "Profit centre", mcol, sp, horizontal=True, title=f"{peril} cover by profit centre")
    st.markdown("**Terms**")
    a, b = st.columns(2, gap="large")
    with a:
        _chart_block(df, total, "Wind deductible", mcol, sp, order=[str(c) for c in df["Wind deductible"].cat.categories if (df["Wind deductible"] == c).any()], title="Wind / hail deductible")
    with b:
        _chart_block(df[df["EQ covered"]], total, "EQ deductible", mcol, sp, order=[str(c) for c in df["EQ deductible"].cat.categories if ((df["EQ deductible"] == c) & df["EQ covered"]).any()], title="Earthquake deductible (locations with EQ cover)")
    a, b = st.columns(2, gap="large")
    for col, which in ((a, "EQ"), (b, "Flood")):
        with col:
            lim = dash_mod.policy_limits(df, which)
            st.markdown(f"**{'Earthquake' if which == 'EQ' else 'Flood'} policy limits** (largest per policy; number of policies)")
            if len(lim):
                import altair as alt
                ch = alt.Chart(lim).mark_bar(color=dash_mod.TEAL if which == "EQ" else dash_mod.GOLD, cornerRadiusEnd=2).encode(x=alt.X("Limit band:N", sort=list(lim["Limit band"]), axis=alt.Axis(title=None, labelAngle=-30)),
                                                                                                                   y=alt.Y("Policies:Q", axis=alt.Axis(title="Policies")), tooltip=["Limit band:N", "Policies:Q", alt.Tooltip("TIV:Q", format=",.0f")])
                _chart(dash_mod._style(ch, 240))
            else:
                st.caption("No policies with this cover.")


def _dash_pipeline(df, total):
    mcol, sp = _measure_pick("dshl", split_opts=False)
    biz = dash_mod.DIMENSIONS["Business (new / renewal)"] if mcol not in _RATIO_MEASURES else None
    _chart_block(df, total, "Policy start month", mcol, biz, order=[str(c) for c in df["Start month"].cat.categories], title="Written - by policy start month (new and renewal)")
    _chart_block(df, total, "Policy expiry month", mcol, biz, order=[str(c) for c in df["Expiry month"].cat.categories], title="Renewals due - by policy expiry month")
    with st.expander("The numbers behind these charts"):
        for lab in ("Policy start month", "Policy expiry month"):
            st.markdown(f"**{lab}**")
            _tbl(dash_mod.summarize(df, dash_mod.DIMENSIONS[lab], total))


def _dash_conc(df, total):
    c = dash_mod.concentration(df)
    if not c:
        st.caption("Nothing to show for these filters.")
        return
    kpis([("Top 10 policies", f"{c['top10_policies']:.1f}%", "of TIV", ""), ("Largest location", money(c["top_location"]), "TIV", ""), ("Largest state", c["top_state"], f"{c['top_state_share']:.1f}% of TIV", ""),
          ("Top 5 states", f"{c['top5_states']:.1f}%", f"{c['states']} states in all", ""), ("Largest ZIP", c["top_zip"], money(c["top_zip_tiv"]), ""), ("State HHI", f"{c['hhi_states']:,.0f}", "0 = spread, 10,000 = one state", "")])
    a, b = st.columns(2, gap="large")
    with a:
        st.markdown("**Largest policies**")
        _tbl(dash_mod.policy_table(df, 25))
    with b:
        lvl = st.radio("Largest", ["ZIP", "City", "County"], horizontal=True, key="dshk_lvl")
        _tbl(dash_mod.place_table(df, lvl, 25))
    st.markdown("**Largest locations**")
    _tbl(dash_mod.location_table(df, 25))


def _collapse(df, col, measure, keep):
    """Keep the `keep` largest categories of a column and call the rest 'All others'."""
    c = df[col].astype(str)
    top = df.groupby(col, observed=True)[measure if measure in dash_mod.SUMMED else "TIV"].sum().nlargest(keep).index.astype(str)
    return df.assign(**{col: pd.Categorical(c.where(c.isin(top), "All others"))})


def _dash_explorer(df, total):
    labels = list(dash_mod.DIMENSIONS)
    a, b, c = st.columns(3)
    rl = a.selectbox("Rows", labels, index=labels.index("Profit centre"), key="dshe_r")
    cl = b.selectbox("Columns", ["None"] + labels, index=1 + labels.index("Year built"), key="dshe_c")
    ml = c.selectbox("Measure", [k for k, v in DASH_MEASURES.items() if v not in _RATIO_MEASURES], key="dshe_m")
    mcol = DASH_MEASURES[ml]
    rc, cc = dash_mod.DIMENSIONS[rl], (dash_mod.DIMENSIONS[cl] if cl != "None" else None)
    if cc == rc:
        st.info("Choose two different fields.")
        return
    x = df
    if rc not in dash_mod.CATEGORICAL_ORDER_NUMERIC and df[rc].nunique() > 40:
        x = _collapse(x, rc, mcol, 40)
        st.caption("The 40 largest rows are shown; the rest are 'All others'.")
    if cc and cc not in dash_mod.CATEGORICAL_ORDER_NUMERIC and df[cc].nunique() > 14:
        x = _collapse(x, cc, mcol, 14)
        st.caption("The 14 largest columns are shown; the rest are 'All others'.")
    pv = dash_mod.pivot(x, rc, cc, mcol)
    if cc:
        _chart(dash_mod.heat_chart(pv, rc, mcol, max(240, 26 * len(pv))))
    num = [c_ for c_ in pv.columns if c_ != rc]
    fmt = "{:,.0f}" if mcol in ("Locations", "Policies") else "${:,.0f}"
    show_df(pv.style.format({c_: fmt for c_ in num}))
    st.download_button("Download this table (CSV)", pv.to_csv(index=False).encode("utf-8"), "edw_dashboard_pivot.csv", "text/csv", key="dshe_dl")


def _dash_data(df, d, f):
    ss = st.session_state
    raw = ss.edw_raw
    st.markdown(f"**{len(df):,} locations** match the filters. The first 1,000 are shown (largest TIV first).")
    cols = ["Row", "Policy", "Insured", "Address", "City", "State", "ZIP", "Profit centre", "Product", "Business", "Year built", "Stories", "Floor area", "TIV", "Premium"]
    t = df.nlargest(1000, "TIV")[cols].copy()
    for c in ("City", "State", "ZIP", "Profit centre", "Product", "Business", "Year built", "Stories", "Floor area"):
        t[c] = t[c].astype(str)
    _tbl(t.rename(columns={"Row": "EDW file row"}))
    key = (ss.get("edw_sig"), dash_mod.describe_filters(f), len(df), float(df["TIV"].sum()))
    ca, cb = st.columns(2)
    with ca:
        st.markdown("**Filtered rows - the EDW file's own columns (CSV)**")
        if ss.get("dsh_csv", (None,))[0] != key:
            if st.button("Prepare the CSV", key="dsh_csv_go"):
                with st.spinner("Writing the rows..."):
                    ss.dsh_csv = (key, raw.loc[df.index].to_csv(index=False).encode("utf-8"))
                st.rerun()
        else:
            st.download_button("Download the filtered rows (CSV)", ss.dsh_csv[1], "edw_filtered_rows.csv", "text/csv", key="dsh_csv_dl")
    with cb:
        st.markdown("**Every table on this dashboard (Excel)**")
        if ss.get("dsh_xlsx", (None,))[0] != key:
            if st.button("Build the workbook", key="dsh_x_go"):
                with st.spinner("Building the workbook..."):
                    tabs = dash_mod.summary_tables(df, dash_mod.describe_filters(f))
                    ss.dsh_xlsx = (key, write_xlsx([sheet_from_df(n_[:31], t_, autofilter=len(t_) > 0) for n_, t_ in tabs.items()]))
                st.rerun()
        else:
            st.download_button("Download the dashboard workbook (.xlsx)", ss.dsh_xlsx[1], "EDW_Exposure_Dashboard.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="dsh_x_dl")


@_fragment
def _edw_dashboard():
    """Filters and charts rerun on their own (a fragment), so moving a filter does not re-run the other tabs."""
    ss = st.session_state
    d = _edw_dash_data()
    if d is None:
        st.markdown('<p class="note">Load the EDW rollup in step 1.</p>', unsafe_allow_html=True)
        return
    f = _dash_filters(d)
    df = d[dash_mod.filter_mask(d, f)]
    txt = dash_mod.describe_filters(f)
    st.markdown(f'<p class="note">{"<b>Filters:</b> " + txt if txt else "No filters - the whole file."}</p>', unsafe_allow_html=True)
    if not len(df):
        banner("No locations match these filters.", "warn")
        return
    _dash_kpis(df, d)
    sel = None
    if hasattr(st, "segmented_control"):
        sel = st.segmented_control("View", DASH_VIEWS, default="Map", key="dsh_view", label_visibility="collapsed")
    else:
        sel = st.radio("View", DASH_VIEWS, horizontal=True, key="dsh_view", label_visibility="collapsed")
    sel = sel or "Map"
    total = float(df["TIV"].sum())
    if sel == "Map":
        _dash_map(df)
    elif sel == "Exposure profile":
        _dash_profile(df, total)
    elif sel == "Portfolio mix":
        _dash_mix(df, total)
    elif sel == "Perils & terms":
        _dash_perils(df, total)
    elif sel == "Pipeline":
        _dash_pipeline(df, total)
    elif sel == "Concentrations":
        _dash_conc(df, total)
    elif sel == "Explorer":
        _dash_explorer(df, total)
    else:
        _dash_data(df, d, f)


def _edw_tab_dashboard():
    banner("The exposure dashboard is now the <b>Exposure</b> page: map with H3 hexagons, hazards, accumulation, data quality, underwriting actions and month-on-month comparison, "
           "for this rollup or the full EDW extract.", "info")
    if st.button("Open this file in Exposure", type="primary", key="edw_to_xui", disabled=st.session_state.get("edw_raw") is None):
        st.session_state.page = "Exposure"
        st.rerun()
    if st.session_state.get("edw_raw") is None:
        st.markdown('<p class="note">Load the EDW rollup in step 1 first, or open Exposure and load any extract there.</p>', unsafe_allow_html=True)


def _xui_edw_source():
    """The rollup loaded on AmTrust EDW (minus rows deleted on Review & fix), for the Exposure page."""
    ss = st.session_state
    if ss.get("edw_raw") is None:
        return None
    ex_rows = _edw_excl()
    sig = f"edw-{ss.get('edw_sig', '')}-{hashlib.md5(json.dumps(sorted(ex_rows), default=str).encode()).hexdigest()[:8]}"
    return ss.get("edw_name", "EDW rollup"), _edw_raw_used(), sig


def page_exposure():
    st.markdown("##### Property exposure")
    if xui is None:
        st.error(f"The exposure dashboard could not be loaded ({XUI_IMPORT_ERROR}). Put edw_exposure.py, edw_exposure_ui.py and edw_geo.npz next to app.py and redeploy.")
        return
    xui.run(embedded=True, edw_source=_xui_edw_source())


# ---- the page -----------------------------------------------------------------------------------------------------------------
def page_edw():
    ss = st.session_state
    st.markdown("##### AmTrust EDW to RMS")
    if edw_mod is None:
        st.error(f"The EDW engine could not be loaded ({EDW_IMPORT_ERROR}). Put edw_transform_v3_1_0.py next to app.py and redeploy.")
        return
    show_flash()
    st.markdown('<p class="note">The quarterly EDW rollup in, RMS LOC and ACC files out - the EDW_Data_Cleansing.py rules, with the lookups kept here and the result reconciled back to the EDW - and an exposure dashboard of the same file. '
                'This is separate from the SOV flow: the SOV pages and accounts are untouched.</p>', unsafe_allow_html=True)
    steps = ["1  Load & transform", "2  Dashboard", "3  Lookups", "4  Review & fix", "5  Reconcile", "6  Export"]
    if hasattr(st, "segmented_control"):
        step = st.segmented_control("Step", steps, default=steps[0], key="edw_step", label_visibility="collapsed")
    else:
        step = st.radio("Step", steps, horizontal=True, key="edw_step", label_visibility="collapsed")
    step = step or steps[0]                       # only the chosen step runs, so the map is not rebuilt every time something is clicked elsewhere
    {steps[0]: _edw_tab_load, steps[1]: _edw_tab_dashboard, steps[2]: _edw_tab_lookups, steps[3]: _edw_tab_review, steps[4]: _edw_tab_recon, steps[5]: _edw_tab_export}[step]()


# ---- main -------------------------------------------------------------------------------------------------------------
def main():
    st.set_page_config(page_title=APP_TITLE, layout="wide", initial_sidebar_state="collapsed")
    st.markdown(CSS, unsafe_allow_html=True)
    init_state()
    header()
    nav()
    ss = st.session_state
    page = ss.page
    if page not in ("Upload", "Library", "Instructions", "Rules", "EDW", "Exposure") and ss.raw is None:
        page = "Upload"
    try:
        {"Upload": page_upload, "Review": page_review, "Check": page_check, "Export": page_export,
         "Rules": page_rules, "Instructions": page_instructions, "Library": page_library, "EDW": page_edw, "Exposure": page_exposure}[page]()
    except st.errors.StreamlitAPIException:
        raise
    except Exception as e:  # keep the app usable and show something actionable
        st.error(f"Something went wrong on this page: {e}")
        with st.expander("Details"):
            import traceback
            st.code(traceback.format_exc())
    finally:
        try:
            sync_rules()                                   # whatever changed in this run is on the account before the next one starts
        except Exception:
            pass


# ----------------------------------------------------------------------------------------------------------------------
# Embedded reference data (from your Repository workbook) - do not edit
# ----------------------------------------------------------------------------------------------------------------------
_SEED_B64 = (
    "eNqlXXtz2ziS/yqs/LGbqYsvot7KXW2VXpYd6zWSbE+yt7VFSbDEMUVq+LBH2brvfv0Cxafs3FZNDYL+NUCg0Wh0t0noXx82nvPPg3X88OXvf/"
    "8w9xx7c5qu/Q+fPnT7/elqej/58I9Pf/9wbfsHoFGBdWYcPj2pTWi/qIEVKoBv3Y06/nOggo1vH0Pbc5O8fx5t30KiMAMhx/pwOwVk7G2I0Zha"
    "B2VsMzwTb6ucbzjCb8ry15HthDmeH/ZxA2zAM/eC0HKw8s+Zb+9s13KI49YNulvsZBn6SoW5kQDet8MTMGBRBC9Dag2TyaH3r7OnDaBckgx8b4"
    "ezwRHpf55lY0yjw1rlhB6L17go37NkjQuiRWFdlNmD5UTYuAfo1nZ3BhFMwrrbra+CoFxcl2R1QVDf7eOFNRLhgBiMdyiYAbO+JACZg1k+CRpj"
    "6Vh5lEb/sl7xWHIrafnh/o/IelYwyo0TBdjpp2IybTfH87Yp1iwFuR5td2vcWLaT4iyiIvfYPti4ElwiZaC2EejX2sEJJSqIoY5sN26I4pp6hv"
    "dkaL0Icpqjnp62l9Zn47lB6GPvNMB+omokeFnVTlpBLyorDc8s0db18Wjyc0LlhknEOyrX8cJ8w6r0GtjuhtDbZDPbdQ6Wn+uTGzneGqU668lc"
    "I5e3Av0jJ4utomFnpP0Ka2ZeWLu+dzgefXUg86EOdiRWWP6dpva9F+VbO2UUwP/4hKsR2/trn20ST/PefXa9V1yiCusXqFwMTqzAc32cGU97oW"
    "z3yfM3agtbwt34ihSgJhtJKQdqdWnpRk/WJox8tf088da2o4wbj57bkAG7LyBUmCzsr55vb3cqMD7+d6NSMZ5CIzhabvCL8WqHe2MSOaF9hPZL"
    "+0AFYtBP8yf7wWW03ciLAhiQC1s23NtosFsy4N89/9zB31IdAFdbpLVV/s6HZd4ac/uoHNtVOJYOL42mGFZojHyLjIZZ0eMkeYG1OmAL0zwbiS"
    "fbcQwLulx4m2eqaCYWe9dxohdYSmMVua5yCGGhY4MklYXfj0LjLwapRBJs5KYwtv+I7K2xDD3SnZXlPhNnM8e5BHkVMLLsZi7M9mKH7QxfSXcs"
    "xqGjXsC0lPZWraTZijursoAXsLF8z9oaH1e+BcJCMffUFpe0ytK9sXf7V+tEbUSqkasJ9ZjFuHW3EdgwG/RM9oXR39sHVzFno5AzXvYka7OQlT"
    "ZQio+l2/ctVrJq+6zxJ1DW5SkIFelJtZPfCx//26xUQINBTBt4wAZIIAE3ONgBmhgQrgvC8l6Vjz3UKold8PFvP9WUBd1DKW+sIEwgLODZOlD+"
    "CzsrZ4xFPXt6Cvaen+xOdNiCSVC9cd4oxkKFlu2iBV/SaQLmBTdrFUeL8sRlrbF4H0E3/CcfNn2CF+GWmLLA3qKwYHJDULPjASoIt/W47I1KI7"
    "F2aqEk0boIUG32lptHzfOSr4AFzI+3Oxlja51mY4GBsG03+ARCjzbPUHZt/+iIEtRZbt0o9A5kVgPjypiD6HDREa8X4ANlOSzdOktzrkLf2+zh"
    "gMCRXlsbG8yhzQ9o6mniLI05rktC1eosvqkF8oSmIyvING+LS+SHn2/gJAd1SuMsxRtlvZyS2p9ialTEe9ntw3ImOaPsPxWeWA2W3chzngw6h3"
    "F/OhGe0w2WWc+zQpAmuPGw8oZlrLU38HFi+eDMofI06knWiQequf1kjMGHNEJYWKPahFPhk3HwwNoge+Nd7AEYIeRuFnFXm1fNSrrX1mU+3V27"
    "iG3nK9R8fn624857W8gjmhXtmsL2Te06BM3EKqHfYMSuRTeLLMNoazxaDp9E3VxLdK3FNlsHYqmWdsHHORzVYM7JEluw1A/KVRRNmd1aQsNWtg"
    "RZZi9HPQ+3Z5aA/Kh71z87Ptr237p4UlNr2bW5diFsv63he94TsvXNErYnB9yFmKu0s70VbvZnPp7lo7KejYSb1pUDbL1GTwlsgEqhOrLz1orq"
    "VTno8/NDuJdH0bWAbt1Utz0zz8iHcpKp4Fnx6dhzvE1qHr1anptXvG+9QMBJikCM9TeeDebvEeW3gIBtawxs67gHP4GPzV5LXFfW6vPJjmA/6/"
    "ImMVMfuE9wFqahatJ15rUD46mOaXWoDsw8n+O9GoEDAUuWt6DPpNZUB7U8Q1phqgN9rgbhle1ewYEC51uBQ2883q5ujP5s2l8MV0NjMZtdG4Nh"
    "/w5PwG5ZFAC2BI8wA0/VgCwFa+7HRX+yuKZTWXSvqHFCy89mxLBdmIIy7o9H3AgQCrN70BWHmnrmRss9xIyxdamJVicYLm/gmliMoqGduybGur"
    "gWT0+wvfBow0VYOtaa0MY5EAL/u6i7j8tF/xcDIzsvsPXMqW0zHSXMbQhZbUJaaeQaBg1drqI1dNe/XrFw+SiAmIM2xxgdXohC7R0q56L/Pil0"
    "dHxJXtxPqkYv1bhYHYjPTDOWrKFYixzbG3MQs7GynfAqOhKlnupoDm6Ug4eMj6PS69pryGHzdF7NXrNUKUgMj7PZwJgtjMlw1R2nZdEvbZk/Fm"
    "p98zJ3cp/XxLjMbAdki6bHB18IdC3tz83BWQzZl+MdizEROE8+e3BNWavocOQznVxzhvrpQJZoA+2UxhHA54GNHtk6Ip9+Ga2DRB+t7hv8Y91z"
    "iwdy7QETOHeRSg691Re938HJLqnOBMqDujltfU+JR56Eh3EKBfN/GCwlRtjW7skfEQgRJJ7wZgnvZyOIjAvbPQdmn/uWv/OMG/BdQGI7gmVaOJ"
    "9Mw37CQrCVK99S9W6CuXBDgePKxrUuxlV4i/dUXexihunyjqqLbUSdhAFQ3OOc4Ci26KA9T4R4ea8NN+9gbVwwWMz7rtE1cwJ93zFSF7PK/uUE"
    "wkrqr5clnkfcM4uxd42zVy1e+HIjUu8XzyxlPOp9s5graTTqYjTmkXNEU2EdySFuVFL6xQNtVHoSVLmszI2KbENF+hezDYriWQrKZPfjpvQOhw"
    "hjYckBN8QHTyzOEp4CJ6nY4Ya4rwmGgRetkwy9i9lFmrwHLurKVlcD75W2e6P7dpt0A37Ifm3FiU/m1wlM7vCrZ6NEMinSTK6zG6df8c8GwYcv"
    "//pgfvgS52Ar8O9zBrYKtXN/NagVJ1zrgOh0a4PalCZbmwD/+6nW1k/1UpZobdNQL6dZOySQ4iSridIqzrGaPMB0hhXF+UZ+FWVclF1FCWdzqy"
    "jpksxqMzPqsjRoK8NXkgZFQb2dU+2kuEqSoCiyN/OpZpKppCMU5qVcKkoymUklCZ7zqA2B38qiNgv4CnOorQLGfAYVJXnOn3a0Gqezp7VKVr1/"
    "Mndqxor9k5lTFGpR3hSFWZw1RbEW5ExJN+OMaVMr/vvypSjK0mxpm6xQSa60w6PJZkrronWFeVISVkmWtKoX9VKOFIVzMUOKMirPjzZyaCI7ip"
    "K7lBtt8cSKM6MoqvK8KMqqNCvaQIm9kRNFwb2REaUDROdDUU6F2VCUz7tyoY0z49uZ0OY7mHXispXnLciCti9x6a46eaZLGdBm5X38Ov9Jh3Vh"
    "9hMcnS/FuU8zDWRSn9U0mk981kqav5H27MUalMh5mhliIuVZLYTelfDsY7dvpjurhUzpZGetuKN05goFnctzmnS+lKQ58dFxkrNHh25JhtPMgs"
    "UJzmqWLZ/erOV6Kk9u1rO8xanN1sWnXkps9slDLMxqmmm3Mp25/FKY0hyYZ8f0QkKzmuUqTWfWspzpZGY9C6cVotal0+7fyWOaxb71u9KYlZK2"
    "P5fFJH+qPIVZS8Nvpe7qJWPKpC8bdNIXJy+bOqj46dRlK+l8JxKX7SS9OG2J1vvfSlri5v7/ZizNRNsLCctqkq0sXVkrYnpr7HWyfudUZSPRSU"
    "miskmHQyJN2S9Z+TdzlGVboChFWb3Em8o1NHFvvj89icuXSU7ihApTk4Nk9CeJxi8/kZbsXeQ+JyVxACUpyQFpdHFCcojnaUk6sk0WqyQZ2cvO"
    "q92nRS5JTna6aXc942X2dMRTlJikqeXTkt1467+dkzRj3rdSktUzZ1lCspZneSvhVxej8p4M45f3pSKbpUboJxKRrYwM35mG7MXO3jkHaaZpiR"
    "RktQh51/j6RUt8KftoFs0nk3ysFvEkzQHmGL/kE4+987LrfGKfIpc46UgbLZ1yJH+7KOFI+7oo3ciOY3mysZeGM6nG7oXEWnGesfdWiwT7/376"
    "4G028TuZ3Xl3sZoMp6s4j9idy7//8elDoM6cuEqj4WyCb5pnXt1MQNd6Efi5R8sH4ZMtMi+z4qQS3NUs9419TPTLzp0Th3nNL2bV+Fht/mfD2K"
    "rdL/G7oW90kA7Acn3Us32MLFyonxlG431dvDGQZrYXMSi7nx5P66d6emNY7WxnmHXllrIPKxemv8ctdbTRv/6YelCtIv1XL7SOWAe5gzd4MRyQ"
    "B1m0E88SMivGOx52UFvM00ofaxW+KkVtMX6ulXeBOrcQX6Zc/fODiiVsXlyujzIuONhT4ihcm3TLs/DPzMvxbD782TU6j3D5bVliGxjhkwNP4n"
    "CPpzbpmfoTvHoY1hO4nujdBAVdFjbc4FFsOZmm1UxTfO8evVyeDcgpYFN8hEP5oA5r9Fe4v10UhpLT/P/2gSbs3E090432XT9vHOtEB1qQsg/M"
    "RcdCsLeeVZDa94xOPf8Aogj2PIKPjcbhuE9v60uMsrXhwHK3mMN5pfX0yY+yQJwpteGOdA8+pejhlCeVuAqOCqr4IUH8DvpPtHnHOMxKifgM+j"
    "MKbJkTqQCRAghJcGEgJA/R4cGPZVAzwE+2eNWe8KB99fxnWr/Ih5NS/VKqakGsah+3avNMXWDtYG0Vfpyy8Xw/2tHsDroBHFvYtwe+lv9qBwoX"
    "8Zhh+KVAQ5exMl1pZSrQwQKuT8YaZom6vy2S1zqK47t6sY5Rl0GB8ixoZrHumGZFtKz9LkbxuB8XKdXojoYl1oGRaqVa00UWMU1d5JCqLnJIXR"
    "c5pKGLHNLURQ5p6SKLVGq6SCM85GruIdxPVi5mp1PRRQ6p6iKHNHWRQzq6yI23ooscUtdFDmnoIoc0dZGTWFsXOaRTLAOQVkUXOcTURQ6p6iKH"
    "1HWRG3X16tJ0q43itQN51nWRQxq6yCFtXeSGYeoiP0BdZHtr13WRQxq6yCEtXWSQNo+6XTBqUmsqsohZ00UWqVZ1kUMausghTV1kkVpFFzmkqo"
    "scUtNFDmnpIovUK7rIIQ1d5JCOLrJIo6KLHGLqIodUdZFDarrIIXVd5JCGLnJIWxc5pKOLLNKs6CKHmLrIIVVd5JCaLnJIXRc5pKGLHNLURQ5p"
    "6SKHtHWRRVoVXeQQUxc5pKqLHFLTRQ6p6yKHNHSRQ1q6yCFtXeSQji5y9qCiixxi6iKHVHWRQ2q6yCFNXeSQti5ySEcXOTtq6iKH1HSRQ1q6yF"
    "nYli5ySFsXOaSji9yRVtFFDqnpIjO2SrFLo12d3NpUi58tzkzuABaHJXe61YpP5Xqxe9Mo9oeaxQ5Uq9jjahdLoFPsuU27hc5hpX51XoDsEzDE"
    "/mKULwPiRvmpquESL0fDJRqj4RK1EbjMtRS43POpVIy/GLEeFbhtZvOTcXZQs/3XGhXtmuShRrVkf9QabQ3lNAUeVSnWxXql1qgWrwBC7TKo3u"
    "qUQe1aq3ifANSslkF8zhQoV92sNMqhdqMMMuvVUqhVCtV0dFLLQ/VGKdSplUH1ammrer1ZBjXEeS6CaqXParRLoaYoQG6nA9Qxy6BWtVMKNUo7"
    "bNdLW7FvUgzppcxB1UqtXmy9AOo0yiDTLIeq7TKoWimHWuVQu1UG1ZpmGVSvlVgYgJqNMqhRN8uhC61apVCjvJWech5qShSXgypXjeIDCwADL+"
    "8ISuHLKDc2SsNKs2JM1WuxWQqUMlwvVEHxWjSuoDF3Xy3WQowgry7GjI2ri9F986rct0HSfxnlKQDGL8WYgpcch4hflYe1BJenGbDF1cUsRIUe"
    "Xp6LMAkvybogflU+Nw1f6P3qYrqDEgelzzbRSSk7yrU6FYTHNVMXOaSti1wI2tRFLphr6iKHtHSRC4s6usiFEU1d5LNy5HiU53laV7vToSxvZq"
    "IalKWCamAD68X5sFq9VakU7xvwdZqlvk5dhFzg67T0TsvOAcytRLm5XVRrNqrNYh2utaqNVrH+1Vra0uW0B6FaOVQvgdo1cWhy2lprt2RtcsEB"
    "Qp0SqFORgz/n6NY69XqJk1uDkLFe5hSa5e5do14v9eEqnTK/qtoqdYOa9UrpwV8pPcJr2qFpFkBmOVQth2rlUL0cKj07W/p0zy4KqLWkEfMxHU"
    "DVMqhdM4vNVB28p1bxqVivN5ql2dYKWv3qhfP06lKu1qxdaF0p7/Q/SqLljtnQRc6kNnSRN2gUal2YRPPCJJrxsV+sgZvI9/G1khNfjWeWeg2p"
    "PxLprABD/1H+p6G5c+I/5dBXX/jePb5jRa94PO3wmwf80xreFHdN7f8nqlQ2DQf/fn0bYIGP7f4mtz5ZwbNl6K89EBjPBFlDTxZRhLBTPhEG35"
    "lwUPjSk2ssrYNHjEumu1vP94kwEMLOc6g+S9RTD53GSGQ7zHsrlNDyNyE8B2m/apq9iyx+ox0vctsSOGKQuFOdL6Rzf4ffl7jEvBDSQckkJ0KI"
    "6Iu87qPccBOEvgUystPDvZ8lYe7g/kxiwooJP5S/tuzfeUVYcj1rbx3oTbveUhPwYxMk3AjBwVksVeq5veVMUNADa6sCfBuiNxAaPGbrUac9oZ"
    "zwL5h963BUm71KddSXjpRj+RG1+aYJO77ZrTfUBPsHNZGhg7xonF+l6h9Y/D0WYG8fsfL1VnINjGO/kDx68kgvAInT2t0o/4faeS+8JL2u4GHw"
    "ajHlUSjRiwpFd5H8IHdBWT/o+4neIlFPzVIWvufboR3QV1w2qOtso+D/K+UD2aOXz281X+QqfK24N+V65OwsXszeSCj+M4zWuLYCD6nXmhpB13"
    "S7n9x/cVh7W2p4d6Mpyvf4lsJJfPcUCa7fTdSTw+/LdulbR2U8KJ++Quw/6Bs2jjgXUBDiXAr1dADieZfffZMPa13UU6P7xBt2oY7R2qHvJfs8"
    "hf7eQtGuBlKz6erG/lhXaT3603M1NVDZvf29D6YHFPu8Vv3f5MvujRckxtXX39073mFNchKF7HsHzyclvpvob8J3KOr+6FyNxw+DQEgG7XnPyU"
    "fcCRWMobFg+9FnTemjRXyq41ecf7198WyehCydj9/hIPONMLNB6PP27p+OvF/6ItkfsLVS8vwuN2C6B8t/RmPJ4xj8bq+9iF5aH/DWGXgH2+Vx"
    "DSYpSmqBBjO5miwIZf2Soh+Kjgw3EWx+PGyGLNrh7nTEL9mGo3M11XAkDR0w386LNF6ydg3/iCzYGvjt1yiyXdKxEdveIWwanwhDls8wCD02oU"
    "O2GMNwb3tHprANuLZA91Viba5nQneeM8fS9Z0gvkEzToz4WqZ6bf+OUrz+KjVXVO2aF/Dal9dKrhdSVy4sEcyDjcroOkmee87JVQGNdp5ClrBa"
    "e+WfDQW/x7xippG1ps086p6rycGOZLAjS/R7xEs8Up6/Y8JQCD5sWTRCAyHsZZxsOEb2GnZuSH7E6FbuM1CKZjhaxHUthNFYk8S6jHhzjEA9lO"
    "NFR2o31zQ09KN7XQvVwaKzd7QSEsw/UDi40UgoWhumifrV2g4CK0Lyo5CdJzx6JupPe4O7dzST6UcnmR1vnxvLpi1xs9J3Y/laG+iEmGy2+Ell"
    "UkNuuKcbz91GPp2hN1NN2Rl3Hr3ce8NqdBO5YMBx/Dc8yduNEkHdLuW6ZTbTt9Nzld7q39D35ejEJVb1VgwdsHlaa25ZwLc+nXq3C137A2u/Si"
    "1+Kq8xzAaPY2PCbSZC9C362v6W1/A2tMjPu2XZfAWPga3F14kQjtT86/xc/XwHA00ZiK93POSvyueV/DqUiwX8LTdn/M76YT3vxXG8YyN2p9wT"
    "nWHc5M727bVF63XHmkhPwyoP4S56tegm4DtWg7uTvzv90H2yBo0tz5gr7+iovwbGQB28DX7lsElavLHcnGKF7DiM2SiNFTiktOnGcoOGCrxwj+"
    "o1Xsq1GWvxUMcLTaAJjL9JFYx1qNwgVOTDjG+FHO4j8XXHLOxx9KeCIzzyUZnG93K3w4Z0fDLTVbUVyze5E9LW2lnBhjbrZCQ0x3pFkU0e4/qJ"
    "NWfyTVO29gsZl8mDplCLsa6FxL6Sqh/s8UvN85aY3GgEVBY/6UDar0KLwHjJ5CaLBM2mY2yi53byQrr24Zs8RW3tEAyf5aKvlNCnyVCmr7f25L"
    "dEPcX5m3DaGz/eLdcToW23sAWyJn4ijtjEc7beCw15IATX4qf1dR1CCJ7UVFPwzdCdT1zDmBbgJFAnJ0uh+d6Gu5IrO7wfaKNFaqz4E7BSB17F"
    "idxEebDZjk+7QgCfD6ss0qk60ncV07lU8ejQyzMdZ4kGRjAOv5HXnQr6Cp66E6vUtB+TvytLzMeUhzcFO+BbEAEh6VZIO/ruYTo8V7mfUZKQFP"
    "ZUhD21aepT1oSp5z95zvPZg5teazq+6Zc2LlOJRwB8tdC4TJP1FOeMkdmBjIEcB3PrWceq8zuhOLTJ5o+6qvC7H9vKnsPzpTC4YBex3pX6EQJD"
    "lFp8VM1HgpDIcJTzb3I/KS3hnEU2B5/XPh7l+6j5jdxRFW4s26cBTvU17CyX+Ti+gzTa0eLPV3IFjvJDD11O1LI5K8ivFh/hv+rb7SKXPyBZDO"
    "WO5YNsUolZFlGQCToX90nENa7VVr4QI5AxiJzo2F+w/JYWXh/Tw2sa0OdVHUcdUAK9cQK+UY6iQ3l5k6De2WGIiroFab7Y5JFPE/A42rDB7CeI"
    "cxvWSPHJjTvKobHNJwmWB5s+qyKeFQSl7KmI1B/izvhom8ylzvmFx6VUXYMuEED5LnXnnrHCT2Cw3zlgG5tcneVK4GhrG13f4k28lFuJ0GDQ0i"
    "1lahCq8yLIk9QJAmfZqEsZHM7RMsbKo7d3lyJJGzyNIy/UkhVu6YAJe+bn3cUUSTcsedsuMQDykhHbsifAQfIKssXIHZUAAKjfu0kqJ2KSyrLs"
    "ppplVGmZ6lR8UhIdfj7GVJDy9tUGR/g8ttEy0So++1nBl0fOXwyFx7eNseU+k4rI7MP/hGUDVVTIt/wtQcRzC5ebTc0yYs9kOZAq3hVBH6ct5V"
    "kvlrNGTxFH/JW04cSdckywfMVMAG/T5XchwW4hlmGinpKJHGzLVzv8wXYawznZEicftxwqUNJTWX6Tm+/sVxrx6lHqv9uxYVt91bfj/ZAdvuIh"
    "rfaWHuTqRt/H6vlXaPFwQCvWrJVH8e9qJLVnxRZydScEUDyszuRCPDCWW4tFs/LWFjdelYFJCax0H2Cb+LReTYXgP5PvuFrEdcyb6RlOYmpAXf"
    "fBUU2F+6u+cMDC0djZz7nfibW658ndP2MSDIdy35ULV21865zEPjzgb5HwkTlMonew9bYeRTK9AnpyhvfiDAsH/RwHdni/zJPBgrmeb8yi0Dnh"
    "BwHn2chPb9z7kZwn96wG9z/WKl72++/y2ycuxFU454d7IYQU4cvvmjzwRPGGjR9gL1EYD8M0KTmBB1HSB1uFLkVvD9MkIcU71bywu2MTY3y8X+"
    "L7/Q+3RaBkyhAfyfWEjmPzql5HYUTHxOO13ApcmJF4FMtD8P3yMzg19pPnu2kL9Hh/5sIge2ntLUoZD2/kR2UOtF2/sTC+6zD6+0R+3uWwttav"
    "2NP3R0nT+OCfU6ZIZw1dizM7vV915BGco4v7ZVcWHr99ZEWgDDolxFHJ7nSCfM0ehk6D+8+WG1DgGSeR7R8eZ5W/SxpOTzmR3gNL71tbL5nqcl"
    "38FZ5NhO5pn7cofi5OSVvPiWTKg75klCCQsGhCkim4hh5t2j/X42xyoSvhNQRkFF/zat96rxSyMnq7tSh60hEsrLTr0UmvI1CKhhPh8Z2e+d1S"
    "B4hhtHk+nTONYy9C20GNxvpOvCCwNvsoUCF97qn9bgjMxfxpJ182v/be4fCxd+wH3OoLA12M+ZJuvx0EEKbZibgMP7yH/8CVS3r9bsiDkiiK3d"
    "m+5UMU4Sb9baIPrGd+ynQgXvjaF7XQDjZ4mDfW4RjsWcemNzE5jrSnX2NaHC1NJZ5QL5yemT7EPN88yhdOWZCzvY38M+539uzAWpEazlgvZ77a"
    "kXc1W4gz67rByXmRM0bc4cXe26qzL7+4TRzgiclr14bo8eTl/F0plHqgVOJAUH+SGqz4EL8PLTQZ96uESaFRxNbNBycHtfxhJVaFPiQK+WeF5D"
    "5GO8Cf8yFH4PH2bEIS3T2ysB5PmCfFyPzxG21fa7321QttX5j+gTw6B0Pq0Ns86x8K+kA3JPLthkLaZGlP9Ftk9AEZ3874guu4xwuMqP67elUO"
    "5ZPoXxBxERU2DU6OSrXl3+450BjwK3r6KoyIB5QSXwlm7D15Bv8d6CAX4TAldIgUYsgmTfmWnBSb/0Td0QfsfnxBwnn0hyDf6Mhu8VGugiCaj3"
    "JIfNifEom/uYgiPYUz+ZBukxxBQJML6GZJrMO+RLUP6Q5AIoBtRwJfMEWUiOpOaERHIkTURL6DFYpPlMxAhFAI0SCT5NQwX3G/vOLvFFHtSWoJ"
    "8b7iPF7xQ37SwXBDClhJfPmGXPgH5jnleHGZBqA1Dn1sKB+WPlkH2zn9QqzVEtYDXph5JZzGZ6N7BIcZV53lha8frNQBgg/8vnLsbXe4ORDBtw"
    "/w5sYjXsEW2mEkNw/eePhzVMyDfyGnC/zoEsEtTw1fQHjce+CJQvydoLd4hHTNHd91qcDt9w2Im17sjeLxtPmn6J4UXYBiOZ/4LgW6lYX+YosP"
    "x++fU63wDZAbZTlsmFQapJe9hy7sB7xp8KDjx4Xa4HfK+res6H16CPOf9dzonVy+fuzaWvtyawM17YJBO6wdXmt64ZqvvLjMhwK9Ri1AaAD+H4"
    "Sa3gYnqp+I4uzHd9BkwGb81SlHyHjDixPk2Fr0NXn6DgoC2pnfOGNqhxYlBGOu5He66LW07g4mApoT+bx29KqD3H5B9SqtPNgoPdep5x5h3eQ3"
    "3OgNpRFeQsoCv4I4kQacXhp6W2kIAehOuZsTXtRyhBFm1o/eZR5uo815seiNKrnLkwkt+sqUL/9kCs63a7MNoDeKMf302aB7aVj1SS/iOyCZRj"
    "93dmbBaUIsa4e4O5ZgtoWO00veekPEOu0lRx33eDkbhUlQ2/nWcc8MtL7JO0CMjwtra3vM+8AbmV7g4d/Vw2tqYWWYjDPUQsROlL/R9p1e/tPY"
    "+epFxjq0csEGDALYBti8vLtx8tpKMAWnjheBgPGRadLL7HTj7tU1GZCzXbkyYtYA9dyDwcTLU69daAeT2tKfKqODgTGTMTs/j2wO2FE8XbQS6K"
    "uImIPWGc5mC0SvbRi9bNa3YA94QsA5d8E1VmlzQKMOjrCaDjPS6+Sz5c18YLzBbnxMhCKeS1b3H//7f+yLXLY="
)


main()
