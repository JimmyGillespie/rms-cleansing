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

# ----------------------------------------------------------------------------------------------------------------------
# Version control - keep APP_VERSION and CHANGELOG up to date with every change (newest first).
# The Instructions page, the review workbook, the export history and CHANGELOG.md are all fed from here.
# ----------------------------------------------------------------------------------------------------------------------
APP_VERSION = "2.4.0"
APP_DATE = "2026-11-30"
CHANGELOG = [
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
    "ded_mode": "column", "ded_fixed": 0.0, "sitelim_mode": "none", "limit_as_building": True,
    "value_mode": "sov", "fixed_value": 0.0,
    "use_default_codes": False, "default_con": "0", "default_occ": "0", "unknown_con": "0", "unknown_occ": "0",
    "premium_basis": "sum", "premium_abs": False,
    "locnum_mode": "auto", "locnum_prefix": "", "locname_mode": "sov", "userid1_from_extras": True, "userid1_max": 29, "userid1_parts": [],
    "loc_constants": {}, "acc_constants": {}, "lob_rule": {}, "acc_usertxt2_chars": 0, "acc_name_mode": "insured",
    "designcode_mode": "constant", "fill_down": [], "fix_territories": False,
    "cedant_name": "AmTrust", "cedant_id": "1", "blanket_limit": "1",
    "ss_ff": False, "ss_scope": "all", "copies_designcode": "0", "skip_checks": [],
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
    "currency": ("Currency", "Currency written on every value."), "country_default": ("Country when blank", "ISO2 country used when the SOV has none."),
    "dayfirst": ("Dates are day first", "Read text dates as dd/mm/yyyy (UK) instead of mm/dd/yyyy."), "date_out": ("Date format in the files", "Python date format."),
    "year_format": ("Year built written as", "'year' = 4-digit year, 'legacy' = 01/01/yyyy."), "unknown_year": ("Unknown year written as", "Used when year format is 'year'."),
    "year_cap": ("Cap year built at", "0 = no cap."), "strip_unit_words": ("Remove Suite / Unit / Floor words", "Only when address text is cleaned."),
    "address_clean": ("Address text", "'full' removes punctuation, 'light' keeps the text as it is."), "zip5": ("US ZIP to 5 digits", "Pads leading zeros, trims ZIP+4."),
    "peril_EQ": ("Model earthquake", ""), "peril_WS": ("Model windstorm", ""), "peril_TO": ("Model tornado / hail", ""), "peril_FL": ("Model flood", ""), "peril_FR": ("Model fire", ""),
    "blank_means_covered": ("Blank exclusion flag = covered", "If an exclusion column is blank the peril is covered."), "bi_months": ("BI period of indemnity (months)", ""),
    "uncovered_zeros": ("Zero-fill uncovered perils", "Uncovered perils still get CV2 / CV3 = 0, POI and combined deductible filled (as in the DOL files)."),
    "ded_mode": ("Site deductible from", "'column' = SOV deductible, 'fixed' = a fixed amount, 'none' = 0."), "ded_fixed": ("Fixed deductible", "Under 1 = a percentage."),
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
    "export_format": ("File format", "'csv' or 'txt' (tab separated)."), "export_layout": ("File layout", "'full', 'apd' or 'dol'."),
    "file_loc": ("LOC file name", "Tokens: {name} {period} {base} {ext}."), "file_acc": ("ACC file name", "Tokens: {name} {period} {base} {ext}."),
}


def fmt_value(v):
    if isinstance(v, bool):
        return "Yes" if v else "No"
    if isinstance(v, (dict, list)):
        return json.dumps(v, ensure_ascii=False) if v else "-"
    return str(v)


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
                         "export_layout": "apd", "file_loc": "locexp_{base}.txt", "file_acc": "accexp_{base}.txt", "designcode_mode": "wind_flood_policy", "ss_scope": "flood_policies",
                         "loc_constants": {**_AUTO_COMMON["loc_constants"], "EQSLINS": "1"}}},
    "DOL": {"description": "Dealers Open Lots (garage / dealer physical damage). One location per lot, value = the SOV limit in every peril, deductible = the last number of 'x/y', "
                           "cover from the Y/N exclusion columns, construction 44 / occupancy 0, location number = 1, 2, 3 across the file, location and account name = the insured name, "
                           "USERID1 = office_product_agent, DESIGNCODE 1 on the main rows of accounts with wind and flood and 0 on the copies, SS copies for policies with flood cover, FF copies for all.",
            "lob": "ComAuto_Programs", "columns": _DOL_COLS,
            "settings": {**_AUTO_COMMON, "limit_as_building": True, "ded_mode": "column", "locnum_mode": "global", "locname_mode": "insured", "designcode_mode": "wind_flood_policy",
                         "uncovered_zeros": True, "premium_abs": True, "acc_name_mode": "insured", "ss_scope": "flood_policies", "export_layout": "dol",
                         "acc_constants": {"USERDEF2": "AUI", "USERTXT1": "ASP_OpenLots"}, "skip_checks": ["Q35"],
                         "loc_constants": {**_AUTO_COMMON["loc_constants"]},
                         "userid1_parts": [{"col": "Uw Ofc"}, {"col": "Product Type"}, {"col": "Agt Group Name", "first_word": True}],
                         "file_loc": "LOC_{name}_FINAL.txt", "file_acc": "ACC_{name}_FINAL.txt"}},
    "Affordable Homes": {"description": "Affordable Homes (property programs). Built from your 202603 workbook and final files: values are building / contents / time element, earthquake and flood only for IM policies, "
                                        "wind and tornado where the wind column says included, fire always; construction text gives the RMS class (Frame 1, Masonry 2, mobile home and N/A 5A) and the occupancy; "
                                        "location number AUI + sequence; expiry = inception + 365 days; dd/mm/yyyy dates; 143-column LOC and 31-column ACC layouts. "
                                        "Mapped from the cleaned 'Source Data and Calcs' tab - map the raw bordereau value columns the first time you use one.",
                         "lob": "Property_Programs", "columns": _AFF_COLS,
                         "settings": {"use_default_codes": False, "limit_as_building": False, "ded_mode": "column", "locnum_mode": "global",
                                      "locnum_prefix": "AUI", "locname_mode": "locnum", "acc_name_mode": "policy", "address_clean": "light", "strip_unit_words": False,
                                      "year_format": "legacy", "unknown_year_offset": 3, "exp_default_days": 365, "bldgs_min": 0, "date_out": "%d/%m/%Y",
                                      "lob_perils": {"EQ": ["IM"], "FL": ["IM"]}, "excl_tokens": ["WIND EXCL."], "occ_from_con": True, "eqslins_mode": "occ_residential",
                                      "loc_text_copy": {"USERTXT1": "Construction Description"}, "ss_ff": True, "ss_scope": "flood_policies", "designcode_mode": "wind_flood_policy",
                                      "export_format": "txt", "export_layout": "aff", "file_loc": "loc_{base}_FINAL.txt", "file_acc": "acc_{base}_FINAL.txt", "skip_checks": ["Q29", "Q35"],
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
                             "no LOC currencies, site limit = value, SS and FF copies for every policy (all have flood). 87-column LOC and 28-column ACC layouts.",
              "lob": "ComAuto_Programs", "columns": _AVANT_COLS,
              "settings": {"use_default_codes": True, "default_con": "45", "default_occ": "0", "value_zero_default": 25000.0, "limit_as_building": False, "ded_mode": "column",
                           "ded_suffix_table": {"PD1": 1000, "PD2": 2500, "PD5": 5000, "PDX": 10000, "PD1-NY": 1000, "PD-NY": 1000, "PD2-NY": 1000, "NT": 1000, "EX": 1000, "MI": 1000, "NT-NY": 1000, "EX-NY": 1000},
                           "locnum_mode": "global", "locname_mode": "sov", "locname_star_fallback": True, "acc_name_mode": "first_locname", "city_digit_blank": True,
                           "address_clean": "light", "strip_unit_words": False, "zip5": False, "year_format": "legacy", "date_out": "%d/%m/%Y", "sitelim_mode": "tiv", "omit_cv23": True,
                           "loc_currency_blank": True, "loc_blank_cols": ["NUMBLDGS", "NUMSTORIES", "FLOORAREA"], "policynum_chars": 17, "copies_sitelim_zero": True, "acc_usertxt2_chars": 3, "blanket_limit": "",
                           "cedant_name": "Amtrust", "premium_basis": "sum", "designcode_mode": "wind_flood_policy", "ss_ff": True, "ss_scope": "flood_policies", "export_layout": "avant",
                           "export_format": "csv", "file_loc": "locexp_{base}.{ext}", "file_acc": "accexp_{base}.{ext}", "skip_checks": ["Q35"],
                           "loc_constants": {"USERID1": "AUI_10_Avant", "USERID2": "AMT_Auto", "USERTXT1": "Auto", "USERTXT2": "Auto"},
                           "acc_constants": {"USERDEF1": "ComAuto_Programs", "USERDEF2": "AUI", "USERTXT1": "Avant", "LOBNAME": "ComAuto_Programs"}}},
}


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


def detect_profile(columns, profiles: dict):
    """Which account does this SOV look like? -> (name, score) using the share of a profile's mapped headers found in the SOV."""
    have = {canon_key(c) for c in columns}
    best, score = "General", 0.0
    for name, p in profiles.items():
        keys = [k for k, e in p.get("columns", {}).items() if e.get("f") not in ("-", "", None)]
        if len(keys) < 4:
            continue
        sc = sum(1 for k in keys if k in have) / len(keys)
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


class Library:
    VERSION = 3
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
            if st_.get("ss_scope") == "flood_policies":
                st_["ss_scope"] = "wind_flood_policies"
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

    def save(self, merge: bool = True) -> bool:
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
        return self.get_profile(name)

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
        self.save()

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
# Reading the SOV
# ----------------------------------------------------------------------------------------------------------------------
def list_sheets(data: bytes, name: str):
    if name.lower().endswith((".csv", ".txt")):
        return ["(csv)"]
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
# The checks: one catalog feeds the QC, the Fix panel and the Instructions page, so they cannot drift apart.
#   fields  = what the user can edit for the affected rows (EDIT_FIELDS keys)
#   actions = one-click fixes   kinds: setting | exclude | set_field | expiry_plus_1y | fill_down | default_code | goto
# ----------------------------------------------------------------------------------------------------------------------
EDIT_FIELDS = {   # key -> (label, working-table column, kind)
    "ACCNTNUM": ("Policy", "ACCNTNUM", "text"), "LOCNUM": ("Loc no.", "LOCNUM", "text"),
    "Street_Description": ("Street", "Street (SOV)", "text"), "City_Description": ("City", "City (SOV)", "text"),
    "State_Description": ("State", "State (SOV)", "text"), "Postalcode_Original": ("ZIP", "ZIP (SOV)", "text"),
    "Country Description": ("Country", "Country (SOV)", "text"), "Lat": ("Latitude", "LAT", "num"), "Long": ("Longitude", "LON", "num"),
    "Building Value": ("Building", "Building", "num"), "Content Value": ("Contents", "Contents", "num"), "BI Value": ("BI", "BI", "num"),
    "Premium": ("Premium", "Premium", "num"),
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
    "Q14": ("Warning", "US ZIP is 5 digits", "A US ZIP code is not 5 digits.", "Type the 5-digit ZIP.", ["Postalcode_Original"], []),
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
    "Q27": ("Warning", "Premium not negative", "The premium is negative.", "Check the premium.", ["Premium"], []),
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
            "Add the suffix to the table under Assumptions (Deductible by policy suffix), then press Save to account.", [], [{"kind": "goto", "label": "Go to Review", "page": "Review"}]),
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


def build(raw: pd.DataFrame, mapping: dict, S: dict, project: dict, lib: Library, overrides: dict | None = None, edits: dict | None = None) -> dict:
    t0 = time.time()
    ov = overrides or {}
    S = {**DEFAULTS, **(S or {})}
    skip = set(S.get("skip_checks") or [])
    if "_id" not in raw.columns:
        raw = raw.assign(_id=np.arange(len(raw)))
    raw, mapping, edit_log, code_edits = apply_edits(raw, mapping, edits, S)
    n_raw = len(raw)

    # ---- 0. rows removed before anything else (user list, duplicates, totals, non-modellable) -------------------------
    W0 = combine_fields(raw, mapping)
    excl = parse_row_list(S.get("exclude_rows", ""))
    keep = ~raw["_row"].isin(excl)
    n_user_excluded = int((~keep).sum())
    removed = {"user": sorted(int(x) for x in raw.loc[~keep, "_row"]), "dups": [], "nonmod": [], "totals": []}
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
    W = combine_fields(R, mapping)
    blank = pd.Series([""] * n, index=R.index)

    def g(k):
        return W[k] if k in W and isinstance(W[k], pd.Series) else blank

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
    lnm = uniq_map(locname_raw, (lambda x: x.strip()) if light else clean_text)
    mode = S.get("locname_mode", "sov")
    if mode == "insured":
        ins = uniq_map(g("ACCNTNAME"), lambda x: _WS.sub(" ", strip_accents(x)).strip())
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
        locname = locname.where(~star, acc + locnum)
    locname = locname.str[:LOCNAME_MAX]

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
    if zdef > 0 and not fixed_vals:
        zero_val = (b + c + bi) <= 0                      # zero, blank or text such as '-' : use the default value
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
    street = uniq_map(g("Street_Description"), lambda x: ctext(x, S["strip_unit_words"]))
    street_raw = g("Street_Description")
    pobox = street_raw.map(lambda x: bool(_PO_BOX.search(x))) if n else pd.Series(dtype=bool)
    city = uniq_map(g("City_Description"), ctext)
    if S.get("city_digit_blank"):
        city = city.where(~city.str[:1].str.isdigit(), "")
    county = uniq_map(g("County_Description"), lambda x: re.sub(r"\s+County$", "", ctext(x), flags=re.I))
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
        if S["zip5"]:
            if re.fullmatch(r"\d{9}", d):
                return d[:5]
            m = re.fullmatch(r"(\d{5})-?\d{4}", d)
            if m:
                return m.group(1)
            if re.fullmatch(r"\d{1,4}", d):
                return d.zfill(5)
        return d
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
    sec_out, sec_unmapped = {}, []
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

    # ---- 9. assemble LOC ---------------------------------------------------------------------------------------------
    cur = S["currency"]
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
            L[p + s_] = pd.Series(cur, index=R.index)
        L[p + "SITELIM"] = sl.where(cov, "")
    if S.get("designcode_mode") in ("wind_flood_policy", "flood_policy"):          # the SS engine: 1 when the account has both wind (type 2) and flood (type 4)
        has_wf = covered["WS"].groupby(acc).transform("any") & covered["FL"].groupby(acc).transform("any")
        L["DESIGNCODE"] = pd.Series(np.where(has_wf, "1", "0"), index=R.index)
    if S.get("cv_extras"):
        for p in ("EQ", "WS", "TO", "FL"):
            L[p + "CV2CVM"] = pd.Series("3", index=R.index).where(covered[p], "")
        for p in ("WS", "TO"):
            L[p + "CV1DCUR"] = pd.Series(cur, index=R.index).where(covered[p], "")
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
    qc = pd.DataFrame(qc_rows)
    work["Issues"] = flags.str.strip().values

    # ---- 12. ACC -----------------------------------------------------------------------------------------------------
    lr = S.get("lob_rule") or {}
    if lr.get("field") in W and isinstance(W.get(lr.get("field")), pd.Series):
        lob_s = pd.Series(np.where(W[lr["field"]].isin([str(v) for v in lr.get("values", [])]), lr.get("yes", ""), lr.get("no", "")), index=R.index)
    else:
        lob_s = g("LOB")
    acc_name_src = locname if S.get("acc_name_mode") == "first_locname" else g("ACCNTNAME")
    acc_df, pol = build_acc(acc, inc, exp, acc_name_src, lob_s, prem, covered, S, project, cur)

    # ---- 13. reconciliation -----------------------------------------------------------------------------------------
    reasons = []
    if n_user_excluded:
        reasons.append(f"{n_user_excluded} row(s) excluded by you (Excel rows {', '.join(str(x) for x in sorted(excl)[:12])}).")
    if n_tot:
        reasons.append(f"{n_tot} totals row(s) left out automatically (Excel rows {', '.join(str(x) for x in removed['totals'][:12])}).")
    if n_dups:
        reasons.append(f"{n_dups} exact duplicate row(s) removed.")
    if n_nonmod:
        reasons.append(f"{n_nonmod} non-modellable row(s) (no address or coordinates) removed; their TIV prorated across the remaining rows.")
    if blanket_added:
        reasons.append(f"Blanket amount {blanket_added:,.0f} added to {S.get('blanket_on')} pro rata on {S.get('blanket_basis')}.")
    if limit_used.any():
        reasons.append(f"{int(limit_used.sum())} row(s) had no values, so the Limit was used as the building value.")
    if fixed_vals:
        reasons.append(f"A fixed value of {float(S['fixed_value']):,.0f} per location was used instead of the SOV values (account: {S['profile']}).")
    if edit_log:
        reasons.append(f"{len(edit_log)} manual correction(s) made in the app (see the Corrections sheet).")
    tot_mask = raw["_row"].isin(total_rows) & (raw["_row"].isin(removed["totals"]) | raw["_row"].isin(removed["user"]))
    sov_tiv = float((bv0 + cv0 + iv0)[~tot_mask].sum())
    if not (bv0 + cv0 + iv0).sum() and S["limit_as_building"]:
        sov_tiv = float(lim0[~tot_mask].clip(lower=0).sum())
    n_sov = n_raw - int(tot_mask.sum())
    recon = {
        "SOV rows": n_sov, "Cleansed rows": n, "Row difference": n_sov - n,
        "SOV TIV (mapped value columns)": sov_tiv, "Cleansed TIV": tiv_total, "TIV difference": tiv_total - sov_tiv,
        "Prorated TIV": float(sum(dropped_vals.values())), "Prorated %": (float(sum(dropped_vals.values())) / tiv_total * 100) if tiv_total else 0.0,
        "Blanket TIV": blanket_added, "Reasons": " ".join(reasons) or "No rows removed.",
        "Policies": int(acc.nunique()), "Currency": cur, "Building": float(b.sum()), "Contents": float(c.sum()), "BI": float(bi.sum()),
        "Limits/deductibles from SOV": bool(("Deductible" in W and S["ded_mode"] == "column") or ("Limit" in W)), "Removed rows": removed,
    }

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

    return {"work": work, "loc": loc, "acc": acc_df, "pol": pol, "qc": qc, "issues": issues, "recon": recon, "tables": tables, "edit_log": edit_log,
            "books": books, "covered": {k: int(v.sum()) for k, v in covered.items()}, "seconds": round(time.time() - t0, 2),
            "n_nonmod_rows": int(nonmod.sum()), "total_rows": total_rows, "settings": S, "default_codes": bool(S["use_default_codes"])}


def build_acc(acc, inc, exp, name_s, lob_s, prem, covered, S, project, cur):
    df = pd.DataFrame({"acc": acc.values, "inc": inc.values, "exp": exp.values, "name": name_s.values, "lob": lob_s.values, "prem": prem.values})
    has_acc = (acc != "").values
    for p, _, _ in PERILS:
        df["cov_" + p] = covered[p].values
    df = df[has_acc]
    df["name"] = df["name"].where(df["name"] != "", np.nan)           # first non-blank text per policy (vectorised - policies can number in the tens of thousands)
    df["lob"] = df["lob"].where(df["lob"] != "", np.nan)
    df["lob_raw"] = df["lob"]
    gb = df.groupby("acc", sort=False)
    aggs = {"inc": ("inc", "first"), "exp": ("exp", "first"), "name": ("name", "first"), "lob": ("lob", "first"), "lob_raw": ("lob_raw", "first"),
            "prem": ("prem", "sum" if S["premium_basis"] == "sum" else "first"), "locs": ("inc", "size")}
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
                t[c] = cur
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
            return (pat or default).format(**tok)
        except (KeyError, IndexError, ValueError):
            return default.format(**tok)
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


def make_workbook(res: dict, project: dict, mapping: dict, raw_info: list, loc: pd.DataFrame, acc: pd.DataFrame,
                  raw: pd.DataFrame | None = None, file_name: str = "", accepted: dict | None = None, profile: dict | None = None) -> bytes:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    accepted = accepted or {}
    wb = Workbook()
    navy = PatternFill("solid", fgColor="12284C")
    pale = PatternFill("solid", fgColor="E8EDF5")
    ws = wb.active
    ws.title = "ReadMe"
    ws["A1"] = f"{APP_TITLE} - {project.get('name') or 'cleansed account'}"
    ws["A1"].font = Font(bold=True, size=14, color="FFFFFF", name="Arial")
    ws["A1"].fill = navy
    ws.merge_cells("A1:B1")
    S = res["settings"]
    pname = f"{profile['name']} v{profile['version']}" if profile else S.get("profile", "")
    info = [("Account / program", project.get("name", "")), ("Period", project.get("period", "")), ("Line of business", project.get("lob", "")),
            ("Account profile (mapping file)", pname), ("Source file", file_name), ("Prepared by", project.get("prepared_by", "")), ("Checked by", project.get("checked_by", "")),
            ("Created", _now()), ("App version", f"{APP_VERSION} ({APP_DATE})"), ("Build", BUILD), ("", ""),
            ("Sheets", ""), ("Data Assumptions", "Reconciliation, columns used, rows removed, corrections and accepted warnings."),
            ("Contract (ACC)", "The ACC file as exported."), ("Location (LOC)", "The LOC file as exported."),
            ("Working", "Cleansed rows next to the original SOV text, with any issues flagged."),
            ("QC", "Every check, its result and the Excel rows affected."), ("Corrections", "Every manual correction made in the app."),
            ("Mapping", "SOV column -> field used."), ("Codes", "Construction and occupancy descriptions and the codes applied."), ("SOV", "The original SOV (if included).")]
    for i, (k, v) in enumerate(info, 3):
        ws.cell(row=i, column=1, value=k).font = Font(bold=True, name="Arial", size=10)
        ws.cell(row=i, column=2, value=v).font = Font(name="Arial", size=10)
    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 80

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
          ("Duplicate rows removed (Excel rows)", _rows_text(rm["dups"]), ""), ("Non-modellable rows removed and prorated (Excel rows)", _rows_text(rm["nonmod"]), ""),
          ("Manual corrections made in the app", len(res["edit_log"]), "int"), ("Warnings accepted", acc_txt, ""), ("Checks switched off for this account", off_txt, ""),
          ("Limits or deductibles used from the SOV", "Yes" if r["Limits/deductibles from SOV"] else "No", ""),
          ("Fixed value per location", f"{float(S['fixed_value']):,.0f}" if S["value_mode"] == "fixed" else "No - values from the SOV", ""),
          ("Perils", ", ".join(p for p, _, _ in PERILS if S[f"peril_{p}"]), ""), ("Blank exclusion flag means", "covered" if S["blank_means_covered"] else "excluded", ""),
          ("BI period of indemnity (months)", S["bi_months"], ""), ("Dates in the SOV", "Day first" if S["dayfirst"] else "Month first", ""),
          ("Year built written as", ("4-digit year" if S["year_format"] == "year" else "01/01/yyyy") + (f", capped at {S['year_cap']}" if S["year_cap"] else ""), ""),
          ("Location number", {"auto": "SOV's", "sequential": "1,2,3 within each policy", "global": "1,2,3 across the file", "policy": "the policy number"}[S["locnum_mode"]], ""),
          ("Country when blank", S["country_default"], ""), ("Storm surge / fire following copies", ("Yes (storm surge: " + ("flood policies only" if S["ss_scope"] == "flood_policies" else "all policies") + ")") if S["ss_ff"] else "No", ""),
          ("Prepared by", project.get("prepared_by", ""), ""), ("Checked by", project.get("checked_by", ""), ""),
          ("App version", f"{APP_VERSION} ({APP_DATE})", ""), ("Notes", project.get("notes", ""), "")]
    da_ws = wb.create_sheet("Data Assumptions")
    for i, (k, v, kind) in enumerate(da, 1):
        a = da_ws.cell(row=i, column=1, value=k)
        a.font = Font(bold=True, name="Arial", size=10 if kind != "title" else 13, color="FFFFFF" if kind == "title" else "000000")
        if kind == "title":
            a.fill = navy
            da_ws.cell(row=i, column=2).fill = navy
        elif kind == "head":
            a.fill = pale
            da_ws.cell(row=i, column=2).fill = pale
        if v is not None:
            cell = da_ws.cell(row=i, column=2, value=v)
            cell.font = Font(name="Arial", size=10)
            cell.alignment = Alignment(wrap_text=True, vertical="top", horizontal="left")
            if kind == "num":
                cell.number_format = "#,##0.00"
            elif kind == "int":
                cell.number_format = "#,##0"
    da_ws.column_dimensions["A"].width = 52
    da_ws.column_dimensions["B"].width = 90

    cells = len(loc) * len(loc.columns)
    _write_df(wb, "Contract (ACC)", acc)
    if cells <= 4_000_000:
        _write_df(wb, "Location (LOC)", loc)
    work = res["work"].copy().drop(columns=["_id"])
    for c in ("inc", "exp"):
        work[c] = work[c].dt.strftime("%Y-%m-%d").fillna("")
    _write_df(wb, "Working", work, max_rows=40000)
    qc = res["qc"].copy()
    qc["Accepted"] = qc["ID"].map(lambda i: ("Yes - " + accepted[i]) if i in accepted else "")
    _write_df(wb, "QC", qc)
    _write_df(wb, "Corrections", pd.DataFrame(res["edit_log"], columns=["Excel row", "Field", "SOV value", "New value"]))
    _write_df(wb, "Mapping", pd.DataFrame([{"SOV column": c, "Field": FIELD_BY_KEY[k][1] if k in FIELD_BY_KEY else "", "Group": FIELD_BY_KEY[k][2] if k in FIELD_BY_KEY else ""}
                                           for c, k in mapping.items() if k]))
    codes = []
    for kind, label in (("con", "Construction"), ("occ", "Occupancy")):
        t = res["tables"][kind]
        for _, rr in t.iterrows():
            codes.append({"Type": label, "Description": rr["desc"], "Code": rr["code"], "Meaning": rr["label"], "Source": rr["src"], "Locations": rr["locs"], "TIV": rr["tiv"]})
    _write_df(wb, "Codes", pd.DataFrame(codes, columns=["Type", "Description", "Code", "Meaning", "Source", "Locations", "TIV"]))
    if raw is not None:
        _write_df(wb, "SOV", raw.drop(columns=[c for c in ("_row", "_id") if c in raw.columns]), max_rows=40000, header_fill="5A6B85")
    bio = io.BytesIO()
    wb.save(bio)
    return bio.getvalue()


def make_zip(files: dict) -> bytes:
    bio = io.BytesIO()
    with zipfile.ZipFile(bio, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in files.items():
            z.writestr(name, data)
    return bio.getvalue()


# ----------------------------------------------------------------------------------------------------------------------
# Account profiles <-> mapping files (.xlsx for people, .json for backups)
# ----------------------------------------------------------------------------------------------------------------------
def profile_to_json(profile: dict) -> bytes:
    p = {k: v for k, v in profile.items() if k not in ("builtin", "edited")}
    p["format"] = "rms-cleansing-account"
    p["app"] = APP_VERSION
    return json.dumps(p, ensure_ascii=False, indent=1).encode("utf-8")


def profile_from_json(data: bytes) -> dict:
    p = json.loads(data.decode("utf-8"))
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
                 ("fix_cid", None), ("profile_ver", 0), ("profile_locked", False), ("map_samples", {}), ("acct_sel", None)):
        ss.setdefault(k, v)


def goto(page):
    st.session_state["page"] = page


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
    sig = json.dumps([ss.file_id, sorted(ss.mapping.items()), S, ss.project, ss.ov, ss.lib.rev, ss.raw_info, ss.edits], sort_keys=True, default=str)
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
    acct = f" &nbsp;·&nbsp; account: {ss.S.get('profile', 'General')}" if ss.raw is not None else ""
    st.markdown(f'<div class="topbar"><div><div class="t">{APP_TITLE}</div><div class="s">Raw SOV in, RMS-ready LOC and ACC out &nbsp;·&nbsp; v{APP_VERSION}{acct}</div></div>'
                f'<div class="r">{right}</div></div>', unsafe_allow_html=True)


def nav():
    ss = st.session_state
    cols = st.columns([3, 3, 3, 3, 2.4, 2.6, 2])
    have = ss.raw is not None
    for i, p in enumerate(PAGES):
        with cols[i]:
            st.button(f"{i + 1}  {PAGE_LABELS[p]}", key=f"nav_{p}", type="primary" if ss.page == p else "secondary", disabled=(i > 0 and not have),
                      on_click=goto, args=(p,), **STRETCH)
    for j, p in enumerate(("Accounts", "Instructions", "Library")):
        with cols[4 + j]:
            st.button(p, key=f"nav_{p}", type="primary" if ss.page == p else "secondary", on_click=goto, args=(p,), **STRETCH)
    st.write("")


def footer_nav(prev, nxt, nxt_label=None):
    c1, c2, c3 = st.columns([1, 4, 2])
    if prev:
        c1.button("Back", key=f"back_{prev}", on_click=goto, args=(prev,))
    if nxt:
        c3.button(nxt_label or "Next", key=f"next_{nxt}", type="primary", on_click=goto, args=(nxt,), **STRETCH)


# ---- loading ----------------------------------------------------------------------------------------------------------
def _sheet_dims(data):
    try:
        from openpyxl import load_workbook
        wb = load_workbook(io.BytesIO(data), read_only=True, data_only=True)
        return {s: (wb[s].max_row or 0, wb[s].max_column or 0) for s in wb.sheetnames}
    except Exception:
        return {}


def load_file(data: bytes, name: str, fid: str):
    ss = st.session_state
    ss.file_bytes, ss.file_name, ss.file_id = data, name, fid
    sheets = list_sheets(data, name)
    dims = _sheet_dims(data) if not name.lower().endswith((".csv", ".txt")) else {}
    ss.sheet_dims, ss.sheets = dims, sheets
    guess = sheets[0]
    if dims:
        pri = [s for s in sheets if "sov" in s.lower() or "source" in s.lower()]
        guess = pri[0] if pri else max(sheets, key=lambda s: dims.get(s, (0, 0))[0] * dims.get(s, (0, 0))[1])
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
        ss.project["name"] = ss["auto_name"] = slug(Path(ss.file_name).stem, "") if ss.file_name else ss.project.get("name", "")
    init_mapping()
    det, score = detect_profile(_source_cols(), profiles())      # an SOV that looks like a known account selects its profile by itself
    if not ss.profile_locked and det != ss.S.get("profile") and det != "General":
        use_profile(det)
        flash(f"This SOV matches the '{det}' account ({score:.0%} of its headers), so that account's mapping file was applied. You can change it below.")


def use_profile(name: str):
    ss = st.session_state
    apply_profile_settings(ss.S, profiles().get(name))
    ss.ov = {"con": {}, "occ": {}, "sec": {}}
    ss.profile_ver += 1
    ss.res = ss.res_sig = None
    if name != "General" and (not ss.project.get("name") or ss.project.get("name") == ss.get("auto_name")):
        ss.project["name"] = ss["auto_name"] = name       # the file name follows the account unless you typed your own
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
    known = sum(1 for c in cols if ss.map_src.get(c) in ("Library", "Profile"))
    confirm = sum(1 for c in cols if ss.map_src.get(c) in ("Similar", "Suggested"))
    unmapped = sum(1 for c in cols if ss.map_src.get(c) in ("", None))
    return len(cols), known, confirm, unmapped


# ---- Accounts: selector, save bar -------------------------------------------------------------------------------------
def profile_selector(key_prefix="up"):
    ss = st.session_state
    P = profiles()
    names = list(P)
    cur = ss.S.get("profile", "General")
    sel = st.selectbox("Account (mapping file)", names, index=names.index(cur) if cur in names else 0, key=f"{key_prefix}_acct_{ss.profile_ver}",
                       help="Each account has its own mapping file: column mappings, assumptions and code choices. It is applied here and saved from the Review page.")
    if sel != cur:
        use_profile(sel)
        ss.profile_locked = True
        st.rerun()
    p = P[sel]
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
            flash(f"Created account '{nm}'. Check the mapping and settings on Review, then press Save to account.")
        st.rerun()


def profile_bar():
    """Review-page bar: what has changed since the account's mapping file was last saved, and one button to save it."""
    ss = st.session_state
    name = ss.S.get("profile", "General")
    prof = cur_profile()
    d = session_diff(prof, {c: ss.mapping.get(c, "") for c in _source_cols()}, ss.S, ss.ov)
    n = diff_count(d)
    st.markdown(f'<div class="acctbar"><span class="n">Account: {name}</span> &nbsp;·&nbsp; mapping file v{prof["version"]} &nbsp;·&nbsp; '
                f'{"<b>" + str(n) + " change(s) not saved yet</b>" if n else "in step with the saved mapping file"}</div>', unsafe_allow_html=True)
    if n:
        with st.expander(f"What would be saved to {name}"):
            for lab, items in (("Columns", d["columns"]), ("Assumptions", d["settings"]), ("Codes", d["codes"])):
                if items:
                    st.markdown(f"**{lab}**\n\n" + "\n".join(f"- {x}" for x in items[:40]) + (f"\n- ... and {len(items) - 40} more" if len(items) > 40 else ""))
            if d["new_unused"]:
                st.markdown(f"**{d['new_unused']}** new column(s) with no mapping will be saved as 'not used'.")
        c1, c2 = st.columns([5, 2])
        note = c1.text_input("Note for the version history", key=f"acct_note_{ss.profile_ver}", placeholder="e.g. 2027 SOV - new Deductible column", label_visibility="collapsed")
        if c2.button(f"Save to {name}", key="save_acct", type="primary", **STRETCH):
            ss.lib.commit_profile(name, {c: ss.mapping.get(c, "") for c in _source_cols()}, ss.S, ss.ov, note=note.strip())
            ss.ov = {"con": {}, "occ": {}, "sec": {}}
            ss.profile_ver += 1
            init_mapping()
            flash(f"Saved {name} as mapping file version {cur_profile()['version']}.")
            st.rerun()


# ---- Upload -----------------------------------------------------------------------------------------------------------
def page_upload():
    ss = st.session_state
    left, right = st.columns([3, 2], gap="large")
    with left:
        st.markdown("##### Drop in the raw SOV")
        up = st.file_uploader("SOV file (xlsx, xlsm or csv)", type=["xlsx", "xlsm", "csv"], key="uploader", label_visibility="collapsed")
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
                ss.file_id, ss.file_name, ss.file_bytes = "demo", "demo_sov.xlsx", None
                demo = make_demo()
                ss.edits, ss.ack, ss.logged = {}, {}, set()
                set_raw(demo, [{"sheet": "demo", "header_row": 1, "rows": len(demo), "cols": demo.shape[1] - 2}])
                ss.project.update({"name": "Demo Account", "period": f"Q2 {NOW_YEAR}", "lob": "Property"})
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
    with right:
        st.markdown("##### Account")
        profile_selector("up")
        with st.expander("New account..."):
            new_account_form("na_up")
        P = ss.project
        P["name"] = st.text_input("Account / program name for the files", P["name"], help="Used in the file names, the review workbook and the export history.")
        c1, c2 = st.columns(2)
        P["period"] = c1.text_input("Period", P["period"], placeholder=f"Q2 {NOW_YEAR}")
        P["lob"] = c2.text_input("Line of business", P["lob"], placeholder="Property")
        c3, c4 = st.columns(2)
        P["prepared_by"] = c3.text_input("Prepared by", P["prepared_by"])
        P["checked_by"] = c4.text_input("Checked by", P["checked_by"])
        with st.expander("Policy dates, if the SOV has none"):
            P["inception"] = st.text_input("Inception (YYYY-MM-DD)", P["inception"])
            P["expiry"] = st.text_input("Expiry (YYYY-MM-DD)", P["expiry"])
        P["notes"] = st.text_area("Notes for the data assumptions sheet", P["notes"], height=70)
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
    attn = [c for c in cols if ss.map_src.get(c) not in ("Library", "Profile")]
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
            st.markdown(f'<p class="note"><b>{confirm}</b> guessed from the header, <b>{unmapped}</b> not mapped. Check the table, then <b>Save to account</b> (above) so this account '
                        f'remembers it, or use the button here to remember it for every account.</p>', unsafe_allow_html=True)
        b1, b2, b3 = st.columns([2.4, 1.3, 4])
        if b1.button("Remember for all accounts", key="save_map", disabled=not any(ss.mapping.values())):
            n_saved = ss.lib.learn_columns(ss.mapping, ignore=[c for c in cols if not ss.mapping.get(c)])
            for c in cols:
                ss.map_src[c] = "Library"
            ss.map_ver += 1
            flash(f"Remembered {n_saved} column mappings for every account.")
            st.rerun()
        if b2.button("Start again", key="reset_map"):
            init_mapping()
            st.rerun()
        b3.markdown('<p class="note">The mapping is used either way. Saving it to the account (bar above) or to the library is what saves you doing this next time.</p>', unsafe_allow_html=True)
        show_all = st.checkbox(f"Show all {n} columns", key="map_show_all")
        vis = cols if show_all else attn
        if not vis:
            st.markdown('<p class="note">Every column was recognised. Nothing to review.</p>', unsafe_allow_html=True)
        else:
            def status_of(c):
                return {"Profile": "Account mapping file", "Library": "Library", "Similar": "Similar to a known header", "Suggested": "Guessed"}.get(ss.map_src.get(c), "Not mapped")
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
        b1, b2 = st.columns([2.4, 5])
        if b1.button("Remember for all accounts", key=f"save_{kind}"):
            items = {r["nd"]: r["code"] for _, r in t.iterrows() if r["code"] != cb.unknown and r["src"] in ("Rule", "Fuzzy", "Edited")}
            items.update(ss.ov[kind])
            n = ss.lib.learn_codes(kind, items, {r["nd"]: r["desc"] for _, r in t.iterrows()})
            ss.ov[kind] = {}
            flash(f"Remembered {n} {title.lower()} codes for every account.")
            st.rerun()
        b2.markdown('<p class="note">Edits apply straight away. <b>Save to account</b> (bar above) keeps them for this account only; the button here makes them permanent for every account.</p>', unsafe_allow_html=True)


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
        if st.button("Remember for all accounts", key="save_sec"):
            n = ss.lib.learn_sec([(m, d, c) for m, dd in ss.ov["sec"].items() for d, c in dd.items()])
            ss.ov["sec"] = {}
            flash(f"Remembered {n} roof codes for every account.")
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


def settings_section(res):
    ss = st.session_state
    S = ss.S
    lib = ss.lib
    ver = ss.profile_ver
    with st.expander("Assumptions (advanced settings)"):
        st.markdown(f'<p class="note">These are the assumptions of the <b>{S["profile"]}</b> account. Change them, press Apply, then <b>Save to account</b> in the bar above to keep them in its mapping file.</p>',
                    unsafe_allow_html=True)
        src_cols = _source_cols()
        with st.form("settings_form"):
            c1, c2, c3 = st.columns(3, gap="large")
            with c1:
                st.markdown("**Dates, years and text**")
                order = st.radio("Dates in the SOV are", ["Month first (US)", "Day first (UK)"], index=1 if S["dayfirst"] else 0)
                fmts = ["%m/%d/%Y", "%d/%m/%Y", "%Y-%m-%d"]
                dfmt = st.selectbox("Dates in the RMS files", fmts, index=fmts.index(S["date_out"]) if S["date_out"] in fmts else 0,
                                    format_func=lambda x: {"%m/%d/%Y": "mm/dd/yyyy", "%d/%m/%Y": "dd/mm/yyyy", "%Y-%m-%d": "yyyy-mm-dd"}[x])
                yfmt = st.radio("Year built is written as", ["4-digit year (RMS import)", "01/01/yyyy (legacy)"], index=0 if S["year_format"] == "year" else 1)
                unk_y = st.text_input("Unknown year written as", S["unknown_year"])
                ycap = st.number_input("Cap year built at (0 = no cap)", 0, 2100, int(S["year_cap"] or 0))
                aclean = st.selectbox("Address text", ["full", "light"], index=["full", "light"].index(S["address_clean"]),
                                      format_func=lambda x: {"full": "Clean it (remove punctuation)", "light": "Keep it as it is"}[x])
                strip_u = st.checkbox("Remove Suite / Unit / Floor / Building words from street", S["strip_unit_words"])
                zip5 = st.checkbox("US ZIP codes to 5 digits", S["zip5"])
            with c2:
                st.markdown("**Defaults and values**")
                cur = st.text_input("Currency", S["currency"])
                ctry = st.text_input("Country when blank (ISO2)", S["country_default"])
                vm = st.selectbox("Location values", ["sov", "fixed"], index=["sov", "fixed"].index(S["value_mode"]), format_func=lambda x: {"sov": "From the SOV", "fixed": "A fixed value per location"}[x])
                fv = st.number_input("Fixed value per location", 0.0, 1e12, float(S["fixed_value"]), step=1000.0)
                lab = st.checkbox("Use Limit as building value when a row has no values", S["limit_as_building"])
                udc = st.checkbox("Use one default construction and occupancy for every location", S["use_default_codes"])
                dcon = st.text_input("Default construction code", S["default_con"])
                docc = st.text_input("Default occupancy code", S["default_occ"])
                ucon = st.text_input("Unknown construction code", S["unknown_con"])
                uocc = st.text_input("Unknown occupancy code", S["unknown_occ"])
            with c3:
                st.markdown("**Perils and terms**")
                chosen = st.multiselect("Perils to model", [p for p, _, _ in PERILS], default=[p for p, _, _ in PERILS if S[f"peril_{p}"]],
                                        format_func=lambda p: f"{p} - {dict((a, b) for a, b, _ in PERILS)[p]}")
                bc = st.checkbox("Blank exclusion flag means covered", S["blank_means_covered"])
                uzero = st.checkbox("Zero-fill uncovered perils (CV2 / CV3 = 0, POI and combined deductible)", S["uncovered_zeros"])
                bim = st.number_input("BI period of indemnity (months)", 0, 36, int(S["bi_months"]))
                dm = st.selectbox("Site deductible from", ["column", "fixed", "none"], index=["column", "fixed", "none"].index(S["ded_mode"]),
                                  format_func=lambda x: {"column": "Mapped deductible column", "fixed": "A fixed amount", "none": "None (0)"}[x])
                dfx = st.number_input("Fixed deductible", 0.0, 1e9, float(S["ded_fixed"]), help="Under 1 is read as a percentage, e.g. 0.05 = 5%.")
                sl = st.selectbox("Site limit", ["none", "tiv", "column"], index=["none", "tiv", "column"].index(S["sitelim_mode"]),
                                  format_func=lambda x: {"none": "Not set", "tiv": "Location TIV", "column": "Mapped limit column"}[x])
                dcm = st.selectbox("DESIGNCODE on the main rows", ["constant", "wind_flood_policy"], index=["constant", "wind_flood_policy"].index(S["designcode_mode"] if S["designcode_mode"] in ("constant", "wind_flood_policy") else "wind_flood_policy"),
                                   format_func=lambda x: {"constant": "From the fixed LOC columns", "wind_flood_policy": "1 when the account has wind and flood, else 0 (SS engine)"}[x])
            st.markdown("**Identifiers and the ACC file**")
            d1, d2, d3 = st.columns(3, gap="large")
            lm = d1.selectbox("Location numbers", ["auto", "sequential", "global", "policy"], index=["auto", "sequential", "global", "policy"].index(S["locnum_mode"]),
                              format_func=lambda x: {"auto": "Use the SOV's, number the blanks", "sequential": "Renumber 1, 2, 3 within each policy",
                                                     "global": "Number every location 1, 2, 3 across the file", "policy": "The policy number"}[x])
            lnm = d2.selectbox("Location name", ["sov", "prefix", "locnum", "policy", "insured"], index=["sov", "prefix", "locnum", "policy", "insured"].index(S["locname_mode"]),
                               format_func=lambda x: {"sov": "The SOV's name", "prefix": "Location number _ SOV name", "locnum": "The location number", "policy": "The policy number", "insured": "The insured name"}[x])
            anm = d3.selectbox("ACC account name", ["insured", "policy", "first_locname"], index=["insured", "policy", "first_locname"].index(S["acc_name_mode"]),
                               format_func=lambda x: {"insured": "The insured name (or the policy number)", "policy": "The policy number", "first_locname": "The name of the policy's first location"}[x])
            e1, e2, e3 = st.columns(3, gap="large")
            pb = e1.selectbox("Premium per policy", ["sum", "first"], index=["sum", "first"].index(S["premium_basis"]),
                              format_func=lambda x: {"sum": "Add up the location premiums", "first": "Take the first row"}[x])
            pabs = e2.checkbox("Use premiums as absolute values", S["premium_abs"])
            ut2 = e3.number_input("ACC USERTXT2 = first N characters of the policy (0 = off)", 0, 20, int(S["acc_usertxt2_chars"]))
            f1, f2, f3 = st.columns(3, gap="large")
            u1 = f1.checkbox("Build USERID1 from Firm / Office / Program when not mapped", S["userid1_from_extras"])
            u1m = f2.number_input("USERID1 maximum length (0 = no limit)", 0, 100, int(S["userid1_max"]))
            ssff = f3.checkbox("Add storm-surge (SS) and fire-following (FF) copies on export", S["ss_ff"])
            g1, g2, g3 = st.columns(3, gap="large")
            ssc = g1.selectbox("Storm-surge copies for", ["all", "flood_policies", "wind_flood_policies"], index=["all", "flood_policies", "wind_flood_policies"].index(S["ss_scope"]),
                               format_func=lambda x: {"all": "Every policy", "flood_policies": "Policies with flood cover only", "wind_flood_policies": "Policies with wind and flood cover (SS engine)"}[x])
            ced = g2.text_input("Cedant name (ACC)", S["cedant_name"])
            cedid = g3.text_input("Cedant id (ACC)", S["cedant_id"])
            h1, h2 = st.columns(2, gap="large")
            lr = S.get("lob_rule") or {}
            lob_f = h1.selectbox("Line-of-business rule: field", ["(none)", "UwOfc", "Firm", "ProgName", "LOB"], index=(["(none)", "UwOfc", "Firm", "ProgName", "LOB"].index(lr["field"]) if lr.get("field") in ("UwOfc", "Firm", "ProgName", "LOB") else 0))
            lob_v = h1.text_input("... is one of (comma separated)", ", ".join(str(x) for x in lr.get("values", [])))
            lob_y = h2.text_input("... then the LOB is", lr.get("yes", ""))
            lob_n = h2.text_input("... otherwise the LOB is", lr.get("no", ""))
            blim = h2.text_input("Blanket limit placeholder (ACC)", S["blanket_limit"], help="Kept from the original template.")
            st.markdown("**USERID1 built from SOV columns** - joined with _ ; leave empty to use the settings above")
            parts_df = pd.DataFrame([{"SOV column": p_.get("col", ""), "First word only": bool(p_.get("first_word"))} for p_ in (S.get("userid1_parts") or [])], columns=["SOV column", "First word only"])
            col_opts = sorted(set(src_cols) | {p_.get("col", "") for p_ in (S.get("userid1_parts") or [])} - {""})
            pedit = st.data_editor(parts_df, num_rows="dynamic", hide_index=True, key=f"parts_ed_{ver}", **STRETCH,
                                   column_config={"SOV column": st.column_config.SelectboxColumn("SOV column", options=col_opts, required=True),
                                                  "First word only": st.column_config.CheckboxColumn("First word only")})
            k1, k2 = st.columns(2, gap="large")
            with k1:
                st.markdown("**Fixed LOC columns** - written wherever the SOV leaves the column blank")
                cdf = pd.DataFrame([{"LOC column": k, "Value": v} for k, v in (S.get("loc_constants") or {}).items()], columns=["LOC column", "Value"])
                cedit = st.data_editor(cdf, num_rows="dynamic", hide_index=True, key=f"const_ed_{ver}", **STRETCH,
                                       column_config={"LOC column": st.column_config.SelectboxColumn("LOC column", options=LOC_COLUMNS, required=True)})
            with k2:
                st.markdown("**Fixed ACC columns** - written on every ACC row")
                adf = pd.DataFrame([{"ACC column": k, "Value": v} for k, v in (S.get("acc_constants") or {}).items()], columns=["ACC column", "Value"])
                aedit = st.data_editor(adf, num_rows="dynamic", hide_index=True, key=f"aconst_ed_{ver}", **STRETCH,
                                       column_config={"ACC column": st.column_config.SelectboxColumn("ACC column", options=ACC_COLUMNS, required=True)})
            skip_opts = list(CHECKS)
            skp = st.multiselect("Checks switched off for this account", skip_opts, default=[c for c in S.get("skip_checks", []) if c in skip_opts], format_func=lambda c: f"{c} - {CHECKS[c][1]}")
            fl1, fl2 = st.columns(2, gap="large")
            floc = fl1.text_input("LOC file name", S["file_loc"], help="Tokens: {name} {period} {base} {ext}")
            facc = fl2.text_input("ACC file name", S["file_acc"], help="Tokens: {name} {period} {base} {ext}")
            ADV_KEYS = ["ded_suffix_table", "value_zero_default", "locname_star_fallback", "city_digit_blank", "loc_blank_cols", "loc_currency_blank", "omit_cv23", "policynum_chars", "copies_sitelim_zero", "locnum_prefix", "copies_designcode", "lob_perils", "excl_tokens", "bldgs_min", "loc_text_copy", "occ_from_con", "unknown_year_offset", "exp_default_days", "eqslins_mode", "acc_usertxt1_lob"]
            st.markdown("**More assumptions** - edit the Value (lists and tables are JSON, e.g. {\"EQ\": [\"IM\"]})")
            adf = pd.DataFrame([{"Key": k, "Setting": SETTING_INFO[k][0], "Value": json.dumps(S.get(k), ensure_ascii=False), "What it means": SETTING_INFO[k][1]} for k in ADV_KEYS],
                               columns=["Key", "Setting", "Value", "What it means"])
            adv_ed = st.data_editor(adf, hide_index=True, key=f"adv_ed_{ver}", **STRETCH, disabled=["Key", "Setting", "What it means"])
            if st.form_submit_button("Apply settings", type="primary"):
                lob_rule = {"field": lob_f, "values": [x.strip() for x in lob_v.split(",") if x.strip()], "yes": lob_y, "no": lob_n} if lob_f != "(none)" else {}
                S.update({"dayfirst": order.startswith("Day"), "date_out": dfmt, "year_format": "year" if yfmt.startswith("4") else "legacy", "unknown_year": unk_y.strip(),
                          "year_cap": int(ycap), "address_clean": aclean, "strip_unit_words": strip_u, "zip5": zip5, "currency": cur.strip().upper() or "USD",
                          "country_default": ctry.strip().upper() or "US", "value_mode": vm, "fixed_value": float(fv), "limit_as_building": lab, "use_default_codes": udc,
                          "default_con": dcon.strip() or "0", "default_occ": docc.strip() or "0", "unknown_con": ucon.strip() or "0", "unknown_occ": uocc.strip() or "0",
                          "blank_means_covered": bc, "uncovered_zeros": uzero, "bi_months": int(bim), "ded_mode": dm, "ded_fixed": float(dfx), "sitelim_mode": sl, "designcode_mode": dcm,
                          "locnum_mode": lm, "locname_mode": lnm, "acc_name_mode": anm, "premium_basis": pb, "premium_abs": pabs, "acc_usertxt2_chars": int(ut2),
                          "userid1_from_extras": u1, "userid1_max": int(u1m), "ss_ff": ssff, "ss_scope": ssc, "cedant_name": ced, "cedant_id": cedid, "blanket_limit": blim,
                          "lob_rule": lob_rule, "skip_checks": skp, "file_loc": floc.strip() or DEFAULTS["file_loc"], "file_acc": facc.strip() or DEFAULTS["file_acc"],
                          "userid1_parts": [{"col": str(r["SOV column"]), **({"first_word": True} if r["First word only"] else {})} for _, r in pedit.iterrows() if str(r["SOV column"]) not in ("", "nan", "None")],
                          "loc_constants": {str(r["LOC column"]): str(r["Value"]) for _, r in cedit.iterrows() if str(r["LOC column"]) not in ("", "nan", "None")},
                          "acc_constants": {str(r["ACC column"]): str(r["Value"]) for _, r in aedit.iterrows() if str(r["ACC column"]) not in ("", "nan", "None")}})
                for p, _, _ in PERILS:
                    S[f"peril_{p}"] = p in chosen
                bad_adv = []
                for _, r_ in adv_ed.iterrows():
                    try:
                        v_ = json.loads(r_["Value"])
                        if type(v_) is type(DEFAULTS[r_["Key"]]) or (isinstance(DEFAULTS[r_["Key"]], (int, float)) and isinstance(v_, (int, float))):
                            S[r_["Key"]] = v_
                        else:
                            bad_adv.append(r_["Key"])
                    except Exception:
                        bad_adv.append(r_["Key"])
                if bad_adv:
                    flash("These assumptions were not understood and were left as they were: " + ", ".join(bad_adv), "warn")
                st.rerun()
        if st.button("Use these settings as my starting point for new accounts", key="save_prefs"):
            lib.save_prefs(S)
            flash("Saved. New sessions start with these settings.")
            st.rerun()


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
    profile_bar()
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
    settings_section(res)
    footer_nav("Upload", "Check", "Next: check & fix")


# ---- Check & fix ------------------------------------------------------------------------------------------------------
def _style_status(df):
    def colour(v):
        return {"FAIL": "background-color:#FBECEA;color:#7A1F16;font-weight:600", "WARN": "background-color:#FFF4DD;color:#7A5200",
                "PASS": "color:#1E8E5A", "INFO": "color:#5A6B85", "ACCEPTED": "color:#5A6B85", "OFF": "color:#8793A6"}.get(v, "")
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
    st.markdown(f"**What it means.** {what}")
    st.markdown(f"**How to fix.** {how}")
    if actions:
        st.markdown("**One-click fixes**")
        for i, act in enumerate(actions):
            k = act["kind"]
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
                label = act["label"] + (f"  ({len(ids):,} rows)" if k in ("exclude", "set_field", "expiry_plus_1y") else "")
                if st.button(label, key=f"act_{cid}_{i}", type="primary" if i == 0 else "secondary"):
                    run_action(cid, act, res, ids)
                    flash(f"Done: {act['label'].lower()}. The checks have been re-run.")
                    st.rerun()
    if fields and ids:
        _edit_table(cid, res, ids, fields)
    if sev != "Critical":
        with st.expander("Accept this warning"):
            st.markdown('<p class="note">If the data is right as it is, accept the warning. It stops counting against the account and is recorded, with your note, in the review workbook.</p>', unsafe_allow_html=True)
            note = st.text_input("Why is this fine?", key=f"ack_note_{cid}", placeholder="e.g. Confirmed with the broker")
            c1, c2 = st.columns(2)
            if c1.button("Accept", key=f"ack_{cid}"):
                ss.ack[cid] = note.strip() or "accepted"
                flash(f"Accepted {cid}.")
                st.rerun()
            if c2.button(f"Switch {cid} off for {ss.S['profile']}", key=f"off_{cid}", help="For checks that never apply to this account. Press Save to account on Review to keep it."):
                ss.S["skip_checks"] = sorted(set(ss.S.get("skip_checks") or []) | {cid})
                flash(f"{cid} is switched off for {ss.S['profile']}. Press Save to account on Review to keep it.")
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
    tabs = st.tabs(["Fix issues", "Exposure", "Reconciliation", "All checks", "Coordinates (optional)"])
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
    with tabs[4]:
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
def log_export(kind, key):
    ss = st.session_state
    if key in ss.logged or ss.res is None:
        return
    ss.logged.add(key)
    res, r = ss.res, ss.res["recon"]
    fails, open_w, acc_w = status_counts(res)
    ss.lib.log_export({"kind": "export", "account": slug(ss.project.get("name", ""), "").lower(), "name": ss.project.get("name", ""), "period": ss.project.get("period", ""),
                       "lob": ss.project.get("lob", ""), "profile": ss.S.get("profile", ""), "profile_version": cur_profile()["version"], "file": ss.file_name,
                       "locations": int(len(res["work"])), "policies": int(r["Policies"]), "tiv": float(r["Cleansed TIV"]), "fails": fails, "warns": open_w, "accepted": acc_w,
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
        sf = st.checkbox("Add storm-surge (SS) and fire-following (FF) copies", S["ss_ff"],
                         help="As the original 'Create SS FF' step: _SS copies keep the flood terms as windstorm, _FF copies keep the fire terms as earthquake, with matching ACC rows.")
        S["ss_ff"] = sf
        fmt = st.selectbox("File format", ["csv", "txt"], index=["csv", "txt"].index(S.get("export_format", "csv")), format_func=lambda x: {"csv": "CSV (comma separated)", "txt": "TXT (tab separated)"}[x])
        lay = st.selectbox("Columns", list(LAYOUT_LABELS), index=list(LAYOUT_LABELS).index(S.get("export_layout", "full")), format_func=lambda x: LAYOUT_LABELS[x])
        S["export_format"], S["export_layout"] = fmt, lay
        inc_raw = st.checkbox("Include the raw SOV in the review workbook", False)
    names = export_names(P, S)
    key = (ss.res_sig, bool(sf), inc_raw, fmt, lay, S.get("ss_scope"), S.get("copies_designcode"), S.get("copies_sitelim_zero"), names["loc"])
    if ss.exp.get("key") != key:
        loc, acc = (res["loc"], res["acc"]) if not sf else add_ss_ff(res["loc"], res["acc"], S.get("ss_scope", "all"), S.get("copies_designcode", "0"), bool(S.get("copies_sitelim_zero")))
        loc, acc = layout_frames(loc, acc, lay)
        ss.exp = {"key": key, "loc": loc, "acc": acc, "loc_csv": csv_bytes(loc, fmt), "acc_csv": csv_bytes(acc, fmt)}
    E = ss.exp
    with c2:
        kpis([("LOC rows", f"{len(E['loc']):,}", f"{len(res['work']):,} locations" + (" + SS / FF copies" if sf else ""), ""),
              ("ACC rows", f"{len(E['acc']):,}", f"{res['recon']['Policies']:,} policies", ""), ("TIV", money(res["recon"]["Cleansed TIV"]), res["recon"]["Currency"], "")])
    st.markdown("**Downloads**")
    d1, d2, d3, d4 = st.columns(4)
    d1.download_button("LOC file", E["loc_csv"], names["loc"], names["mime"], type="primary", on_click=log_export, args=("LOC", key + ("loc",)))
    d2.download_button("ACC file", E["acc_csv"], names["acc"], names["mime"], type="primary", on_click=log_export, args=("ACC", key + ("acc",)))
    if d3.button("Build review workbook"):
        with st.spinner("Building the workbook..."):
            E["xlsx"] = make_workbook(res, P, ss.mapping, ss.raw_info, E["loc"], E["acc"], ss.raw if inc_raw else None, ss.file_name, ss.ack, cur_profile())
    if E.get("xlsx"):
        d3.download_button("Download workbook (.xlsx)", E["xlsx"], names["xlsx"], "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", on_click=log_export, args=("workbook", key + ("xlsx",)))
    files = {names["loc"]: E["loc_csv"], names["acc"]: E["acc_csv"]}
    if E.get("xlsx"):
        files[names["xlsx"]] = E["xlsx"]
    zk = tuple(files)
    if E.get("zip_key") != zk:
        E["zip"], E["zip_key"] = make_zip(files), zk
    d4.download_button("RMS package (.zip)", E["zip"], names["zip"], "application/zip", on_click=log_export, args=("package", key + ("zip",)))
    st.markdown('<p class="note">File names come from the account (change them in Assumptions on Review). Build the workbook first to include it in the zip. The workbook holds the data assumptions, checks, '
                'corrections, mapping and codes - keep it with the account. Each download is recorded in the Library history.</p>', unsafe_allow_html=True)
    t1, t2 = st.tabs(["LOC preview", "ACC preview"])
    with t1:
        show_df(E["loc"].head(200))
    with t2:
        show_df(E["acc"].head(200))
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
    ss.acct_sel = p["name"]
    ss.profile_ver += 1
    flash(f"Imported '{p['name']}' (version {p['version']}): {len(p['columns'])} columns, {len(p['settings'])} assumptions, "
          f"{sum(len(v) for k, v in p['codes'].items() if k != 'sec') + sum(len(v) for v in p['codes'].get('sec', {}).values())} codes." + (f" {len(problems)} item(s) skipped: " + "; ".join(problems[:3]) if problems else ""))


def page_accounts():
    ss = st.session_state
    lib = ss.lib
    st.markdown("##### Accounts - mapping files")
    show_flash()
    P = profiles()
    names = list(P)
    setup_n = sum(1 for p in P.values() if p["columns"] or p["settings"])
    kpis([("Accounts", f"{len(P)}", f"{setup_n} set up", ""), ("In use now", ss.S.get("profile", "General"), f"v{cur_profile()['version']}", ""),
          ("Mapped columns", f"{sum(sum(1 for e in p['columns'].values() if e.get('f') not in ('-', '')) for p in P.values()):,}", "across all accounts", "")])
    st.markdown('<p class="note">Each account has its own mapping file: its column mappings, its assumptions (every setting), the construction / occupancy / roof codes it always uses and a version history. '
                'Work on a SOV, press <b>Save to account</b> on the Review page, and the file is updated. You can also download it as Excel, edit it, and import it back.</p>', unsafe_allow_html=True)
    left, right = st.columns([2, 5], gap="large")
    with left:
        sel = st.radio("Accounts", names, index=names.index(ss.acct_sel) if ss.acct_sel in names else (names.index(ss.S.get("profile", "General")) if ss.S.get("profile") in names else 0),
                       format_func=lambda n: n + ("" if (P[n]["columns"] or P[n]["settings"]) else "  (not set up)"), key=f"acct_radio_{ss.profile_ver}", label_visibility="collapsed")
        ss.acct_sel = sel
        with st.expander("New account..."):
            new_account_form("na_acct")
        with st.expander("Import a mapping file"):
            up = st.file_uploader("Mapping file (.xlsx or .json)", type=["xlsx", "json"], key="acct_up", label_visibility="collapsed")
            if up is not None and st.button("Import", key="acct_imp", type="primary"):
                _import_profile_file(up)
                st.rerun()
    p = P[sel]
    with right:
        n_cols = sum(1 for e in p["columns"].values() if e.get("f") not in ("-", ""))
        n_set = len(profile_effective_settings(p)) and sum(1 for k, v in profile_effective_settings(p).items() if v != DEFAULTS[k])
        n_codes = sum(len(v) for k, v in p["codes"].items() if k != "sec") + sum(len(v) for v in p["codes"].get("sec", {}).values())
        kpis([("Version", f"v{p['version']}", f"saved {p['on']} by {p['by']}", ""), ("Columns", f"{len(p['columns'])}", f"{n_cols} mapped, {len(p['columns']) - n_cols} not used", ""),
              ("Assumptions", f"{n_set}", "different from the defaults", ""), ("Codes", f"{n_codes}", "construction / occupancy / roof", "")])
        c1, c2, c3, c4 = st.columns([1.7, 1.5, 1.2, 1.6])
        if ss.raw is not None:
            c1.button(f"Use for this SOV", key="acct_use", type="primary", disabled=(ss.S.get("profile") == sel), on_click=lambda: (use_profile(sel), ss.update({"profile_locked": True}), flash(f"Applied '{sel}' to this SOV.")), **STRETCH)
        c2.download_button("Mapping file (.xlsx)", profile_to_xlsx(p), f"{slug(sel, 'account')}_mapping_v{p['version']}.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", **STRETCH)
        c3.download_button("Backup (.json)", profile_to_json(p), f"{slug(sel, 'account')}_mapping_v{p['version']}.json", "application/json", **STRETCH)
        if p["builtin"] and p["edited"]:
            if c4.button("Reset to built-in", key="acct_reset", **STRETCH):
                lib.delete_profile(sel)
                ss.profile_ver += 1
                flash(f"'{sel}' is back to its built-in version.")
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
        with st.form(f"acct_meta_{sel}_{p['version']}"):
            m1, m2 = st.columns([3, 1])
            desc = m1.text_area("What this account is", p.get("description", ""), height=90)
            lobv = m2.text_input("Line of business", p.get("lob", ""))
            if st.form_submit_button("Save details"):
                q = copy.deepcopy(p)
                q["description"], q["lob"] = desc, lobv
                lib.put_profile(q)
                flash("Details saved.")
                st.rerun()
        tabs = st.tabs(["Columns", "Assumptions", "Codes", "History", "Duplicate"])
        with tabs[0]:
            cdf = pd.DataFrame([{"SOV column": e.get("o", k), "Maps to": KEY_TO_OPTION.get(e.get("f"), NOT_USED)} for k, e in p["columns"].items()], columns=["SOV column", "Maps to"])
            if cdf.empty:
                st.markdown('<p class="note">No columns yet. Upload an SOV for this account, check the mapping on Review and press Save to account - or add rows here.</p>', unsafe_allow_html=True)
            ed = st.data_editor(cdf, num_rows="dynamic", hide_index=True, key=f"acct_cols_{sel}_{p['version']}", **STRETCH, height=min(520, 60 + 35 * max(len(cdf), 3)),
                                column_config={"SOV column": st.column_config.TextColumn(required=True), "Maps to": st.column_config.SelectboxColumn("Maps to", options=FIELD_OPTIONS, required=True, width="large")})
            note = st.text_input("Note for the history", key=f"acct_cnote_{sel}", placeholder="e.g. Added the new Policy Eff column")
            if st.button("Save column changes", key=f"acct_csave_{sel}"):
                q = copy.deepcopy(p)
                old = {k: e.get("f", "-") for k, e in p["columns"].items()}
                q["columns"] = {canon_key(r["SOV column"]): {"o": str(r["SOV column"]).strip(), "f": OPTION_TO_KEY.get(r["Maps to"], "-")} for _, r in ed.iterrows() if str(r["SOV column"]).strip() not in ("", "nan")}
                lines = [f"'{v['o']}' -> {FIELD_BY_KEY[v['f']][1] if v['f'] in FIELD_BY_KEY else 'not used'}" for k, v in q["columns"].items() if old.get(k) != v["f"]]
                lines += [f"'{p['columns'][k]['o']}' removed" for k in old if k not in q["columns"]]
                if lines:
                    q["version"] = int(p["version"]) + 1
                    q["by"], q["on"] = _who(), _now()
                    q["history"].append({"v": q["version"], "on": q["on"], "by": q["by"], "note": note.strip() or "Edited columns on the Accounts page", "summary": lines[:60]})
                    lib.put_profile(q)
                    flash(f"Saved {sel} as version {q['version']} ({len(lines)} column change(s)).")
                else:
                    flash("No column changes to save.", "warn")
                st.rerun()
        with tabs[1]:
            eff = profile_effective_settings(p)
            changed_only = st.checkbox("Show only assumptions that differ from the defaults", True, key=f"acct_asm_{sel}")
            rows = [{"Setting": SETTING_INFO.get(k, (k, ""))[0], "Value": fmt_value(eff[k]), "Default": fmt_value(DEFAULTS[k]), "What it means": SETTING_INFO.get(k, ("", ""))[1]}
                    for k in PROFILE_KEYS if (not changed_only or eff[k] != DEFAULTS[k])]
            show_df(pd.DataFrame(rows, columns=["Setting", "Value", "Default", "What it means"]) if rows else pd.DataFrame({"": ["Everything is at the default - the General settings."]}))
            st.markdown('<p class="note">To change assumptions: open a SOV for this account, change them under Assumptions on Review, then press Save to account. Or download the mapping file, edit the Assumptions sheet and import it back.</p>', unsafe_allow_html=True)
        with tabs[2]:
            crow = [{"Type": "Construction" if kind == "con" else "Occupancy", "Description": e.get("d", nd), "Code": e["c"]} for kind in ("con", "occ") for nd, e in (p["codes"].get(kind) or {}).items()]
            crow += [{"Type": col, "Description": d_, "Code": c_} for col, d in (p["codes"].get("sec") or {}).items() for d_, c_ in d.items()]
            if crow:
                show_df(pd.DataFrame(crow))
            else:
                st.markdown('<p class="note">No account-specific codes. Codes you change on Review are saved here when you press Save to account.</p>', unsafe_allow_html=True)
        with tabs[3]:
            hrows = [{"Version": h.get("v"), "When": h.get("on"), "By": h.get("by"), "Note": h.get("note"), "Changes": "; ".join(h.get("summary") or [])} for h in reversed(p["history"])]
            show_df(pd.DataFrame(hrows))
        with tabs[4]:
            dn = st.text_input("Name for the copy", key=f"acct_dup_{sel}", placeholder=f"{sel} 2027")
            if st.button("Duplicate", key=f"acct_dupgo_{sel}", disabled=not dn.strip()):
                if dn.strip() in P:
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
    tabs = st.tabs(["Quick start", "The pages", "Accounts (mapping files)", "Fixing issues", "Every check", "Settings", "FAQ", "Version history"])
    with tabs[0]:
        st.markdown("""
**RMS Cleansing turns a raw SOV (statement of values) into the two files RMS needs: a location file (LOC) and an account file (ACC).**

1. **Upload** the SOV exactly as received (xlsx, xlsm or csv). The **account** (APD, DOL, Affordable Homes, Avant ...) is picked for you when the headers match its mapping file; otherwise choose it, or create a new one. Add the account name and period.
2. **Review** what the app was not sure about. Columns the account knows stay hidden. Construction and occupancy are matched to RMS codes; check the ones it flags. Change any **assumption** (dates, values, deductibles, perils, file names ...) if this SOV needs it.
3. Press **Save to account** whenever you changed the mapping, an assumption or a code. The account's mapping file is updated and its version goes up, with a note of what changed.
4. **Check & fix** works through every error and warning with plain-English help, one-click fixes and an editable table of the affected rows.
5. **Export** the LOC and ACC files (named and laid out the way the account needs), the review workbook (keep it with the account) and the package zip.

**The golden rules**
- Anything in red must be fixed before RMS import. Amber is worth a look; if it is right, *accept* it with a note.
- *Save to account* teaches **that account**. *Remember for all accounts* teaches the shared library. After a few SOVs most of Review is empty.
- Your corrections never change the original file. They are listed under *Corrections made* and written to the workbook.
""")
    with tabs[1]:
        st.markdown("""
| Page | What you do there |
|---|---|
| **1 Upload** | Drop in the SOV. Pick the sheet and header row if the app got them wrong. Choose the account (mapping file) or create a new one. Set the file name, period and notes. *Renewal?* teaches the app from last year's cleansed file. |
| **2 Review** | The **account bar** shows what has changed since the mapping file was saved and saves it. **Columns** - confirm or change how SOV columns map. **Construction / Occupancy** - confirm RMS codes (or see the account's default). **Rows** - exclude rows, remove duplicates, prorate rows with no address, spread a blanket amount. **Assumptions** - every setting of the account. |
| **3 Check & fix** | **Fix issues** is the working screen. **Exposure**, **Reconciliation**, **All checks** and an optional **Coordinates** geocoder. |
| **4 Export** | Choose SS/FF copies, file format and column layout. Download LOC, ACC, the review workbook and the zip. Each download is logged. |
| **Accounts** | One mapping file per account: view, edit the column mapping, download as Excel, import an edited file, create, duplicate, reset or delete. |
| **Library** | Everything shared across accounts: column mappings, codes, geocodes and the export history. Backup, restore and import your Repository workbook. |
""")
    with tabs[2]:
        rows = [{"Account": n, "What it is": p.get("description", "")} for n, p in profiles().items()]
        esc = lambda t: str(t).replace("|", "/")
        st.markdown("""
An **account** is a mapping file: **column mappings** (SOV header -> RMS field), **assumptions** (every setting), **codes** (construction / occupancy / roof choices) and a **version history**.
It lives in the Library, and you can download it as an Excel file (sheets *Account*, *Columns*, *Assumptions*, *Codes*, *History*), edit it in Excel, and import it back.

**Using an account.** Choose it on Upload (or let the app detect it). Its mappings, assumptions and codes are applied. Anything it does not know is flagged on Review.

**Keeping it up to date.** On Review the account bar lists every change since the file was last saved - columns, assumptions and codes. Add a note and press **Save to <account>**. The version goes up and the history records what changed, who and when. Nothing is saved until you press the button.

**Creating one.** Upload > *New account...* (or Accounts > *New account...*). Start from blank, a copy of another account, or the mapping and settings on screen. Avant and Affordable Homes are already set up from your workbooks; upload an SOV and the right account is picked for you. Use *New account* for anything else.

**Built-in accounts.** APD and DOL come with the rules found in your own files, tested against them. If you save changes to a built-in account your version replaces it; **Reset to built-in** goes back.

**What the Excel mapping file looks like**
- *Columns*: SOV column | Maps to (a field name, or - not used -)
- *Assumptions*: Key | Setting | **Value** | What it means (edit the Value column; lists use JSON)
- *Codes*: Type | Description | Code

""")
        esc2 = ["| Account | What it is |", "|---|---|"] + [f"| **{esc(r['Account'])}** | {esc(r['What it is'])} |" for r in rows]
        st.markdown("\n".join(esc2))
        st.markdown("""
**DOL, APD and Affordable Homes in detail.** DOL and APD use construction 44 and occupancy 0 for every location and the SS / FF copies. DOL takes the value from the SOV limit, the deductible from the part after the slash, cover from the Y/N exclusion columns, numbers the locations 1, 2, 3 across the file, uses the insured name for the location and the account, builds USERID1 from office, product type and the first word of the agent group, and makes storm-surge copies for flood policies only. APD uses a fixed 25,000 value and 750 deductible. **Affordable Homes** takes building / contents / time element values, earthquake and flood only for IM policies, wind and tornado where the wind column says included, fire always; the construction text gives the RMS class and the occupancy; locations are AUI1, AUI2 ...; expiry is inception + 365 days; dates are dd/mm/yyyy; files use the 143-column LOC layout.

**DESIGNCODE and the SS / FF copies.** These follow the SS & FF duplication engine. On the main rows DESIGNCODE is 1 for every location of an account that has both wind (policy type 2) and flood (policy type 4), otherwise 0. The _SS and _FF copies carry 0. SS copies keep the flood terms as windstorm, FF copies keep the fire terms as earthquake, and their ACC rows get policy types 2 and 1. The storm-surge copies are made for the policies that have flood cover; the fire-following copies for every policy.

**Avant.** Every vehicle is a location. Value = the SOV value (25,000 where it is zero or '-'); the deductible is looked up from the policy suffix (PD1 1,000, PD2 2,500, PD5 5,000, PDX 10,000); all five perils; construction 45 / occupancy 0; the location number is the row number; the location name is the VIN (policy + number when the VIN has *); the ACC account name is the first location's name and the ACC policy number is cut to 17 characters. Dates are dd/mm/yyyy, the LOC has no currencies and no building details, and the site limit equals the value.
""")
    with tabs[3]:
        st.markdown("""
**On Check & fix, pick an issue from the list on the left.** For each one you get:

1. **What it means** and **how to fix it**, in plain English.
2. **One-click fixes** - for example *Leave these rows out*, *Renumber 1, 2, 3 within each policy*, *Fill blanks from the row above*, *Set all of these to construction 44*. They change a setting or a whole group of rows and re-run every check.
3. **An editable table of the affected rows.** Type the right value and press **Apply my changes**. Only the cells you change become corrections.
4. **Accept this warning** (amber and info only) when the data is right as it is, or **Switch the check off** for the account if it never applies (press Save to account to keep that).

**Corrections made** lists every change with an *Undo* tick box, and *Undo all*.
""")
    with tabs[4]:
        esc = lambda t: str(t).replace("|", "/")
        lines = ["This table is generated from the same list the app uses to run the checks, so it is always current.", "", "| ID | Severity | Check | What it means | How to fix | One-click fixes |", "|---|---|---|---|---|---|"]
        for cid, v in CHECKS.items():
            lines.append(f"| {cid} | {v[0]} | **{esc(v[1])}** | {esc(v[2])} | {esc(v[3])} | {esc('; '.join(a['label'] for a in v[5]) or '-')} |")
        st.markdown("\n".join(lines))
    with tabs[5]:
        esc = lambda t: str(t).replace("|", "/")
        lines = ["Every assumption is stored in the account's mapping file.", "", "| Setting | What it does |", "|---|---|"]
        for k in PROFILE_KEYS:
            lab, hlp = SETTING_INFO.get(k, (k, ""))
            lines.append(f"| **{esc(lab)}** | {esc(hlp)} |")
        st.markdown("\n".join(lines))
    with tabs[6]:
        st.markdown(f"""
**Where is my work saved?** Mappings, codes and accounts are saved when you press *Save to account*, *Remember for all accounts* or *Save*. They live in the Library file in `{ss.lib.dir}`. {'This folder is permanent.' if ss.lib.persistent else '**This folder is temporary** - ask IT for a permanent folder and set it as STORE_DIR, and use Library > Download backup (or download the accounts as Excel) meanwhile.'}
Your SOV and corrections are only in this browser session. Download the review workbook to keep them.

**Why did the app leave a row out?** Rows with a value but no address or policy number are treated as totals and left out so the TIV is not double counted. Review shows them with a *Put it back* button.

**The mapping is wrong for a column.** Change it in Review > Columns, then *Save to account*.

**A code is wrong.** Change it in Review > Construction (or Occupancy). *Save to account* keeps it for this account; *Remember for all accounts* keeps it for every account.

**A new SOV from a known account has a new column.** It is flagged on Review. Map it and press *Save to account* - next time it is known.

**Can I edit a mapping file in Excel?** Yes. Accounts > Mapping file (.xlsx) > edit > Accounts > Import a mapping file. The Account name on the first sheet decides which account is updated and the version goes up.

**How do I undo a saved change?** Open the account's History tab to see what changed in each version. Edit the Columns tab or the Assumptions and save again.

**What does the geocoder do?** It is optional - RMS geocodes addresses itself on import. It is untested against your RMS tenant; use *Test one address* first.

**Something looks wrong.** Check the version below, then tell the app owner the version, the SOV and what you expected.
""")
    with tabs[7]:
        st.markdown(f"**Current version: {APP_VERSION}** ({APP_DATE}) &nbsp;·&nbsp; build `{BUILD}`")
        for v, d, items in CHANGELOG:
            st.markdown(f"**{v}** - {d}")
            st.markdown("\n".join(f"- {i}" for i in items))
        st.download_button("Download CHANGELOG.md", changelog_markdown().encode("utf-8"), "CHANGELOG.md", "text/markdown")
        c = ss.lib.counts()
        st.markdown(f'<p class="note">Library: {ss.lib.file} &nbsp;·&nbsp; {len(profiles())} accounts, {c["col_map"]:,} column mappings, {c["con"]:,} construction and {c["occ"]:,} occupancy descriptions, {c["history"]:,} exports logged.</p>', unsafe_allow_html=True)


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
            d = pd.DataFrame([{"When": e["on"], "By": e["by"], "Account": e.get("name", ""), "Period": e.get("period", ""), "Mapping file": (e.get("profile", "") + (f" v{e['profile_version']}" if e.get("profile_version") else "")).strip(),
                               "Locations": e.get("locations"), "Policies": e.get("policies"), "TIV": e.get("tiv"), "Must fix": e.get("fails"), "Open warnings": e.get("warns"),
                               "Corrections": e.get("corrections"), "Files": e.get("files"), "App": e.get("app")} for e in h])
            show_df(d.style.format({"TIV": "{:,.0f}", "Locations": "{:,.0f}", "Policies": "{:,.0f}"}))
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


# ---- main -------------------------------------------------------------------------------------------------------------
def main():
    st.set_page_config(page_title=APP_TITLE, layout="wide", initial_sidebar_state="collapsed")
    st.markdown(CSS, unsafe_allow_html=True)
    init_state()
    header()
    nav()
    ss = st.session_state
    page = ss.page
    if page not in ("Upload", "Library", "Instructions", "Accounts") and ss.raw is None:
        page = "Upload"
    try:
        {"Upload": page_upload, "Review": page_review, "Check": page_check, "Export": page_export,
         "Accounts": page_accounts, "Instructions": page_instructions, "Library": page_library}[page]()
    except st.errors.StreamlitAPIException:
        raise
    except Exception as e:  # keep the app usable and show something actionable
        st.error(f"Something went wrong on this page: {e}")
        with st.expander("Details"):
            import traceback
            st.code(traceback.format_exc())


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
