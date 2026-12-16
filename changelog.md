# Changelog

Current version: **2.12.0** (2026-12-16)

## 2.12.0 - 2026-12-16

- Safe saving of the library (accounts, mappings, codes, fixes, history). Every save now changes only what that person changed, added or deleted, and keeps everyone else's saves - before, two people (or two copies of the app on the server) could overwrite each other's accounts, and a deleted account could come back. Saves take turns (a lock on the file), use their own temporary file, and the app picks up colleagues' changes as you work.
- A damaged library file can no longer wipe the library: it is kept aside (library.damaged-...json) and the last good copy is loaded instead. A copy of the library is kept every day in a 'backups' folder next to it (the last 14 days). Problems are shown on the Library page.
- Since last time. Each export keeps a small copy of its locations, and the account's next SOV is compared with it location by location - matched by address (street and ZIP or city, so new policy numbers at renewal do not matter), then coordinates, then policy and location number. The new 'Since last time' tab on Check & fix shows the TIV bridge (last time, gone, new, change on the same locations, now) and every location that is new, gone or changed. For the first time, compare with last year's LOC file instead (csv, txt or xlsx).
- New checks: Q46 (warning) a location's value moved 25% or more and at least 50,000; Q47 (warning) construction, occupancy, year built or stories changed, or the coordinates moved more than 1 km; Q48 (info) new locations. The review workbook has a 'Since last time' sheet.

## 2.11.0 - 2026-12-16

- Smart matching for construction and occupancy. A description is now compared with everything a person has already coded - this account's choices, the shared library and other accounts' choices - by its words and pieces of words, so typos, word order, abbreviations and extra words ('Wood frm', 'Masonry, joisted - 2 storey') no longer stop a match. Rare words count for more than common ones. A close match ('Similar', 72% or more, with a clear lead over any other code) is used before the keyword rules; a looser one (62%+) only where no rule applies. Every Similar match is shown for review with the description it was matched to ('Like'), and 'Confirm N suggested codes' saves them in one click. On a test of 675 reworded descriptions the right code went from 52% to 94%.
- Repository of fixes. On Check & fix, 'Remember these corrections for next time' saves the corrections to the account. They are made again on the account's next SOV: for the same address (street and ZIP or city, so a new policy number at renewal does not matter), the same policy, or - when you made the same change on several policies - the same text anywhere in the account. Construction / occupancy codes and coordinates typed for a location are remembered too. A correction made in the session always wins. New check Q45 (info) and the Corrections sheet say which fixes were used, when and by whom they were saved. Library > Fixes lists them: change what a fix sets or where it applies (up to every account), or delete it.
- Columns recognised from their values. When a header is new to the app, the column is matched by what it holds - ZIP codes, states, countries, currencies, years, dates, latitude / longitude (told apart as a pair) and construction or occupancy wording - and marked 'Recognised from the values' so you check it. Known headers are mapped exactly as before.
- The library, fixes and history now record the person signed in to Posit Connect, not the server's account.

## 2.10.0 - 2026-12-16

- Deductibles are never silently 0. Text such as '2% / $25,000 min', '$1,000 AOP', '$2,500 per occurrence' and '5% (min $2,500)' was not understood and went into the files as a deductible of 0. It is now read: the amount or percentage is used, words such as AOP / per occurrence are ignored, and a split deductible such as '1,000 AOP / 5% Wind' or '$5,000 AOP; 2% Named Storm' gives 1,000 to the other perils and 5% to windstorm and tornado (a separate Wind deductible column still wins). 'None', 'Nil' and '-' are 0.
- New check Q42 (critical): a deductible with no amount the app can read ('TBD'). New check Q43 (warning): a deductible read with an assumption - a minimum or maximum that the LOC cannot hold ('2% / $25,000 min' gives 2%), two amounts with no peril named ('1,000/2,500' gives the last, as before) or only a wind deductible. Both show the SOV text next to the value used, and can be corrected in the table.
- Text dates: one day / month order for the whole SOV. A date such as 13/04/2026 used to be read day first even when the account reads month first, while 03/04/2026 on the next row was read as 4 March - so one SOV could mix both orders without any warning. The app now looks at every text date: if the SOV proves the other order (a day above 12), the whole SOV is read that way and new check Q44 says so, with one click to save the order to the account. If the SOV holds both orders, the dates that do not fit are left unread and shown in Q04. Real Excel dates are not affected.
- Geocoder: the LI API key set on the server (LI_API_KEY) is no longer put into the key box, which sent it to every user's browser. It is used on the server when the box is empty.
- Files are unchanged for SOVs whose deductibles and dates were already read correctly (checked on the APD, DOL, Affordable Homes, Avant and General accounts).

## 2.9.0 - 2026-12-03

- Fix all at once. Every issue on Check & fix has 'Fix all N affected rows at once': set a value, clear it, trim it, keep the first N characters or cut a ZIP to 5 digits - on EVERY affected row, not only the first 300 shown in the table. Above the list, 'Fix everything at once' shows every one-click fix with a tick box and applies the ticked ones together, and 'Accept all open warnings' accepts the rest in one go.
- ZIP codes: the one-click ZIP fix did nothing for ZIP codes with a trailing hyphen (72012-), which is how the Affordable Homes bordereau holds 1,043 of its ZIP codes. The fix only switched on 'ZIP codes cut to 5 digits', which was already on, and that rule did not know a stray hyphen. It does now (72012- becomes 72012, a lone hyphen becomes blank). A one-click fix that is already switched on now says so instead of looking like a button that does nothing.
- Add columns to a field. Review > Columns has 'Fields fed by more than one column': pick a field (for example Premium) and add any number of SOV columns to it. It shows how the columns combine (values and premium are added, text is the first non-blank column), the total of the added columns, and saves the choice to the account.
- Affordable Homes: the raw bordereau column names are now part of the account - premium = buildprem1 + bppprem1 + olotprem1 + bincprem1, building = build1 + openlot1, contents = bpp1 + inlmar1, BI = businc1, stated TIV = section1 - checked row by row against your 202606 workbook (premium 1,877,491, TIV 373,932,448). The 'deductible' column (all 0) no longer overrides ded1. New assumption 'Windstorm deductible from a % in the wind column': 5% in wind1 is the windstorm and tornado deductible (0.05), as in the workbook (155 rows). A saved Affordable Homes is offered these with one button; nothing is changed silently.
- An SOV is matched to an account by comparing fields, not header names, so an account that knows several header names for one field (the Affordable Homes pivot names and the raw bordereau names) is still recognised.

## 2.8.0 - 2026-12-03

- Text cleaning (new group of assumptions, saved with the account), built from the Excel Cleansing Tool's AutoClean_AddressData. One rule per field - location name, street address, city, county, account / insured name - sets: which characters stay (leave as is / remove commas / as the Excel tool / letters, numbers, spaces and hyphens / letters, numbers and spaces only), words to remove (Suite, Unit, Floor, Building, County ... any list), accents, a maximum length (cut at a whole word, or at the exact length like the Excel tool's Left$) and case. Quick-add presets give the common ones in one click.
- Policy numbers and location numbers are never touched. A name that is built from the policy number (location name = policy number, the VIN fallback policy + number, an account name that falls back to the policy number) keeps it exactly. PO Box addresses are kept as they are and are still flagged by check Q15.
- 'Letters, numbers and spaces only' turns hyphens into spaces (Smith-Jones becomes Smith Jones), drops apostrophes and full stops (O'Brien becomes OBrien, Co. becomes Co) and writes & as 'and'. A comma inside a number is deleted (1,200 Main St becomes 1200 Main St); any other comma becomes a space, so words never glue together. Line breaks, tabs and non-breaking spaces become single spaces.
- What was changed is reported on Review, in the Data Assumptions sheet and in the Rules file: for each field how many values changed and which step changed them. A field with a text rule uses it instead of the 'Address text' / 'Suite / Unit / Floor' settings.
- New checks: Q40 (info) names and addresses with characters other than letters, numbers and spaces, and Q41 account / insured name longer than 60 characters, both from the Excel tool's sanity rules, each with a one-click fix that saves the matching text rule.
- Accounts, built-in accounts and Rules files made before 2.8.0 give exactly the same files as before (the new assumption defaults to no rules).

## 2.7.1 - 2026-12-02

- Dates: there were two date settings and the wrong-sounding one looked like the right one. 'Dates are day first' only changes how the app READS dates typed as text in the SOV; it never changed the files. The files are written in the format of 'Date format in the files', which stayed mm/dd/yyyy, so ticking the first one gave US dates. Now: the file setting is named clearly (dd/mm/yyyy (UK), mm/dd/yyyy (US), yyyy-mm-dd), the reading setting says what it is for, and the Dates group shows a live example from your own SOV (for example 2026-01-09 written as 09/01/2026), warns when the two disagree and has a one-click 'Write UK dates' button.
- DOL now writes UK dates (dd/mm/yyyy) in the LOC and ACC. A DOL you saved earlier keeps its rules; the Rules page offers the change with one button (nothing is changed silently). Replays of older Rules files still reproduce byte for byte.
- The Working sheet of the review workbook shows dates in the account's date format as well (it showed yyyy-mm-dd).
- Fixed: after the rules changed underneath an open assumptions group (apply a built-in update, a one-click fix, discard, restore) the group could keep showing the OLD value in a dropdown while the rules already had the new one - and pressing 'Apply and save' there would have put the old value back. Those fields now start from the new values.
- Fixed: the DOL report (and any workbook produced by a reporting tool that does not record the size of its sheets) was opened on its Cover Page - 4 rows - instead of the data sheet. The app now measures such sheets by reading them, and no longer prefers sheets called Cover, Notes, Readme, Summary and the like. The sheet list shows the real row counts.

## 2.7.0 - 2026-12-02

- Row rules (new group of assumptions, saved with the account): delete a row, or change a value, when a test is true. Fields: any mapped field, plus 'Policy suffix' (the text after the second hyphen, e.g. PD5 in CIC1006608-00-PD5). Tests: equals, contains, starts / ends with, is blank, matches a pattern, less / more than, and their opposites. They run first, in the order listed. The counts, the Excel rows and the reason appear in the reconciliation, the control totals, the review workbook and the Rules file. A quick-add list gives the common rules in one click.
- Avant: a built-in row rule removes every row whose policy suffix does not start with PD (physical damage) - CIC1006608-00-PD5 stays, -NT / -EX / -MI go. Avant now also cuts ZIP codes to 5 digits and fills every currency column on the LOC. A saved Avant keeps your rules: the Rules page offers the new built-in rules with one button.
- ZIP codes: US ZIP+4 such as 77521-2291 (or 775212291, or 77521 2291) is cut to 77521. It is the assumption 'ZIP codes cut to 5 digits', and the ZIP check now has a one-click fix for it.
- Negative premium (check Q27): two one-click fixes that save a row rule with the account - set the negative premium to 0, or delete those rows. The Excel rows and the premium difference are explained in the control totals.
- Currency: new field 'Currency' (map a SOV column such as Currency / CCY). Symbols and names are understood ($, £, EUR, Pounds ...); blank uses the account's currency. It fills every currency column of the LOC and the ACC (per policy). The Working sheet and the control totals show the currency, and a new check (Q38) flags a currency that is not recognised.
- Accepting a warning is now one click: a big 'Accept this warning' button at the top of the issue (an optional note beside it), and the next issue opens by itself.
- Rules Used / Mapping / Working sheets and the plain-English description cover the new rules. Replays of Rules files made by 2.6.x still reproduce byte for byte (the new assumptions default to off).
- Fixed (2.6.1): 2.6.0 would not start on Posit Connect (Python 3.11) because of a backslash inside an f-string expression in the FAQ text.

## 2.6.0 - 2026-12-02

- Rules rebuilt from the ground up. An account is its rules: mapping, every assumption and the codes. They are saved the moment you change them - there is no Save button - and a numbered version is frozen automatically the first time you download, so every output names the exact rules that made it. Edit, see the result, download: nothing to remember.
- A Rules file (Rules_Used.json) is written with every output, and the review workbook has a Rules Used sheet. They hold the full mapping (every SOV column, where each mapping came from), all 76 assumptions as used, the code chosen for every construction / occupancy description, your run decisions (rows excluded, corrections, accepted warnings), a fingerprint of the input file and a fingerprint of each output file. An Excel mapping file of the same rules is in the ZIP too.
- Replay: load the SOV, load the Rules file, and the app rebuilds the files and proves they are byte-for-byte the same as the originals. A Rules file also restores an account, and applies to a renewal SOV.
- Clear: every assumption is in one place, grouped by what it does, each with its meaning and its default, with a mark on those changed since the last version, and a plain-English description of how the account is processed. The editor is generated from one registry, so the screen, the workbook and the mapping file can never disagree.
- Accounts now store every assumption explicitly, not only those that differ from the app's defaults, so a later change to a default can never alter an old account. Versions can be compared, restored, or downloaded as an Excel mapping file.
- The shared 'Remember for all accounts' buttons are gone: rules belong to the account, and the shared library only suggests. The Accounts page is now Rules.

## 2.5.0 - 2026-12-01

- Excel binary workbooks (.xlsb) can be uploaded. The app reads them itself - nothing new to install - and a 104,000-row bordereau loads in about 6 seconds. Sheet list, header detection and row numbers work as for .xlsx.
- File format fixed: choosing CSV now gives a .csv file name whatever the account's file-name pattern says (the patterns had .txt written into them). Existing saved accounts are converted to the {ext} pattern automatically.
- The review workbook now holds the complete final LOC and ACC exactly as exported - every row, including the storm-surge and fire-following copies - however large (a 163,000-row APD LOC builds in about 20 seconds). Previously the LOC was left out above about 4 million cells and sheets stopped at 40-60 thousand rows. Numbers are stored as numbers; postcodes, dates and anything with leading zeros stay text. Tick box to leave them out.
- Control totals: locations, accounts, TIV and premium compared across the SOV as received, the cleansed data and the final LOC / ACC files, with differences explained or flagged. Also shows file row counts, TIV by peril, storm-surge / fire-following totals and integrity checks (every LOC account has an ACC line, no duplicate location numbers). Shown on the Export page, as a new tab on Check & fix, as the first sheet of the review workbook, as Control_Totals.csv in the ZIP and in the export history.
- Reasons for differences are now complete: they also cover default values used for zero / blank / '-' values and premium taken from the first row. The SOV figures are now always the SOV as received - they no longer change when you correct a value on the Check page.
- Fixed: the Export controls (file format, columns, SS / FF copies) and the Upload fields (account name, period, line of business, prepared / checked by, notes) dropped every second change, because their default moved with the value being edited. This is the other half of 'CSV stays TXT'. They now keep their value.
- New check Q37: a policy whose premium, added up over its rows, is bigger than the total value of its locations (typically a policy-level premium repeated on every row). One-click fix: count the premium once per policy.
- A damaged upload now shows a clear message instead of an error page.
- Fixed: every download used to throw away the computed result and the built workbook (a full recompute, and the ZIP button then pointed at a file that no longer existed). Downloads no longer disturb anything.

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

