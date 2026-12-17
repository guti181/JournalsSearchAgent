# CLAUDE.md

## What this project is

Two agents live in this repo: the **journal agent** (below, `generator.py`) and the **excellence agent** (`excellence_generator.py`, see the last section).

**JournalsSearchAgent** is a small Flask tool for the Hebrew University library (Savion). A librarian uploads two raw Excel workbooks and gets back a **single self-contained HTML page** — a bilingual (Hebrew RTL / English LTR) search UI that tells researchers whether a journal or book publisher is eligible for open-access (OA) publishing funding. The page is meant to be pasted into the library website.

- **keren** workbook = "Keren" (the University Open Access Fund) eligibility lists: many tabs (JCR, Law, Humanities, Business_Admin (AJG), Math_ERA, CS_Conferences, `*_Books`, …).
- **agreement** workbook = publisher agreements (ACS, Sage, Lyell, ACM, Springer, T&F, RSC, …) — journals publishable at no/reduced cost.

## Layout

```
flask_html_generator/
  app.py                     Flask app (port 5050): upload form -> generate_outputs -> download HTML or ZIP
  generator.py               All data processing (clean -> myName -> HTML dataset). ~800 lines, pandas
  templates/index.html       Upload form (Jinja, shows `error`)
  templates/app_template.html  The OUTPUT page template with __BOOKS__ / __JOURNALS__ placeholders
  requirements.txt           flask, pandas, openpyxl
  README.txt                 Running notes + history of behavior decisions
.gitignore                   ignores flask_html_generator/outputs, uploads, __pycache__
```

No tests, no linter, no CI. Branch: `develop` (also the main branch).

## Run

```powershell
cd flask_html_generator
pip install -r requirements.txt
python app.py        # http://127.0.0.1:5050 (binds 0.0.0.0, debug off)
```

`app.py` creates `uploads/` and `outputs/` next to itself (gitignored). Only `.xlsx` accepted. Checkbox "include cleaned Excel files" -> ZIP with html + cleaned + processed workbooks for both; otherwise only the HTML.

## Pipeline (generator.generate_outputs)

1. **Validate "Ignore sheets"** (`processable_sheet_names`): optional control sheet in either workbook. Single populated column; first non-empty cell is a header, the rest are sheet names to skip. Raises `ValueError` if more than one populated column or if a listed sheet doesn't exist (exact match, case/space-sensitive). Validation runs for both files *before* any output is written.
2. **Clean keren** (`clean_keren_workbook`): per-sheet header detection (row containing "issn"), trims trailing "Source:" footer block, picks name + ISSN columns (`keren_detect_name_issn`, with hard-coded per-sheet overrides for Law, Humanities, Business_Admin (AJG), Math_ERA, CS_Conferences), renames name col to `Journal Name`, drops "book series" rows and series/collection rows lacking ISSN. Sheets ending `_Books` are merged into one `Books` sheet (`Book Publisher`) with publisher dedup via `publisher_key` / `choose_preferred_publisher` (prefers "X University Press" over "X Press"; "University of …" ranks lower). `Menu` sheet skipped.
3. **Clean agreement** (`clean_agreement_workbook`): keeps name + ISSN/identifier columns per sheet; name overrides in `AGREEMENT_NAME_OVERRIDES` (Lyell, ACM, Sage); Lyell drops book series; Sage keeps the JIF percentile / ">90" column renamed `Open Access Fund Better`.
4. **Rebuild `myName` / `name_changed`** (`rebuild_myname_on_cleaned_workbooks`): union-find (`DSU`) clusters rows across *both* workbooks by shared ISSN; the canonical name per cluster is the first-seen name, preferring non-ALL-CAPS (`choose_canonical_name`). `name_changed = "X"` when the row's original name differs. Books use their own name. Then Sage `Open Access Fund Better` is **recomputed**: "X" if the Sage row's `myName` appears in keren's `JCR JIF >90` sheet.
5. **Build HTML** (`build_html_from_processed` + `merge_html_items`): rows from keren (excluding `CS_Conferences` from journals) and agreement become items; merged again by ISSN (or lowercased name when no ISSN). Per item: `displayName`, `uniqueLabel` (name + dashed ISSNs), `names`, `normSearchIssns`, `isInKeren`, `agreementTabs`, `agreementPublisher` (ACS > Sage > first tab), `sageHasOpenFund`. Serialized as JSON and substituted for `__BOOKS__` / `__JOURNALS__` in `app_template.html`.

Output files are timestamped: `keren_clean__`, `agreement_clean__`, `keren_processed__`, `agreement_processed__`, `open_access_search__*.html`.

## Generated HTML (app_template.html)

- Self-contained; all CSS scoped under `#appRoot` (no `:root`, no `body` styling, no `documentElement` changes) so it can be embedded in another site. Keep it that way.
- Language toggle he/en via `I18N` dict + `oa-ltr` class. Note: the `en` dict's `journalFoundSageNoFund` / `journalFoundSageWithFund` are still Hebrew text (existing quirk).
- Search: ISSN detection when query is digits/dashes or has `(issn,…)`; name matching on `names`/`displayName` (README says displayName only — code currently checks `names` too, which equals `[displayName]` for generated items). Max 50 results.
- Result messaging (`agreementJournalMessage`, `chooseResult`): agreement tab -> agreement message (ACS special, Sage with/without fund); else in keren -> fund conditions; books -> publisher fund message.
- **Time-sensitive hard-coded bits** to revisit each year:
  - Quota-exhausted override for `springer`, `t&f`, `royal society of chemistry` in `agreementJournalMessage` (comment says restore default in **January 2027**).
  - Google Form URL (appears in `bookFound`, `journalFoundKeren`, `journalFoundSageWithFund`, he+en) — last commit updated it to the 2026-27 form.
  - `if (false & info.isProbablyNonChrome)` — Chrome-only block is intentionally disabled; only the Android "may not be Chrome" warning is active.
- Contact addresses embedded: openaccess@savion.huji.ac.il, shirpe@savion.huji.ac.il.

## Conventions / gotchas

- Name matching is case-insensitive; ISSNs are normalized to 8 chars of digits/X (`norm_issn`), displayed dashed (`dashed_issn`); only valid 8-char ISSNs go to search (`valid_norm_issn`).
- Many behaviors are tuned to match historical manually-produced outputs (see README.txt "Canonical myName selection" notes) — don't "simplify" heuristics without comparing output against a known-good HTML.
- Sheet names are truncated to 31 chars on write (Excel limit).
- Template placeholders `__BOOKS__` / `__JOURNALS__` are plain `str.replace`; don't introduce those literals elsewhere in the template.
- `generator.py` (journal agent) must keep its behavior; the excellence agent only imports helpers from it.
- Commit style: short imperative messages (e.g. "Update keren form link to 2026-27").

## Excellence agent

- Input: ONE keren-style workbook. Only the sheets in `SHEET_SPECS` (excellence_generator.py) are read; everything else, including "Ignore sheets", is ignored. Missing sheet -> clear `ValueError`.
- UI (`templates/excellence_template.html`, bilingual he/en with a language toggle like the journal agent; Hebrew is the default): faculty dropdown -> (book/article radio only for faculties with books) -> name/ISSN search. `FACULTIES` (Hebrew name, English name, group, in the order of the translation doc) and `GROUP_RULES` in the generator define which sheets each faculty checks; they are injected as `__FACULTIES__` next to `__BOOKS__` / `__JOURNALS__`.
- Items carry `sheets` (keys such as JCR, LAW, HUM_SS_BOOKS); the page filters the search list to the selected faculty's sheets, so any suggestion that can be picked is eligible. No category restriction (pending an answer from the business owners).
- `HUM+SS_Books` and `LAW_Books` stay separate lists but publisher names are unified across them (same `publisher_key` dedup as the journal agent). `CS_Conferences` has no ISSN: name search only.
- Result texts: "found" = the journal/publisher meets the eligibility requirements for the lottery; the default text under the search box (also shown when nothing matches) says only items found in the search qualify. Hebrew and English live in the `I18N` dict of the template.
- Flask route `POST /generate-excellence`; same optional ZIP with cleaned + processed workbooks.
