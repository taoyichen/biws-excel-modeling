# biws-excel-modeling

An AI agent skill and dual Python styling, auditing, and cross-compilation toolkit for building institutional investment banking (IB) financial models in **both Microsoft Excel (`.xlsx`) and Google Sheets** — strictly aligned with **Breaking Into Wall Street (BIWS)** conventions, Managing Director (MD) review standards, and the desktop `BIWS-Macros.xlam` add-in (`Color_Code`, `Input_Box`, `Number_Format_Cycle`, `Print_Format`, `Price_Volume_Graph`, and `Insert_TOC`).

## Contents

- `SKILL.md` - Agent skill specification covering dual surface routing (Excel `.xlsx` vs. Google Sheets Workspace agents & API v4), BIWS RGB palette rules, platform-adapted 4-part custom accounting formats, `B2` title & dynamic `ToC` contracts (`_xlfn.SHEET` in Excel vs. `=ROW()-3` + `#gid=<sheetId>` in Google Sheets), 7 real-world Google Sheets MD layout/formula safeguards, and institutional IB sign-off rules (3-Statement, DCF, LBO, M&A Merger/PPA/Accretion-Dilution).
- `scripts/biws_style.py` - Reusable `openpyxl` Excel (`.xlsx`) styling, charting, non-destructive LibreOffice `<v>` formula-caching, and MD-auditing engine (`python3 scripts/biws_style.py model.xlsx --recalc --audit --check-colors` or `--audit-only --check-colors` on exported Google Sheets `.xlsx` workbooks).
- `scripts/biws_gsheets.py` - Google Sheets API v4 (`spreadsheets.batchUpdate` / `gspread`) styling, 8-decimal exact RGB converter (preventing `#00B050` -> `#00B04F` truncation on `.xlsx` export), `#gid` `ToC` builder, dual-axis `COMBO` Price-Volume chart generator, live `includeGridData` `Color_Code` & MD linter, and `.xlsx` -> Google Sheets cross-compiler (`python3 scripts/biws_gsheets.py --from-xlsx model.xlsx --check-colors --out-json payload.json`).

## Key Features

- **Dual Excel & Google Sheets Support:** Seamlessly handles OOXML vs. Google Sheets differences — stripping Excel-only `[$$-409]` LCID tags into native Google Sheets `"$"` 4-part accounting patterns, quoting `_(0.0" x"_)` multiples, translating `=_xlfn.SHEET(...)` and `#'Tab'!A1` links into `=ROW()-3` and `#gid=<sheetId>` tab hyperlinks, enforcing ISO `yyyy-mm-dd` dates for `mmm-yy` charts, and flagging both Excel external links and Google Sheets `=IMPORTRANGE(...)` / `=GOOGLEFINANCE(...)` feeds in BIWS Red `#FF0000`.
- **Exact `BIWS-Macros.xlam` RGB Interoperability:** `#FFFF99` solid fill with `#B2B2B2` thin grey borders for editable driver cells, `#D9D9D9` grey schedule headers, `#002060` IB navy banners, `#0000FF` blue font for hardcoded constants (and text switches inside yellow boxes), `#00B050` green **strictly** for single-cell cross-sheet passthrough links, `#000000` black for same-sheet and calculated cross-sheet formulas, and `#FF0000` red for external links.
- **Automated Managing Director (MD) Hygiene Linter (`audit_biws_model` & `audit_gsheets_model`):**
  - Blocks formula errors (`#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, `#N/A`, `#NUM!`, `#ERROR!`), buried numeric constants inside formulas, and hardcoded blue values inside projected (`E`/`P`) columns.
  - Detects **dead cross-sheet links** to empty cells or missing tabs and **forward period-header mismatches** (e.g., a `2026E` column inadvertently referencing a `2027E` cell due to off-by-one column alignment).
  - Enforces **universal cross-platform formulas** (flagging `TABLE`, `LET`, `LAMBDA`, `XLOOKUP` in favor of universal Excel+Sheets algebra so 2D sensitivity matrices and exported `.xlsx` models open cleanly in every Excel version).
  - Verifies **BIWS cell-provenance font colors** (`--check-colors`) across every input, formula, and cross-sheet link.

## Validated Reference Models

- **Excel (`.xlsx`)**: 6-tab SaaS 3-Statement & DCF Model; 6-tab Industrial LBO & Multi-Tranche Debt Sweep Model.
- **Google Sheets (Live Workspace + `.xlsx`/`.pdf` Round-Trip)**: 7-tab M&A Merger, Purchase Price Allocation (PPA), Pro Forma Balance Sheet, Optional Cash-Sweep Debt Schedule, GAAP/Cash EPS Accretion-Dilution & Synergy DCF Model with closed-form 5x5 sensitivity matrices and dual-axis Price-Volume / EPS charts.

## Usage

### Excel (`.xlsx`) CLI Post-Processor & Read-Only Google Sheets Export Auditor
```bash
python3 scripts/biws_style.py path/to/model.xlsx --recalc --audit --check-colors
python3 scripts/biws_style.py path/to/gsheets_export.xlsx --audit-only --check-colors
python3 scripts/biws_style.py path/to/model.xlsx --print-mode
```

### Google Sheets API v4 Cross-Compiler & MD Linter
```bash
python3 scripts/biws_gsheets.py --from-xlsx path/to/model.xlsx --check-colors --out-json gsheets_payload.json
python3 scripts/biws_gsheets.py --audit-json spreadsheet_grid_data.json --check-colors
```
