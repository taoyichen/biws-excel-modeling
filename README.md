# biws-excel-modeling

An AI agent skill and dual Python styling, auditing, and cross-compilation toolkit for building institutional investment banking (IB) financial models in **both Microsoft Excel (`.xlsx`) and Google Sheets** — strictly aligned with **Breaking Into Wall Street (BIWS)** conventions, Managing Director (MD) review standards, and the desktop `BIWS-Macros.xlam` add-in (`Color_Code`, `Input_Box`, `Number_Format_Cycle`, `Print_Format`, `Price_Volume_Graph`, and `Insert_TOC`).

## Contents

- `SKILL.md` - Agent skill specification covering dual surface routing (Excel `.xlsx` vs. Google Sheets Workspace agents & API v4), BIWS RGB palette rules, platform-adapted 4-part custom accounting formats, `B2` title & dynamic `ToC` contracts (`_xlfn.SHEET` in Excel vs. `=ROW()-3` + `#gid=<sheetId>` in Google Sheets), and MD sign-off rules.
- `scripts/biws_style.py` - Reusable `openpyxl` Excel (`.xlsx`) styling, charting, non-destructive LibreOffice `<v>` formula-caching, and MD-auditing engine (`python3 scripts/biws_style.py model.xlsx --recalc --audit`).
- `scripts/biws_gsheets.py` - Google Sheets API v4 (`spreadsheets.batchUpdate` / `gspread`) styling, `#gid` `ToC` builder, dual-axis `COMBO` Price-Volume chart generator, live `includeGridData` `Color_Code` & MD linter, and `.xlsx` -> Google Sheets cross-compiler (`python3 scripts/biws_gsheets.py --from-xlsx model.xlsx --out-json payload.json`).

## Key Features

- **Dual Excel & Google Sheets Support:** Seamlessly handles OOXML vs. Google Sheets differences — stripping Excel-only `[$$-409]` LCID tags into native Google Sheets `"$"` 4-part accounting patterns, quoting `_(0.0" x"_)` multiples, translating `=_xlfn.SHEET(...)` and `#'Tab'!A1` links into `=ROW()-3` and `#gid=<sheetId>` tab hyperlinks, and flagging both Excel external links and Google Sheets `=IMPORTRANGE(...)` / `=GOOGLEFINANCE(...)` feeds in BIWS Red `#FF0000`.
- **Exact `BIWS-Macros.xlam` RGB Interoperability:** `#FFFF99` solid fill with `#B2B2B2` thin grey borders for editable driver cells, `#D9D9D9` grey schedule headers, `#002060` IB navy banners, `#0000FF` blue font for hardcoded constants (and text switches inside yellow boxes), `#00B050` green **strictly** for single-cell cross-sheet passthrough links, `#000000` black for same-sheet and calculated cross-sheet formulas, and `#FF0000` red for external links.
- **Institutional IB Charts & MD Hygiene Linter:** Includes `style_ib_column_chart` / `gsheets_column_chart_request`, dual-axis `add_price_volume_chart` / `gsheets_price_volume_chart_request` (left Share Price line in front of right-axis Volume bars), and `audit_biws_model` / `audit_gsheets_model` to block buried constants in formulas or hardcoded blue values in projected columns.
- **Round-Trip Safe:** Uses universal Excel + Google Sheets functions (`SUM`, `SUMIFS`, `INDEX`, `MATCH`, `CHOOSE`, `NPV`, `IRR`, `YEARFRAC`, `IFERROR`) so models exported from Google Sheets to `.xlsx` (or cross-compiled from `.xlsx` to Google Sheets) open cleanly with zero `#NAME?` errors.

## Usage

### Excel (`.xlsx`) CLI Post-Processor & MD Linter
```bash
python3 scripts/biws_style.py path/to/model.xlsx --recalc --audit
python3 scripts/biws_style.py path/to/model.xlsx --print-mode
```

### Google Sheets API v4 Cross-Compiler & MD Linter
```bash
python3 scripts/biws_gsheets.py --from-xlsx path/to/model.xlsx --out-json gsheets_payload.json
python3 scripts/biws_gsheets.py --audit-json spreadsheet_grid_data.json
```
