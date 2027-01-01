---
name: biws-excel-modeling
description: Build and style investment banking (IB) financial models in BOTH Microsoft Excel (.xlsx) and Google Sheets using strict Breaking Into Wall Street (BIWS) formatting, cell-provenance color coding, 4-part custom accounting number formats, dynamic Table of Contents, and Managing Director (MD) modeling conventions. Use whenever the user asks for a BIWS model, investment banking spreadsheet, Wall Street 3-statement model, DCF, LBO, M&A merger model, trading comps, precedent transactions, sensitivity tables, or institutional IB formatting in either Excel (.xlsx) or Google Sheets.
---
# BIWS Financial Modeling (Microsoft Excel & Google Sheets)

Build institutional-grade investment banking financial models in **both Microsoft Excel (`.xlsx`) and Google Sheets** that strictly follow Breaking Into Wall Street (BIWS) formatting conventions, pass Managing Director (MD) model review, and maintain full round-trip compatibility with desktop `BIWS-Macros.xlam` (`Color_Code`, `Input_Box`, `Number_Format_Cycle`, `Print_Format`, `Price_Volume_Graph`, and `Insert_TOC`).

## Surface Routing: Excel (`.xlsx`) vs. Google Sheets

1. **Microsoft Excel (`.xlsx`)**: Use when the user asks for Excel, `.xlsx`, or a local workbook file. Build with `openpyxl` + `scripts/biws_style.py`, audit with `audit_biws_model(wb)`, and cache formula results non-destructively via `recalc_and_cache_values(out_path)`.
2. **Google Sheets (Online Spreadsheet)**: Use when the user asks for Google Sheets, an online/Workspace spreadsheet, or converts an existing model to Google Sheets:
   - **Native Workspace Agent Workflow (`drive:create_file` + `sheets_agent:call`)**: Load the platform's Google Sheets skill, create an empty spreadsheet (`mime_type="application/vnd.google-apps.spreadsheet"`, `text_content=""`), pass the full tab/formula architecture in `<your_specific_mission>` (reusing `Sheet1` as `ToC` so no blank default tab remains), and pass the explicit **BIWS Google Sheets Style Contract** below in `<explicit_user_style_overrides>`. Read back via `drive:read_file_content` to verify zero formula errors or missing tabs.
   - **Programmatic Google Sheets API v4 / `gspread` Workflow (`scripts/biws_gsheets.py`)**: Import `scripts/biws_gsheets.py` to generate native `spreadsheets.batchUpdate` requests (`gsheets_init_sheet_requests`, `gsheets_input_box_request`, `gsheets_banner_or_header_request`, `gsheets_total_row_request`, `gsheets_column_chart_request`, `gsheets_price_volume_chart_request`), run BIWS `Color_Code` and MD audits against `spreadsheets.get(includeGridData=True)` payloads (`build_gsheets_color_code_requests`, `audit_gsheets_model`, `build_gsheets_toc_requests`), or cross-compile an audited `.xlsx` workbook directly into Google Sheets API v4 JSON payloads (`python3 scripts/biws_gsheets.py --from-xlsx model.xlsx --out-json payload.json`).

## Bundled Helper Scripts

- **`scripts/biws_style.py` (Excel `.xlsx` Engine)**:
  - `init_biws_sheet`, `style_input_box`, `set_number_format`, `style_section_banner`, `style_table_headers`, `style_ratio_row`, `style_total_row`, `autofit_columns`.
  - `cagr_formula`, `error_wrap`, `flip_sign_formula`, `style_ib_column_chart`, `add_price_volume_chart`.
  - `finalize_biws_workbook` (`apply_color_code` + `insert_toc` + `reset_workbook_views`), `audit_biws_model`, and `recalc_and_cache_values` (`python3 scripts/biws_style.py model.xlsx --recalc --audit`).
- **`scripts/biws_gsheets.py` (Google Sheets API v4 & Cross-Compilation Engine)**:
  - `hex_to_gsheets_rgb`, `GSHEETS_BIWS_FORMATS`, `excel_fmt_to_gsheets`, `excel_formula_to_gsheets`.
  - `gsheets_init_sheet_requests`, `gsheets_input_box_request`, `gsheets_banner_or_header_request`, `gsheets_total_row_request`, `gsheets_column_chart_request`, `gsheets_price_volume_chart_request`, `build_gsheets_toc_requests`.
  - `build_gsheets_color_code_requests`, `audit_gsheets_model`, and `xlsx_to_gsheets_payloads`.

## Strict BIWS Formatting & Cross-Platform Adaptation Rules

### 1. Exact RGB Palette & Cell-Provenance Color Coding (Identical Across Excel & Google Sheets)

BIWS desktop macros (`Ctrl+Shift+C` / `Ctrl+Shift+P`) check exact RGB equality (`RGB(255, 255, 255)` or `RGB(255, 255, 153)`), and Google Sheets API v4 maps those exact values to `0.0–1.0` float RGB channels (`hex_to_gsheets_rgb`):

- **Typography**: `Calibri`, `11pt` for schedules (`12pt` on `ToC`, `14pt` bold for `B2` sheet titles), gridlines hidden (`showGridLines=False` in Excel; `hideGridlines: true` in Google Sheets).
- **Hardcoded Numeric Constants**: Blue font `#0000FF` (`RGB(0, 0, 255)`).
- **Text / Dropdown Switches Inside Yellow Input Boxes**: Blue font `#0000FF` inside `#FFFF99` boxes (e.g., `"Base Case"`), while text labels on white cells stay Black `#000000`.
- **Same-Sheet Formulas & Cross-Sheet Math**: Black font `#000000` (`RGB(0, 0, 0)`), including formulas inside `#FFFF99` boxes.
- **Pure Single-Cell Cross-Sheet Links**: Green font `#00B050` (`RGB(0, 176, 80)`) **only** for direct single-cell passthrough references (`=Assumptions!C7` or `='Income Statement'!$F$12`) with **no** arithmetic/comparison operators (`+`, `-`, `*`, `/`, `%`, `^`, `<`, `>`, `<=`, `>=`, `<>`, `&`) and **no** wrapping functions (`SUM`, `INDEX`, `IFERROR`, `IMPORTRANGE`).
- **External Workbook / Live Data Links**: Red font `#FF0000` (`RGB(255, 0, 0)`) for external Excel workbooks (`='[Data.xlsx]Tab'!B5`) **and** Google Sheets external/live data feeds (`=IMPORTRANGE(...)`, `=GOOGLEFINANCE(...)`).
- **Editable Driver Input Boxes**: Solid yellow fill `#FFFF99` (`RGB(255, 255, 153)`) with thin 4-sided `#B2B2B2` (`RGB(178, 178, 178)`) grey borders (`SOLID` in Google Sheets). Keep dense historical statement rows on white backgrounds with `#0000FF` blue font.
- **Headers & Section Banners**: `#D9D9D9` grey fill with bold black text and thin black bottom border for schedule headers, or `#002060` IB dark navy fill with bold white text for primary banners.

### 2. Platform-Specific 4-Part Number Formats & `ToC` Differences

Never copy Excel-only `[$$-409]` LCID tags, `_xlfn.SHEET`, or `#'Tab'!A1` links verbatim into Google Sheets:

| Feature | Microsoft Excel (`.xlsx` / `biws_style.py`) | Google Sheets (`sheets_agent` / `biws_gsheets.py`) |
| :--- | :--- | :--- |
| **Top & Total Currency (`currency_int`)** | `_([$$-409]* #,##0_);_([$$-409]* (#,##0);_([$$-409]* "-"_);_(@_)` | `_("$"* #,##0_);_("$"* (#,##0);_("$"* "-"_);_(@_)` |
| **Interior Dollar Rows (`accounting_int`)** | `_(* #,##0_);_(* (#,##0);_(* "-"_);_(@_)` | `_(* #,##0_);_(* (#,##0);_(* "-"_);_(@_)` |
| **Per-Share / Price (`currency_dec`)** | `_([$$-409]* #,##0.00_);_([$$-409]* (#,##0.00);_([$$-409]* "-"??_);_(@_)` | `_("$"* #,##0.00_);_("$"* (#,##0.00);_("$"* "-"??_);_(@_)` |
| **Percentages (`percent`)** | `_(0.0%_);(0.0%);_("–"_);_(@_)` | `_(0.0%_);(0.0%);_("–"_);_(@_)` |
| **Multiples (`multiple`)** | `_(0.0 x_);(0.0 x);_("–"_);_(@_)` | `_(0.0" x"_);(0.0" x");_("–"_);_(@_)` |
| **`ToC` Tab Number (`B5:B...`)** | `=_xlfn.SHEET(INDIRECT("'"&D5&"'!A1"))` | `=ROW()-3` (Google Sheets has no `SHEET()` function) |
| **`ToC` Internal Link (`D5:D...`)** | `#'Executive Summary'!A1` | `#gid=<sheetId>` (`textFormat.link` or `=HYPERLINK("#gid=...", ...)`) |
| **External Link (`#FF0000` Red)** | `='[Book.xlsx]Sheet1'!B5` | `=IMPORTRANGE("spreadsheet_id", "Sheet1!B5")` / `=GOOGLEFINANCE(...)` |

- **Currency `$` Placement**: Show `$` (`currency_int`) **only** on the top monetary row of a schedule and on subtotal/total rows; interior monetary rows use `accounting_int`.
- **Double-Underline Discipline**: Reserve double bottom borders (`double` in Excel, `DOUBLE` in Google Sheets) strictly for the **terminal bottom line** of a schedule or valuation bridge, with at least one blank separator row before any memo rows below.

### 3. `B2` Sheet Title, Margin Spacer & Front `ToC` Contract

1. Keep Column `A` narrow (`width = 3` in Excel; `28px` in Google Sheets) as a clean left margin and begin titles, headers, and row labels in Column `B`.
2. Write every tab's descriptive title and unit convention in `B2` (Calibri 14pt Bold, e.g., `"Consolidated Income Statement ($ in Millions, except per-share data)"`) so `ToC` column `C` (`Sheet Name`) mirrors `B2` automatically.
3. On Google Sheets builds via `sheets_agent:call`, always rename/reuse the default `Sheet1` tab for `ToC` so no orphan empty tab remains.

## Core Investment Banking Modeling Architecture & MD Sign-Off Rules

1. **Tab Ordering (Left to Right)**:
   - `ToC` -> `Executive Summary` -> `Assumptions` (Global Controls & Scenario Switch `1 = Base, 2 = Upside, 3 = Downside` via `CHOOSE`/`INDEX`) -> `IS` -> `BS` -> `CFS` -> Valuation / Supporting Tabs (`DCF`, `LBO Summary`, `Operating & Debt`, `Trading Comps`, `Precedent Transactions`).
2. **Aligned Time Axis & Non-Colliding Side-by-Side Gutters**:
   - Keep identical historical (`A`) and projected (`E`) column letters across `IS`, `BS`, `CFS`, and aligned driver grids, with a thin vertical divider between the last historical and first projected column and uniform left-to-right formulas across every row.
   - Insert a dedicated blank spacer column (`width = 3–4` / `36px`) between side-by-side schedules (`Sources` vs. `Uses`, `DCF Bridge` vs. `Exit Cross-Check`). Never shrink a column to `width = 4` if a wider stacked table above or below uses that column for data (`###` trap); instead keep the gap column at its natural period width and merge wide card labels across adjacent columns.
3. **Zero Buried Constants & Zero Blue Projections**:
   - Never bury magic constants inside formulas (`=IS!F6*0.11`); house every operating, working-capital, fee-amortization, tax, and debt-repayment driver in a `#FFFF99` yellow input box on `Assumptions`.
   - Projected (`E`/`P`) columns on statements and returns tabs must be 100% formula-driven (`#000000` black or `#00B050` pure cross-sheet green). Verify with `audit_biws_model` (Excel) or `audit_gsheets_model` (Google Sheets).
4. **DCF, 3-Statement & LBO Technical Rigor**:
   - **Balance Sheet Integrity**: Include `Balance Check (Assets - L&E)` (`0.00` in every period) and `=IF(ABS(Check)<0.01, "OK", "ERROR")`, using non-circular beginning-debt interest (or a `Circ Switch` defaulting to `0 = Beginning Debt`).
   - **DCF Mid-Year Switch & Valuation Cross-Checks**: Include a `Mid-Year Discounting Convention` switch (`1 = On, 0 = Off`), discount Gordon Growth Terminal Value by `(5 - 0.5 * Switch)` periods while discounting Exit Multiple Terminal Value from full Year `5.0`, report implied exit multiple and implied perpetual growth cross-checks, and verify the WACC/TGR sensitivity table center cell equals the DCF bridge share price.
   - **LBO Fee Amortization & Cash Sweep**: Ensure `Total Sources = Total Uses`, amortize capitalized Debt Financing Fees non-cash over the debt tenor (deductible in `EBT`, added back in `FCF`), guard debt paydown with `MIN(Beginning_Debt, ...)`, and label combined historical P&L / closing debt base columns `"2025A / PF"`.
   - **Dual-Axis Price-Volume & IB Column Charts**: Plot Volume (`#B4C6E7` columns) on the right secondary axis behind Share Price (`#002060` dark navy line) on the left primary axis with a bottom legend (`add_price_volume_chart` in Excel; `gsheets_price_volume_chart_request` `COMBO` chart in Google Sheets).
5. **Cross-Platform Portable Formula Subset**:
   - Use functions supported identically by **both** Excel and Google Sheets (`SUM`, `SUMIFS`, `INDEX`, `MATCH`, `CHOOSE`, `OFFSET`, `NPV`, `IRR`, `XIRR`, `XNPV`, `YEARFRAC`, `IFERROR`, `MIN`, `MAX`, `ABS`, `INDIRECT`) so models round-trip cleanly between Google Sheets and `.xlsx` without `#NAME?` errors.
