---
name: biws-excel-modeling
description: Build and style investment banking (IB) financial models in BOTH Microsoft Excel (.xlsx) and Google Sheets using strict Breaking Into Wall Street (BIWS) formatting, cell-provenance color coding, 4-part custom accounting number formats, dynamic Table of Contents, and Managing Director (MD) modeling conventions. Use whenever the user asks for a BIWS model, investment banking spreadsheet, Wall Street 3-statement model, DCF, LBO, M&A merger model, trading comps, precedent transactions, sensitivity tables, or institutional IB formatting in either Excel (.xlsx) or Google Sheets.
---
# BIWS Financial Modeling (Microsoft Excel & Google Sheets)

Build institutional-grade investment banking financial models in **both Microsoft Excel (`.xlsx`) and Google Sheets** that strictly follow Breaking Into Wall Street (BIWS) formatting conventions, pass Managing Director (MD) model review, and maintain full round-trip compatibility with desktop `BIWS-Macros.xlam` (`Color_Code`, `Input_Box`, `Number_Format_Cycle`, `Print_Format`, `Price_Volume_Graph`, and `Insert_TOC`).

## Surface Routing: Excel (`.xlsx`) vs. Google Sheets

1. **Microsoft Excel (`.xlsx`)**: Use when the user asks for Excel, `.xlsx`, or a local workbook file. Build with `openpyxl` + `scripts/biws_style.py`, audit with `audit_biws_model(wb, check_colors=True)`, and cache formula results non-destructively via `recalc_and_cache_values(out_path)`.
2. **Google Sheets (Online Spreadsheet)**: Use when the user asks for Google Sheets, an online/Workspace spreadsheet, or converts an existing model to Google Sheets:
   - **Native Workspace Agent Workflow (`drive:create_file` + `sheets_agent:call`)**: Load the platform's Google Sheets skill, create an empty spreadsheet (`mime_type="application/vnd.google-apps.spreadsheet"`, `text_content=""`), pass the full tab/formula architecture in `<your_specific_mission>` (reusing `Sheet1` as `ToC` so no blank default tab remains), and pass the explicit **BIWS Google Sheets Style Contract** below in `<explicit_user_style_overrides>`. For complex 6+ tab models, split `sheets_agent:call` into **2 sequential passes** (Pass 1: `ToC`, `Assumptions`, core statements/PPA/debt schedules; Pass 2: valuation/sensitivities, `Executive Summary` + charts, and final `ToC` `#gid` links), then export `.xlsx` and `.pdf` via `drive:download_file_content` to run `biws_style.py --audit-only --check-colors` and visually inspect rendered PDF pages.
   - **Programmatic Google Sheets API v4 / `gspread` Workflow (`scripts/biws_gsheets.py`)**: Import `scripts/biws_gsheets.py` to generate native `spreadsheets.batchUpdate` requests (`gsheets_init_sheet_requests`, `gsheets_input_box_request`, `gsheets_banner_or_header_request`, `gsheets_total_row_request`, `gsheets_column_chart_request`, `gsheets_price_volume_chart_request`), run BIWS `Color_Code` and MD audits against `spreadsheets.get(includeGridData=True)` payloads (`build_gsheets_color_code_requests`, `audit_gsheets_model`, `build_gsheets_toc_requests`), or cross-compile an audited `.xlsx` workbook directly into Google Sheets API v4 JSON payloads (`python3 scripts/biws_gsheets.py --from-xlsx model.xlsx --check-colors --out-json payload.json`).

## Bundled Helper Scripts

- **`scripts/biws_style.py` (Excel `.xlsx` & Exported Google Sheets Auditor)**:
  - `init_biws_sheet`, `style_input_box`, `set_number_format`, `style_section_banner`, `style_table_headers`, `style_ratio_row`, `style_total_row`, `autofit_columns`.
  - `cagr_formula`, `error_wrap`, `flip_sign_formula`, `style_ib_column_chart`, `add_price_volume_chart`.
  - `finalize_biws_workbook` (`apply_color_code` + `insert_toc` + `reset_workbook_views`), `audit_biws_model`, and `recalc_and_cache_values` (`python3 scripts/biws_style.py model.xlsx --recalc --audit --check-colors` or `--audit-only --check-colors` on exported Google Sheets `.xlsx` files).
- **`scripts/biws_gsheets.py` (Google Sheets API v4 & Cross-Compilation Engine)**:
  - `hex_to_gsheets_rgb` (8-decimal float precision so `#00B050` exports back to `.xlsx` as exact `#00B050` rather than `#00B04F`), `GSHEETS_BIWS_FORMATS`, `excel_fmt_to_gsheets`, `excel_formula_to_gsheets`.
  - `gsheets_init_sheet_requests`, `gsheets_input_box_request`, `gsheets_banner_or_header_request`, `gsheets_total_row_request`, `gsheets_column_chart_request`, `gsheets_price_volume_chart_request`, `build_gsheets_toc_requests`.
  - `build_gsheets_color_code_requests`, `audit_gsheets_model`, and `xlsx_to_gsheets_payloads`.

## Strict BIWS Formatting & Cross-Platform Adaptation Rules

### 1. Exact RGB Palette & Cell-Provenance Color Coding (Identical Across Excel & Google Sheets)

BIWS desktop macros (`Ctrl+Shift+C` / `Ctrl+Shift+P`) check exact RGB equality (`RGB(255, 255, 255)` or `RGB(255, 255, 153)`), and Google Sheets API v4 maps those exact values to `0.0–1.0` float RGB channels (`hex_to_gsheets_rgb` with 8-decimal precision):

- **Typography**: `Calibri`, `11pt` for schedules (`12pt` on `ToC`, `14pt` bold for `B2` sheet titles), gridlines hidden (`showGridLines=False` in Excel; `hideGridlines: true` in Google Sheets).
- **Hardcoded Numeric Constants**: Blue font `#0000FF` (`RGB(0, 0, 255)`).
- **Text / Dropdown Switches Inside Yellow Input Boxes**: Blue font `#0000FF` inside `#FFFF99` boxes (e.g., `"Base Case"` or `"–"` historical placeholders), while text labels on white cells stay Black `#000000`.
- **Same-Sheet Formulas & Cross-Sheet Math**: Black font `#000000` (`RGB(0, 0, 0)`), including formulas inside `#FFFF99` boxes.
- **Pure Single-Cell Cross-Sheet Links**: Green font `#00B050` (`RGB(0, 176, 80)`) **only** for direct single-cell passthrough references (`=Assumptions!C7` or `='Income Statement'!$F$12`) with **no** arithmetic/comparison operators (`+`, `-`, `*`, `/`, `%`, `^`, `<`, `>`, `<=`, `>=`, `<>`, `&`) and **no** wrapping functions (`SUM`, `INDEX`, `IFERROR`, `IMPORTRANGE`). Note that negated cross-sheet links (`=-Assumptions!D80`) have a unary `-` operator and MUST stay Black `#000000`.
- **External Workbook / Live Data Links**: Red font `#FF0000` (`RGB(255, 0, 0)`) for external Excel workbooks (`='[Data.xlsx]Tab'!B5`) **and** Google Sheets external/live data feeds (`=IMPORTRANGE(...)`, `=GOOGLEFINANCE(...)`).
- **Editable Driver Input Boxes**: Solid yellow fill `#FFFF99` (`RGB(255, 255, 153)`) with thin 4-sided `#B2B2B2` (`RGB(178, 178, 178)`) grey borders (`SOLID` in Google Sheets). Keep dense historical statement rows on white backgrounds with `#0000FF` blue font.
- **Headers & Section Banners**: `#D9D9D9` grey fill with bold black text, right-aligned numeric period headers, and thin black bottom border for schedule headers; `#002060` IB dark navy fill with bold white text spanning the **full width of all table columns** for primary banners.

### 2. Platform-Specific 4-Part Number Formats & `ToC` Differences

Never copy Excel-only `[$$-409]` LCID tags, `_xlfn.SHEET`, or `#'Tab'!A1` links verbatim into Google Sheets:

| Feature | Microsoft Excel (`.xlsx` / `biws_style.py`) | Google Sheets (`sheets_agent` / `biws_gsheets.py`) |
| :--- | :--- | :--- |
| **Top & Total Currency (`currency_int` / `dec1`)** | `_([$$-409]* #,##0_);_([$$-409]* (#,##0);_([$$-409]* "-"_);_(@_)` | `_("$"* #,##0_);_("$"* (#,##0);_("$"* "-"_);_(@_)` (or `#,##0.0` for `$M` w/ 1 dec) |
| **Interior Dollar Rows (`accounting_int` / `dec1`)** | `_(* #,##0_);_(* (#,##0);_(* "-"_);_(@_)` | `_(* #,##0_);_(* (#,##0);_(* "-"_);_(@_)` (or `#,##0.0` for `$M` w/ 1 dec) |
| **Per-Share / Price (`currency_dec`)** | `_([$$-409]* #,##0.00_);_([$$-409]* (#,##0.00);_([$$-409]* "-"??_);_(@_)` | `_("$"* #,##0.00_);_("$"* (#,##0.00);_("$"* "-"??_);_(@_)` |
| **Percentages (`percent`)** | `_(0.0%_);(0.0%);_("–"_);_(@_)` | `_(0.0%_);(0.0%);_("–"_);_(@_)` |
| **Multiples (`multiple`)** | `_(0.0 x_);(0.0 x);_("–"_);_(@_)` | `_(0.0" x"_);(0.0" x");_("–"_);_(@_)` |
| **`ToC` Tab Number (`B5:B...`)** | `=_xlfn.SHEET(INDIRECT("'"&D5&"'!A1"))` | `=ROW()-3` (Google Sheets has no `SHEET()` function) |
| **`ToC` Internal Link (`D5:D...`)** | `#'Executive Summary'!A1` | `#gid=<sheetId>` (`textFormat.link` or `=HYPERLINK("#gid=...", ...)`) |
| **External Link (`#FF0000` Red)** | `='[Book.xlsx]Sheet1'!B5` | `=IMPORTRANGE("spreadsheet_id", "Sheet1!B5")` / `=GOOGLEFINANCE(...)` |

- **Currency `$` Placement**: Show `$` (`currency_int` / `currency_dec1`) **only** on the top monetary row of a schedule and on subtotal/total rows; interior monetary rows use `accounting_int` / `accounting_dec1` without `$`.
- **Double-Underline Discipline**: Reserve double bottom borders (`double` in Excel, `DOUBLE` in Google Sheets) strictly for the **terminal bottom line** of a schedule or valuation bridge, with at least one blank separator row before any memo rows below. When placing side-by-side schedules (e.g., `Sources of Funds` vs. `Uses of Funds`), pad the shorter side with blank row(s) so both `DOUBLE`-underlined total rows align horizontally on the exact same row.

### 3. `B2` Sheet Title, Margin Spacer & Front `ToC` Contract

1. Keep Column `A` narrow (`width = 3` in Excel; `28px` in Google Sheets) as a clean left margin and begin titles, headers, and row labels in Column `B`.
2. Write every tab's descriptive title and unit convention in `B2` (Calibri 14pt Bold, e.g., `"Consolidated Income Statement ($ in Millions, except per-share data)"`) so `ToC` column `C` (`Sheet Name`) mirrors `B2` automatically.
3. On Google Sheets builds via `sheets_agent:call`, always rename/reuse the default `Sheet1` tab for `ToC` so no orphan empty tab remains.

## Google Sheets Real-World Architecture & MD Audit Pitfalls

When building or auditing complex multi-tab Google Sheets models, always prevent these 7 common institutional defects:

1. **Multi-Tab Period Column Alignment (Include Historical Placeholder Column on `Assumptions`)**:
   - Never start multi-year `Assumptions` driver tables at `2026E` in Column `C` if `IS`/`BS`/`CFS` put `2025A` in Column `C` and `2026E–2029E` in `D:G` — cross-sheet links easily shift off-by-one (`=Assumptions!G79` hitting an empty column). Always include a `2025A` placeholder column (`"–"`) in Column `C` of multi-year `Assumptions` grids so every fiscal period shares the **exact same column letter** across all tabs.
2. **ISO Dates (`yyyy-mm-dd`) for `mmm-yy` Trading Series**:
   - Never pass shorthand `"Jan-25"` text strings into Google Sheets — Google Sheets misparses `"Jan-25"` as `Month-Day` (`January 25` of the current year). Always enter full ISO dates (`2025-01-31` .. `2025-12-31`) formatted as `mmm-yy` in `#0000FF` blue input font.
3. **Closed-Form Universal 2D Sensitivity Tables (No `=TABLE()` & No `=LET()`)**:
   - Google Sheets does not support Excel's `{=TABLE(row_input, col_input)}` data tables, and `=LET(...)` / `=LAMBDA(...)` / `=XLOOKUP(...)` break older desktop Excel versions when exported to `.xlsx`. Write 2D sensitivity matrices using closed-form universal Excel+Sheets algebra referencing `$RowHeader` and `ColHeader$` (with `#FFFF99` yellow / `#0000FF` blue headers and `#000000` black interior formulas) on non-recursive metrics (such as Year-1 accretion or DCF PV) whose center cell ties 100.00% to the live model output.
4. **No Floating Chart Staging Blocks on `Executive Summary`**:
   - Never place unformatted scratch chart feeder tables in side columns (e.g., `Executive Summary!I14:L18`) where they appear exposed on screen or PDF exports. House any contiguous chart staging block cleanly at the bottom of `Assumptions` under a `#002060` BIWS section banner with `#00B050` green cross-sheet links.
5. **Non-Colliding Stacked-Table Column Widths**:
   - When a tab stacks a side-by-side schedule above wider multi-column tables (e.g., `Sources & Uses` above `Purchase Price Allocation` and `Pro Forma Balance Sheet`), never crush the middle spacer column (`E`) so narrow that headers below (`"Pro Forma Adjustments"` or `"Notes / Transaction Reference"`) clip. Size shared columns to fit the widest header across all stacked schedules (`155–180px`) and merge wide note columns cleanly within the section banner span.
6. **Dynamic `TEXT(...)` Labels & Deal Commentary**:
   - Never hardcode mutable assumptions inside row labels or transaction notes (e.g., static `"Less: Income Taxes (24.0%)"` or `"55.0M shares @ $54.00"`), which go stale when an MD flexes an input box. Use dynamic formulas (`="Less: Income Taxes ("&TEXT(Assumptions!$C$27,"0.0%")&")"`) so all labels and notes update automatically.
7. **Post-Build `.xlsx` + `.pdf` Dual Audit**:
   - Export completed Google Sheets models to `.xlsx` and `.pdf` (`drive:download_file_content`), run `python3 scripts/biws_style.py export.xlsx --audit-only --check-colors` to verify zero formula errors, zero dead cross-sheet links, zero period mismatches, and 100% BIWS color provenance, and render the `.pdf` pages (`pdftoppm -png`) to verify zero clipped labels, zero short banners, and clean chart placement.

## Core Investment Banking Modeling Architecture & MD Sign-Off Rules

1. **Tab Ordering (Left to Right)**:
   - `ToC` -> `Executive Summary` -> `Assumptions` (Global Controls & Scenario Switch `1 = Base, 2 = Upside, 3 = Downside` via `CHOOSE`/`INDEX`) -> `IS` / `Sources, Uses & PPA` -> `BS` / `Pro Forma IS` -> `CFS` / `Debt Sweep & Credit` -> Valuation / Supporting Tabs (`DCF`, `Synergy DCF`, `LBO Summary`, `Trading Comps`, `Precedent Transactions`).
2. **Zero Buried Constants & Zero Blue Projections**:
   - Never bury magic constants inside formulas (`=IS!F6*0.11`); house every operating, working-capital, fee-amortization, PPA, tax, and debt-repayment driver in a `#FFFF99` yellow input box on `Assumptions`.
   - Projected (`E`/`P`) columns on statements and returns tabs must be 100% formula-driven (`#000000` black or `#00B050` pure cross-sheet green). Verify with `audit_biws_model` (Excel) or `audit_gsheets_model` (Google Sheets).
3. **DCF, 3-Statement, LBO & M&A Technical Rigor**:
   - **Balance Sheet & Sources/Uses Integrity**: Ensure `Total Sources = Total Uses` (`Check = 0.00`, `"OK"`), include `Balance Check (Assets - L&E)` (`0.00` in every column) and `=IF(ABS(Check)<0.01, "OK", "ERROR")`, and use non-circular beginning-debt interest (`MIN(Beginning_Debt, MAX(0, FCF * Sweep_%))` on debt sweeps).
   - **M&A PPA & Accretion/Dilution**: Compute Deferred Tax Liability (`DTL = (Intangibles_WriteUp + PPE_WriteUp) * Marginal_Tax_Rate`), eliminate Target historical equity and historical goodwill, expense advisory fees through Retained Earnings at close while capitalizing/amortizing debt financing fees over loan tenor, and report both GAAP EPS and Non-GAAP Cash EPS accretion/dilution plus pre-tax break-even synergies.
   - **DCF Mid-Year Switch & Valuation Cross-Checks**: Include a `Mid-Year Discounting Switch` (`1 = Mid-Year, 0 = End-of-Year`), discount Gordon Growth Terminal Value by `(N - 0.5 * Switch)` periods while discounting Exit Multiple Terminal Value from full Year `N`, report implied exit multiple / perpetual growth cross-checks, and verify sensitivity table center cells tie 100% to the live model output.
   - **Dual-Axis Price-Volume & IB Column Charts**: Plot Volume (`#B4C6E7` columns) on the right secondary axis behind Share Price (`#002060` dark navy line) on the left primary axis with a bottom legend (`add_price_volume_chart` in Excel; `gsheets_price_volume_chart_request` `COMBO` chart in Google Sheets).
4. **Cross-Platform Portable Formula Subset**:
   - Stick strictly to universal functions supported identically across all Excel versions and Google Sheets (`SUM`, `SUMIFS`, `INDEX`, `MATCH`, `CHOOSE`, `OFFSET`, `NPV`, `IRR`, `XIRR`, `XNPV`, `YEARFRAC`, `IFERROR`, `MIN`, `MAX`, `ABS`, `TEXT`, `INDIRECT`) — avoiding `LET`, `LAMBDA`, `XLOOKUP`, and `{=TABLE(...)}` so models round-trip cleanly without `#NAME?` errors.
