---
name: biws-excel-modeling
description: Build and style investment banking (IB) and Financial Institutions Group (FIG / Commercial Bank) financial models in BOTH Microsoft Excel (.xlsx) and Google Sheets using strict Breaking Into Wall Street (BIWS) formatting, cell-provenance color coding, 4-part custom accounting number formats, dynamic Table of Contents, and Managing Director (MD) modeling conventions. Use whenever the user asks for a BIWS model, investment banking spreadsheet, Wall Street 3-statement model, DCF, LBO, M&A merger model, SOTP, bank / FIG model (NIM, CECL, Basel III RWA/CET1, DDM, Residual Income, P/TBV vs. ROTCE), trading comps, precedent transactions, sensitivity tables, or institutional IB formatting in either Excel (.xlsx) or Google Sheets.
---
# BIWS Financial Modeling (Microsoft Excel & Google Sheets)

Build institutional-grade corporate and Financial Institutions Group (FIG / Bank) investment banking financial models in **both Microsoft Excel (`.xlsx`) and Google Sheets** that strictly follow Breaking Into Wall Street (BIWS) formatting conventions, pass closed-loop Managing Director (MD) programmatic + visual PDF review, and maintain 100% round-trip compatibility with desktop `BIWS-Macros.xlam` (`Color_Code`, `Input_Box`, `Number_Format_Cycle`, `Print_Format`, `Price_Volume_Graph`, and `Insert_TOC`).

## Surface Routing: Excel (`.xlsx`) vs. Google Sheets

1. **Microsoft Excel (`.xlsx`)**: Use when the user asks for Excel, `.xlsx`, or a local workbook file. Build with `openpyxl` + `scripts/biws_style.py`, finalize & cache formula values non-destructively via `recalc_and_cache_values(out_path)`, audit with `audit_biws_model(wb, check_colors=True)`, and render visual QA pages via `--render-qa`.
2. **Google Sheets (Online Spreadsheet)**: Use when the user asks for Google Sheets, an online/Workspace spreadsheet, or converts an existing model to Google Sheets:
   - **Native Workspace Agent Workflow (`drive:create_file` + `sheets_agent:call`)**: Load the platform's Google Sheets skill, create an empty spreadsheet (`mime_type="application/vnd.google-apps.spreadsheet"`, `text_content=""`), reuse `Sheet1` as `ToC` (so no orphan blank tab remains), and pass the **BIWS Google Sheets Style Contract** below in `<explicit_user_style_overrides>`. For complex 6+ tab models, split `sheets_agent:call` into **2 sequential build passes** (Pass 1: `ToC`, `Assumptions`, core statements/PPA/debt schedules; Pass 2: valuation/sensitivities, `Executive Summary` + charts, and `ToC` `#gid` links), then export `.xlsx` + `.pdf` (`drive:download_file_content`) for closed-loop programmatic and visual PDF QA (plus a surgical Pass-3 polish if needed).
   - **Programmatic Google Sheets API v4 / `gspread` Workflow (`scripts/biws_gsheets.py`)**: Generate native `spreadsheets.batchUpdate` requests (`gsheets_init_sheet_requests`, `gsheets_input_box_request`, `gsheets_banner_or_header_request`, `gsheets_total_row_request`, `gsheets_column_chart_request`, `gsheets_bar_line_combo_chart_request`, `gsheets_price_volume_chart_request`), run `Color_Code` and MD audits against `spreadsheets.get(includeGridData=True)` payloads (`build_gsheets_color_code_requests`, `audit_gsheets_model`, `build_gsheets_toc_requests`), or cross-compile an audited `.xlsx` workbook (including embedded column and dual-axis combo charts) directly into Google Sheets API v4 JSON payloads (`python3 scripts/biws_gsheets.py --from-xlsx model.xlsx --check-colors --out-json payload.json`).

## Bundled Scripts & Reference Playbook

- **`scripts/biws_style.py` (Excel `.xlsx` Builder, Non-Destructive Recalc, Export Auditor & Visual QA Renderer)**:
  - `init_biws_sheet`, `style_input_box`, `set_number_format`, `style_section_banner`, `style_table_headers`, `style_ratio_row`, `style_total_row`, `autofit_columns` (bold-, dynamic-`TEXT`-formula-, indent-, and unit-suffix-aware).
  - `cagr_formula`, `error_wrap`, `flip_sign_formula`, `style_ib_column_chart`, `add_bar_line_combo_chart`, `add_price_volume_chart`.
  - `finalize_biws_workbook` (`apply_color_code` + `insert_toc` + `reset_workbook_views`), `audit_biws_model`, `recalc_and_cache_values` (preserves `styles.xml` and normalizes dual-axis `<valAx>` XML order), and `render_visual_qa_previews` (`python3 scripts/biws_style.py model.xlsx --recalc --audit --check-colors --render-qa qa_dir/` or `--audit-only --check-colors --render-qa qa_dir/` on exported Google Sheets `.xlsx`/`.pdf` files).
- **`scripts/biws_gsheets.py` (Google Sheets API v4 & Cross-Compilation Engine)**:
  - `hex_to_gsheets_rgb` (lossless 8-decimal ceiling precision so `#00B050` exports back to `.xlsx` as exact `#00B050` rather than `#00B04F`), `GSHEETS_BIWS_FORMATS`, `excel_fmt_to_gsheets`, `excel_formula_to_gsheets`.
  - `gsheets_init_sheet_requests`, `gsheets_input_box_request`, `gsheets_banner_or_header_request`, `gsheets_total_row_request`, `gsheets_column_chart_request`, `gsheets_bar_line_combo_chart_request`, `gsheets_price_volume_chart_request`, `build_gsheets_toc_requests`, `build_gsheets_color_code_requests`, `audit_gsheets_model`, and `xlsx_to_gsheets_payloads` (full grid + embedded chart cross-compilation).
- **`references/md_build_and_qa_playbook.md` (Deep-Dive MD Process, Corporate & FIG/Bank Blueprints & Tie-Out Reference)**:
  - Consult when building complex multi-tab DCF, LBO, M&A, SOTP, or FIG / Commercial Bank models for domain tie-out assertion matrices, non-circular bank balance-sheet/NIM/CECL/CET1 blueprints, stacked-vs.-side-by-side layout rules, OOXML/COMBO chart recipes, and the 8-point visual PDF red-pen checklist.

## Domain Routing: Corporate IB vs. FIG / Commercial Bank Models

- **Corporate / Industrial / Tech / A&D Models**: Project Revenue, EBITDA, EBIT, Working Capital (`DSO`/`DIO`/`DPO`), CapEx, and Multi-Tranche Debt; value via Enterprise Value (`Unlevered DCF` at `WACC`, `EV / Revenue`, `EV / EBITDA`, `LBO`, `M&A PPA`, `SOTP`) bridged to Implied Equity Value and Share Price.
- **FIG / Commercial Bank Models (NEVER use EBITDA, EV/EBITDA, UFCF, WACC, or DSO/DIO/DPO)**:
  - Debt and deposits are operating funding rather than non-operating capital structure; **all valuation is Equity-based** discounted at CAPM **Cost of Equity ($K_e$)**.
  - Required schedules: (1) **Average Balance Sheet & Net Interest Margin (`NIM`)** (Interest-Earning Assets $\times$ Fed-Funds-beta yields less Interest-Bearing Liabilities $\times$ deposit-beta costs = `NII`; `NIM = NII / Avg IEA`), (2) **Loan Portfolio & CECL Allowance for Credit Losses (`ACL`) Roll-Forward** (`Provision = Required Ending ACL - Beginning ACL + Net Charge-Offs`), (3) **Bank Income Statement** (`NII - Provision + Non-Interest Fee Income - Non-Interest Expense = EBT`, `PPNR`, `Efficiency Ratio`, `ROAA`, `ROAE`, `ROTCE`), (4) **Bank Balance Sheet, TCE Roll-Forward & Bank Cash Flow Statement** (investing loan originations $= -[\Delta\text{Gross Loans} + \text{NCOs}]$ so `+ Provision` in operating cash flow reconciles $-\Delta\text{Net Loans}$ identically), (5) **Basel III Risk-Weighted Assets (`RWA`) & Regulatory Capital Waterfall** (`CET1`, `Tier 1`, `Total Capital` with Tier 2 ACL capped at `1.25%` of Credit RWA, plus excess-CET1 share buyback capacity), and (6) **Equity Valuation** via **Capital-Constrained Multi-Stage DDM** (Gordon Growth & Exit `P / TBV`), **Residual Income (Excess Returns on TCE)**, and **Public Bank Comps (`P / TBV` vs. `ROTCE` linear regression via `SLOPE`/`INTERCEPT` + `P / E`)**.

## End-to-End Model Construction & Closed-Loop MD QA Process

Never deliver a one-shot spreadsheet without running this 5-phase closed-loop workflow (full details in `references/md_build_and_qa_playbook.md`):

1. **Phase 1 — Blueprint, Column Alignment & Driver Centralization**:
   - Order tabs left-to-right: `ToC` -> `Executive Summary` -> `Assumptions` -> Supporting / Earning-Asset Schedules & Core Statements -> Debt / Regulatory Capital Schedules -> Valuation & Comps.
   - Lock **identical column letters** for identical fiscal periods across all multi-year tabs — including historical base placeholder columns (`"–"`) on multi-year `Assumptions` tables so every fiscal year occupies the exact same column letter across the workbook.
   - Centralize 100% of mutable drivers in `#FFFF99` yellow input boxes on `Assumptions` with a `CHOOSE`/`INDEX` scenario switch (`1 = Base, 2 = Upside, 3 = Downside`), use live `TEXT(...)` formulas for any row label or note citing a mutable input, and house chart-feeder staging blocks at the bottom of `Assumptions` under a `#002060` banner.
2. **Phase 2 — Automated Styling & Universal Cross-Platform Formulas**:
   - Write formulas strictly in the universal Excel + Google Sheets subset (`SUM`, `SUMIFS`, `INDEX`, `MATCH`, `CHOOSE`, `OFFSET`, `NPV`, `IRR`, `XIRR`, `XNPV`, `YEARFRAC`, `SLOPE`, `INTERCEPT`, `IFERROR`, `MIN`, `MAX`, `ABS`, `TEXT`, `INDIRECT`) — never `{=TABLE(...)}`, `LET`, `LAMBDA`, or `XLOOKUP`. Build 2D sensitivity matrices with closed-form algebra referencing `$RowHeader` and `ColHeader$`.
   - On `.xlsx`, focus construction code on financial structure and call `finalize_biws_workbook(wb)` at the end to apply `Color_Code`, build `ToC`, and reset every tab to `A1` at `100%` zoom (`ToC` active, landscape `fitToWidth=1, fitToHeight=1`). On 6+ tab Google Sheets, use the 2-pass `sheets_agent:call` build pattern and enter monthly chart dates as full ISO `yyyy-mm-dd` strings formatted `mmm-yy`.
3. **Phase 3 — Non-Destructive Evaluation, Linter Audit & Mathematical Tie-Outs**:
   - On `.xlsx`, cache formula results via `recalc_and_cache_values(xlsx_path)` (never overwrite `openpyxl` output directly with `libreoffice --convert-to xlsx`). On Google Sheets, download `.xlsx` and `.pdf` exports via `drive:download_file_content`.
   - Run `python3 scripts/biws_style.py <file.xlsx> --audit-only --check-colors` and require **0 issues**.
   - Verify domain mathematical tie-outs in Python (`diff < 1e-6`): `Assets == L&E` (`Check = 0.00`, `"OK"` in every column), `BS Cash / Fed Reserves == CFS Ending Cash`, `Total Sources == Total Uses` (LBO/M&A), `Beg ACL + Provision - NCOs == End ACL` & `CET1 / RWA >= Target CET1` (FIG/Bank), and `Sensitivity Matrix Center == Live Valuation Output`.
4. **Phase 4 — Visual PDF Rendering & Page-by-Page Red-Pen Inspection (Mandatory)**:
   - Render PNG pages and a contact sheet (`python3 scripts/biws_style.py <model.xlsx_or_export.pdf> --render-qa qa_pages/`) and visually inspect the rendered images (`view_file`).
   - Check every page for: zero `###` or clipped labels/headers; `#002060` banners and `#D9D9D9` headers spanning the full table width; right-aligned numeric/period headers and left-aligned text metadata headers; `$` strictly on top and subtotal/total monetary rows; `DOUBLE` underlines strictly on terminal rows; zero stray helper cells; and unswapped dual-axis combo charts with bottom legends.
5. **Phase 5 — Surgical Polish & Clean Re-Verification**:
   - Fix any visual or tie-out discrepancies in one targeted polish pass, re-run `--audit-only --check-colors` (`0` issues), and re-inspect the updated PNG pages before presenting the final deliverable.

## Strict BIWS Formatting & Cross-Platform Reference

### 1. Exact RGB Palette & Cell-Provenance Color Coding

- **Typography & Grid**: `Calibri`, `11pt` schedules (`12pt` on `ToC`, `14pt` bold `B2` sheet titles), Column `A` narrow margin (`width = 3` / `28px`), gridlines hidden (`showGridLines=False` / `hideGridlines: true`).
- **Hardcoded Numeric Constants & Yellow-Box Text Switches**: Blue `#0000FF` (`RGB(0, 0, 255)`), including text switches (`"Base Case"`, `"–"`) inside `#FFFF99` boxes; white-cell text labels stay Black `#000000`.
- **Same-Sheet Formulas & Cross-Sheet Math**: Black `#000000` (`RGB(0, 0, 0)`), including formulas inside `#FFFF99` boxes and negated cross-sheet references (`=-Assumptions!D80`).
- **Pure Single-Cell Cross-Sheet Links**: Green `#00B050` (`RGB(0, 176, 80)`) **only** for direct single-cell passthrough links (`=Assumptions!C7` or `='Income Statement'!$D$18`) with **no** operators (`+`, `-`, `*`, `/`, `%`, `^`, `<`, `>`, `<=`, `>=`, `<>`, `&`) and **no** functions (`SUM`, `INDEX`, `IFERROR`, `IMPORTRANGE`).
- **External Workbook / Live Data Links**: Red `#FF0000` (`RGB(255, 0, 0)`) for `='[Data.xlsx]Tab'!B5`, `=IMPORTRANGE(...)`, and `=GOOGLEFINANCE(...)`.
- **Editable Driver Input Boxes**: Solid `#FFFF99` (`RGB(255, 255, 153)`) fill with thin 4-sided `#B2B2B2` (`RGB(178, 178, 178)`) borders (`SOLID` in Google Sheets). Keep dense historical statement actuals on white fill with `#0000FF` blue font.
- **Headers & Section Banners**: `#D9D9D9` grey fill with bold black text, right-aligned period headers, and thin black bottom border; `#002060` IB dark navy fill with bold white text spanning all table columns for primary banners.

### 2. Platform-Specific 4-Part Number Formats & `ToC` Contract

| Feature | Microsoft Excel (`.xlsx` / `biws_style.py`) | Google Sheets (`sheets_agent` / `biws_gsheets.py`) |
| :--- | :--- | :--- |
| **Top & Total Currency (`currency_int` / `dec1`)** | `_([$$-409]* #,##0_);_([$$-409]* (#,##0);_([$$-409]* "-"_);_(@_)` | `_("$"* #,##0_);_("$"* (#,##0);_("$"* "-"_);_(@_)` (or `#,##0.0` for `$M` w/ 1 dec) |
| **Interior Dollar Rows (`accounting_int` / `dec1`)** | `_(* #,##0_);_(* (#,##0);_(* "-"_);_(@_)` | `_(* #,##0_);_(* (#,##0);_(* "-"_);_(@_)` (or `#,##0.0` for `$M` w/ 1 dec) |
| **Per-Share Currency / Interior (`currency_dec` / `accounting_dec`)** | `_([$$-409]* #,##0.00_);_([$$-409]* (#,##0.00);_([$$-409]* "-"??_);_(@_)` | `_("$"* #,##0.00_);_("$"* (#,##0.00);_("$"* "-"??_);_(@_)` (no `"$"` on interior rows) |
| **Percentages (`percent` / `percent_dec2`)** | `_(0.0%_);(0.0%);_("–"_);_(@_)` / `0.00%` for NIM, NCO, CET1, $K_e$ | `_(0.0%_);(0.0%);_("–"_);_(@_)` / `_(0.00%_);(0.00%);_("–"_);_(@_)` |
| **Multiples (`multiple` / `multiple_dec2`)** | `_(0.0 x_);(0.0 x);_("–"_);_(@_)` / `0.00 x` for `P / TBV` | `_(0.0" x"_);(0.0" x");_("–"_);_(@_)` / `_(0.00" x"_);(0.00" x");_("–"_);_(@_)` |
| **Basis Points (`bps` / `bps_dec1`)** | `_(#,##0" bps"_);(#,##0" bps");_("–"_);_(@_)` | `_(#,##0" bps"_);(#,##0" bps");_("–"_);_(@_)` |
| **`ToC` Tab Number (`B5:B...`)** | `=_xlfn.SHEET(INDIRECT("'"&D5&"'!A1"))` | `=ROW()-3` (Google Sheets has no `SHEET()` function) |
| **`ToC` Internal Link (`D5:D...`)** | `#'Executive Summary'!A1` | `#gid=<sheetId>` (`textFormat.link` or `=HYPERLINK("#gid=...", ...)`) |
| **External Link (`#FF0000` Red)** | `='[Book.xlsx]Sheet1'!B5` | `=IMPORTRANGE("spreadsheet_id", "Sheet1!B5")` / `=GOOGLEFINANCE(...)` |
