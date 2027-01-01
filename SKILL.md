---
name: biws-excel-modeling
description: Build and style investment banking (IB) Microsoft Excel (.xlsx) financial models using strict Breaking Into Wall Street (BIWS) formatting, macro-compatible color coding, 4-part custom number formats, dynamic Table of Contents, and institutional modeling conventions. Use whenever the user asks for a BIWS model, investment banking Excel model, Wall Street 3-statement model, DCF, LBO, M&A merger model, trading comps, transaction comps, sensitivity tables, or institutional IB formatting in .xlsx.
---
# BIWS Excel Modeling

Build institutional-grade investment banking Excel (`.xlsx`) models that strictly match Breaking Into Wall Street (BIWS) formatting standards and remain 100% compatible with the desktop `BIWS-Macros.xlam` add-in (`Color_Code`, `Input_Box`, `Number_Format_Cycle`, `Print_Format`, and `Insert_TOC`).

## When to Use

- Creating or styling investment banking `.xlsx` workbooks: 3-statement models, DCF valuations, LBO models, M&A accretion/dilution models, comparable companies (trading comps), precedent transactions, debt/working-capital schedules, or pitchbook backup models.
- Applying or auditing strict BIWS formatting, font color-coding, yellow input boxes, 4-part accounting number formats, or automated Table of Contents (`ToC`) sheets on new or existing `.xlsx` files.

## Bundled Helper Script (`scripts/biws_style.py`)

Load `scripts/biws_style.py` via `get_skill_resources(name="user:biws-excel-modeling", filenames=["scripts/biws_style.py"])` (or copy it into your build directory) and import it directly in your `openpyxl` script instead of hand-writing repetitive styling boilerplate. You can also run `python3 biws_style.py <workbook.xlsx>` as a final CLI pass before LibreOffice formula recalculation.

Key functions in `biws_style.py`:

- `init_biws_sheet(ws, sheet_title, subtitle=None, show_gridlines=False, freeze_cell=None)` sets Column A as a 3-char margin spacer, writes the sheet title in `B2` (Calibri 14pt Bold), hides gridlines for presentation polish, and configures landscape fit-to-page printing.
- `style_input_box(cell, fmt=None, align="center")` applies exact BIWS `Input_Box` styling (`#FFFF99` solid fill, `#B2B2B2` thin 4-sided borders, `#0000FF` blue font for constants or `#000000` black for formulas).
- `set_number_format(cell, fmt_key)` applies byte-accurate BIWS `Number_Format_Cycle` format strings (`currency_int`, `accounting_int`, `currency_dec`, `percent`, `integer`, `multiple`, plus `bps`, `date`, `month_year`, and `year`).
- `style_section_banner(...)`, `style_table_headers(...)`, `style_total_row(...)`, and `autofit_columns(...)` format schedules cleanly without overwriting colored header fills during color-coding.
- `cagr_formula(...)`, `error_wrap(...)`, `flip_sign_formula(...)`, and `add_price_volume_chart(...)` emit native portable Excel formulas and BIWS dual-axis price/volume charts.
- `finalize_biws_workbook(wb, build_toc=True, print_mode=False)` runs `apply_color_code(wb)` across every worksheet and builds the dynamic front `ToC` tab (`insert_toc(wb)`).

## Strict BIWS Formatting & Macro-Compatibility Rules

### 1. Exact RGB Palette & Background Gating

BIWS desktop macros (`Ctrl+Shift+C` and `Ctrl+Shift+P`) check `cell.Interior.Color` by exact RGB integer equality (`RGB(255, 255, 255)` or `RGB(255, 255, 153)`). Using off-shade yellows like `#FFF2CC` breaks macro interoperability in desktop Excel.

- **Default Font**: `Calibri`, `11pt` for schedules (`12pt` on `ToC`, `14pt` bold for `B2` tab titles).
- **Hardcoded Numeric Constants**: Blue font `#0000FF` (`RGB(0, 0, 255)`).
- **Text / Dropdown Inputs Inside Yellow Input Boxes**: Blue font `#0000FF` when inside `#FFFF99` cells (for example, scenario switch `"Base Case"`), whereas text labels on white cells stay Black `#000000`.
- **Same-Sheet Formulas & Cross-Sheet Calculations**: Black font `#000000` (`RGB(0, 0, 0)`), including any formula inside a `#FFFF99` input box.
- **Pure Cross-Sheet Links**: Green font `#00B050` (`RGB(0, 176, 80)`) **only** when the formula is a direct single-cell passthrough reference (`=Assumptions!B5` or `='Income Statement'!$F$12`) containing no operators (`+`, `-`, `*`, `/`, `%`, `^`, `<`, `>`, `<=`, `>=`, `<>`, `&`) and no wrapping aggregation functions (`SUM`, `INDEX`, `IFERROR`). Cross-sheet calculations (`=Assumptions!B5*D4` or `=SUM(Rev!C5:C9)`) stay Black `#000000`.
- **External Workbook Links**: Red font `#FF0000` (`RGB(255, 0, 0)`) for references pointing to external `.xls*` files.
- **Assumption / Driver Input Boxes**: Solid yellow fill `#FFFF99` (`RGB(255, 255, 153)`) with continuous thin grey borders `#B2B2B2` (`RGB(178, 178, 178)`). Use `style_input_box` on standalone assumption blocks, scenario switches, WACC/terminal-growth boxes, and transaction driver cells; for dense historical data rows on financial statements, keep white backgrounds with `#0000FF` blue font so tables stay clean and scannable.
- **Headers & Banners**: Schedule column headers use `#D9D9D9` (`RGB(217, 217, 217)`) bold black text with a thin black bottom border, or dark navy `#002060` with bold white text for major statement banners. Because neither fill is white or `#FFFF99`, `apply_color_code` leaves header text colors untouched.

### 2. Exact 4-Part Custom Number Formats

Use `BIWS_FORMATS` from `biws_style.py` so `Ctrl+Shift+1` (`Number_Format_Cycle`) recognizes each cell's position in the format cycle, negatives align in parentheses, and zeroes render as dashes instead of `$0` clutter:

- **First Line & Bottom Line of Financial Schedules (`currency_int`)**: Apply currency sign `$` (`_([$$-409]* #,##0_);_([$$-409]* (#,##0);_([$$-409]* "-"_);_(@_)`) only to the **top numeric row** of a schedule/statement (e.g., Revenue, Cash) and **subtotal/total rows** (e.g., Gross Profit, EBITDA, Operating Income, Net Income, Total Assets, Enterprise Value).
- **Intermediate Financial Rows (`accounting_int`)**: Omit repeated `$` signs on interior rows (`_(* #,##0_);_(* (#,##0);_(* "-"_);_(@_)`).
- **Per-Share Metrics & Share Prices (`currency_dec`)**: Always show 2 decimals (`$#,##0.00` BIWS 4-part format) for Share Price, Implied Value per Share, EPS, and DPS.
- **Margins, Growth Rates, WACC, IRR (`percent`)**: Show 1 decimal (`0.0%` BIWS 4-part format) indented or italicized directly below the line item they analyze (e.g., `% YoY Growth`, `% Gross Margin`).
- **Valuation & Leverage Multiples (`multiple`)**: Show 1 decimal with trailing space and `x` (`0.0 x` BIWS 4-part format) for `EV / Revenue`, `EV / EBITDA`, `P / E`, and `Debt / EBITDA`.

### 3. `B2` Sheet Title & Front `ToC` Contract

1. Leave Column `A` narrow (`width = 3`) as a clean left margin spacer and start model titles, tables, and row labels in Column `B` (unless editing an uploaded template that starts in Column `A`).
2. Place every worksheet's human-readable title in cell `B2` (for example, `"Consolidated Income Statement ($ in Millions, except per-share data)"`) so `insert_toc(wb)` and desktop `Ctrl+Shift+Alt+T` automatically populate the `ToC` description column.
3. State units explicitly in `B2` or `B3` (`$ in Millions` or `$ in Thousands`) and keep units consistent across linked tabs so cross-sheet formulas never require hidden `1000` scaling multipliers.
4. Always run `finalize_biws_workbook(wb, build_toc=True)` right before saving multi-tab models so the front `"ToC"` tab has `#` (`=_xlfn.SHEET(INDIRECT("'"&D5&"'!A1"))` (OOXML prefix required by Excel/LibreOffice for Excel 2013+ `SHEET`)), `Sheet Name` (from `B2`), and clickable `Link to Sheet` hyperlinks at `B4:D4`.

## Core Investment Banking Modeling Architecture

1. **Tab Ordering (Left to Right)**:

   - `ToC` -> `Executive Summary` (Valuation Football Field / KPI Output & Sensitivity Tables) -> `Assumptions` (Drivers & Case Switch: `1 = Base`, `2 = Upside`, `3 = Downside` selected via `INDEX` or `CHOOSE`) -> `IS` (Income Statement) -> `BS` (Balance Sheet) -> `CFS` (Cash Flow Statement) -> `Supporting Schedules` (Revenue Build, Working Capital, PP&E / D&A, Debt & Interest) -> Valuation Tabs (`DCF`, `Trading Comps`, `Precedent Transactions`, or `LBO Returns`).

2. **Time Axis & Period Separation**:

   - Keep identical historical and projected column letters across `IS`, `BS`, `CFS`, and supporting schedules (e.g., Historicals `FY2023A-FY2025A` in `D:F`, Projections `FY2026E-FY2030E` in `G:K`) so formulas copy cleanly across columns (`Flash_Fill_Right` principle) without column-offset bugs.
   - Label historical period headers with `A` (`2025A`) and projected headers with `E` or `P` (`2026E`). Add a thin vertical border separating the last historical column from the first projected column.

3. **Sign Conventions & Balance Checks**:

   - Present Income Statement items consistently (either positive revenue/expenses subtracted via explicit `-` in subtotal formulas, or cash outflows negative on `CFS` so `CFS` sections sum cleanly with `=SUM(...)` - pick one convention per statement and apply top thin + bottom double borders on final totals).
   - Include a mandatory **Balance Check** row at the bottom of the Balance Sheet (`=Total_Assets - Total_Liabilities_And_Equity`, formatted in `currency_dec` or `0.000`, plus an `=IF(ABS(Check)<0.01,"OK","ERROR")` flag) and verify it evaluates to `0.00` / `"OK"` after LibreOffice recalculation.
   - Avoid circularity from average-debt interest unless iterative calculation is explicitly requested: default to beginning-of-period debt interest (`=Beginning_Debt * Interest_Rate`) or include a `Circ Switch` (`1 = Average Debt`, `0 = Beginning Debt`, defaulting to `0` for non-iterative environments) wrapped in `IFERROR`.

4. **Portable Native Formulas Only**:

   - Never emit VBA add-in UDFs such as `=CAGR(...)` inside `.xlsx` cells (causes `#NAME?` for anyone without the `.xlam` installed). Use `cagr_formula(...)` from `biws_style.py` (`=IFERROR((End/Start)^(1/YEARFRAC(StartDate,EndDate,1))-1, "N/A")` or integer period exponent).
   - Wrap ratio, margin, growth, and multiple formulas that could divide by zero in `=IFERROR(..., "N/A")` via `error_wrap(...)`.
   - Stick to universal Excel functions (`SUM`, `SUMIFS`, `INDEX`, `MATCH`, `CHOOSE`, `OFFSET`, `NPV`, `IRR`, `XIRR`, `XNPV`, `YEARFRAC`, `IFERROR`) and quote sheet names containing spaces (`='Working Capital'!G10`). Avoid `XLOOKUP`, `FILTER`, or `SEQUENCE` so headless LibreOffice validation calculates every cell cleanly.

## Verification Workflow

1. Build the workbook in Python using `openpyxl` + `biws_style.py`, ending with `finalize_biws_workbook(wb, build_toc=True)` and `wb.save(out_path)`.
2. Recalculate all formulas via headless LibreOffice (`libreoffice --headless --calc --convert-to xlsx`), inspect cached values (`openpyxl.load_workbook(out_path, data_only=True)`) to confirm **zero** `#REF!`, `#NAME?`, `#VALUE!`, `#DIV/0!`, or non-zero Balance Sheet check cells, and render PDF/PNG previews to verify no `###` truncation or chart overlap before delivering.

## Gotchas

- **Never run `apply_color_code` before setting fills on yellow input boxes or grey/navy headers.** `apply_color_code` inspects `cell.fill` to decide whether a cell is a header (skip), a yellow input box (text constants turn blue, formulas turn black), or a white model cell (blue/black/green/red). Set structural fills and `style_input_box` during construction, then call `finalize_biws_workbook(wb)` once at the end.
- **Do not color `=SUM(Sheet2!B5:B10)` green.** Green `#00B050` is reserved strictly for direct single-cell cross-sheet references (`=Sheet2!B11`). Pull the total row from the source tab as a single-cell link instead of summing across tabs.
- **Do not leave raw floats or repeated `$` signs on every row.** Currency `$` belongs only on the top line and total/subtotal lines of each schedule; interior dollar rows use `accounting_int`.
