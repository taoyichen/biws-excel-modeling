---
name: biws-excel-modeling
description: Build and style investment banking (IB) Microsoft Excel (.xlsx) financial models using strict Breaking Into Wall Street (BIWS) formatting, macro-compatible color coding, 4-part custom number formats, dynamic Table of Contents, and institutional modeling conventions. Use whenever the user asks for a BIWS model, investment banking Excel model, Wall Street 3-statement model, DCF, LBO, M&A merger model, trading comps, transaction comps, sensitivity tables, or institutional IB formatting in .xlsx.
---
# BIWS Excel Modeling

Build institutional-grade investment banking Excel (`.xlsx`) models that strictly match Breaking Into Wall Street (BIWS) formatting standards, pass Managing Director (MD) model review, and remain 100% compatible with the desktop `BIWS-Macros.xlam` add-in (`Color_Code`, `Input_Box`, `Number_Format_Cycle`, `Print_Format`, `Price_Volume_Graph`, and `Insert_TOC`).

## When to Use

- Creating or styling investment banking `.xlsx` workbooks: 3-statement models, DCF valuations, LBO models, M&A accretion/dilution models, comparable companies (trading comps), precedent transactions, debt/working-capital schedules, or pitchbook backup models.
- Applying or auditing strict BIWS formatting, font color-coding, yellow input boxes, 4-part accounting number formats, or automated Table of Contents (`ToC`) sheets on new or existing `.xlsx` files.

## Bundled Helper Script (`scripts/biws_style.py`)

Load `scripts/biws_style.py` via `get_skill_resources` (or import it directly from the skill directory) in your `openpyxl` build script instead of hand-writing repetitive styling boilerplate. You can also run `python3 biws_style.py <workbook.xlsx> --recalc --audit` as a final CLI pass.

Key functions in `biws_style.py`:

- `init_biws_sheet(ws, sheet_title, subtitle=None, show_gridlines=False, freeze_cell=None)` sets Column `A` as a 3-char margin spacer, writes the sheet title in `B2` (Calibri 14pt Bold), hides gridlines for presentation polish, and configures landscape single-page fit (`fitToWidth=1`, `fitToHeight=1`).
- `style_input_box(cell, fmt=None, align="right", bold=False)` applies exact BIWS `Input_Box` styling (`#FFFF99` solid fill, `#B2B2B2` thin 4-sided borders, `#0000FF` blue font for constants or `#000000` black for formulas).
- `set_number_format(cell, fmt_key)` applies byte-accurate BIWS `Number_Format_Cycle` format strings (`currency_int`, `accounting_int`, `currency_dec`, `percent`, `integer`, `multiple`, plus `percent_int`, `bps`, `date`, `month_year`, and `year`).
- `style_section_banner(...)`, `style_table_headers(...)`, `style_ratio_row(...)`, `style_total_row(...)`, and `autofit_columns(...)` format schedules cleanly without overwriting colored header fills or non-numeric unit/note columns.
- `cagr_formula(...)`, `error_wrap(...)`, `flip_sign_formula(...)`, `style_ib_column_chart(...)`, and `add_price_volume_chart(...)` emit portable native Excel formulas and institutional IB Navy/Slate charts (with proper left-price / right-volume dual axes and line-over-bar layering).
- `finalize_biws_workbook(wb, build_toc=True, print_mode=False)` runs `apply_color_code(wb)`, generates/refreshes the dynamic front `ToC` tab (`insert_toc(wb)`), and executes `reset_workbook_views(wb)` (opens on `ToC`, ungroups tabs, resets cursor to `A1`, enforces `100%` zoom).
- `audit_biws_model(wb)` and `recalc_and_cache_values(xlsx_path)` run MD-level formula/hardcode checks and inject headless LibreOffice formula caches without corrupting `openpyxl` styles.

## Strict BIWS Formatting & Macro-Compatibility Rules

### 1. Exact RGB Palette & Background Gating

BIWS desktop macros (`Ctrl+Shift+C` and `Ctrl+Shift+P`) check `cell.Interior.Color` by exact RGB integer equality (`RGB(255, 255, 255)` or `RGB(255, 255, 153)`). Off-shade yellows like `#FFF2CC` break desktop macro interoperability.

- **Default Font**: `Calibri`, `11pt` for schedules (`12pt` on `ToC`, `14pt` bold for `B2` tab titles).
- **Hardcoded Numeric Constants**: Blue font `#0000FF` (`RGB(0, 0, 255)`).
- **Text / Dropdown Inputs Inside Yellow Input Boxes**: Blue font `#0000FF` when inside `#FFFF99` cells (for example, scenario switch `"Base Case"`), whereas text labels on white cells stay Black `#000000`.
- **Same-Sheet Formulas & Cross-Sheet Calculations**: Black font `#000000` (`RGB(0, 0, 0)`), including any formula inside a `#FFFF99` input box.
- **Pure Cross-Sheet Links**: Green font `#00B050` (`RGB(0, 176, 80)`) **only** when the formula is a direct single-cell passthrough reference (`=Assumptions!B5` or `='Income Statement'!$F$12`) containing no operators (`+`, `-`, `*`, `/`, `%`, `^`, `<`, `>`, `<=`, `>=`, `<>`, `&`) and no wrapping aggregation functions (`SUM`, `INDEX`, `IFERROR`). Cross-sheet calculations (`=Assumptions!B5*D4` or `=SUM(Rev!C5:C9)`) stay Black `#000000`.
- **External Workbook Links**: Red font `#FF0000` (`RGB(255, 0, 0)`) for references pointing to external `.xls*` files.
- **Assumption / Driver Input Boxes**: Solid yellow fill `#FFFF99` (`RGB(255, 255, 153)`) with continuous thin grey borders `#B2B2B2` (`RGB(178, 178, 178)`). Use `style_input_box` on standalone assumption blocks, scenario switches, WACC/terminal-growth boxes, sensitivity axis headers, and transaction driver cells; for dense historical actuals on financial statements, keep white backgrounds with `#0000FF` blue font so statements stay clean.
- **Headers & Banners**: Schedule column headers use `#D9D9D9` (`RGB(217, 217, 217)`) bold black text with a thin black bottom border, or dark navy `#002060` with bold white text for primary statement headers. Because neither fill is white or `#FFFF99`, `apply_color_code` leaves header text colors untouched.

### 2. Exact 4-Part Custom Number Formats & Accounting Underlines

Use `BIWS_FORMATS` from `biws_style.py` so `Ctrl+Shift+1` (`Number_Format_Cycle`) recognizes each cell's format cycle index, negatives align in parentheses, and zeroes render as clean dashes:

- **Top Line & Subtotal/Total Lines (`currency_int`)**: Show currency `$` (`_([$$-409]* #,##0_);_([$$-409]* (#,##0);_([$$-409]* "-"_);_(@_)`) **only** on the first monetary row of a schedule (e.g., Revenue, Cash) and subtotal/total rows (e.g., Gross Profit, EBITDA, Operating Income, Net Income, Total Assets, UFCF, Enterprise Value).
- **Interior Monetary Rows (`accounting_int`)**: Omit repeated `$` signs on interior rows (`_(* #,##0_);_(* (#,##0);_(* "-"_);_(@_)`).
- **Per-Share Metrics & Share Prices (`currency_dec`)**: Show 2 decimals (`$#,##0.00` BIWS 4-part format) for Share Price, Implied Share Price, EPS, and DPS.
- **Margins, Growth Rates, WACC, IRR (`percent`)**: Show 1 decimal (`0.0%` BIWS 4-part format), styled with `style_ratio_row(...)` (italicized, 1-level indent on row label) directly beneath the line item analyzed.
- **Valuation & Leverage Multiples (`multiple`)**: Show 1 decimal with trailing space and `x` (`0.0 x` BIWS 4-part format) for `EV / Revenue`, `EV / EBITDA`, `P / E`, `MoIC`, and `Debt / EBITDA`.
- **Double-Underline Discipline**: Reserve double bottom borders (`double_bottom=True` in `style_total_row`) strictly for the **terminal bottom line** of a schedule or valuation bridge. Never place active continuation rows directly underneath a double bottom border without at least one blank separator row.

### 3. `B2` Sheet Title & Front `ToC` Contract

1. Leave Column `A` narrow (`width = 3`) as a clean left margin spacer and start model titles, tables, and row labels in Column `B` (unless editing an uploaded template anchored in Column `A`).
2. Place every worksheet's human-readable title and unit convention in `B2` (for example, `"Consolidated Income Statement ($ in Millions, except per-share data)"`) so `insert_toc(wb)` and desktop `Ctrl+Shift+Alt+T` automatically populate the `ToC` description column.
3. Keep units uniform across linked tabs so cross-sheet formulas never require hidden `*1000` or `/1000` multipliers.
4. Always run `finalize_biws_workbook(wb, build_toc=True)` right before saving multi-tab models so `"ToC"` sits at tab index `0` with dynamic sheet numbering (`=_xlfn.SHEET(INDIRECT("'"&D5&"'!A1"))`), `Sheet Name` from `B2`, and clickable hyperlinks at `B4:D4`.

## Core Investment Banking Modeling Architecture & MD Sign-Off Rules

1. **Tab Ordering (Left to Right)**:
   - `ToC` -> `Executive Summary` (Valuation Summary, Multiples & Financial Snapshot) -> `Assumptions` (Global Controls, Scenario Switch `1 = Base, 2 = Upside, 3 = Downside` via `CHOOSE`/`INDEX`, Operating & Financing Drivers) -> `IS` -> `BS` -> `CFS` -> Supporting / Valuation Tabs (`DCF`, `LBO Summary`, `Operating & Debt`, `Trading Comps`, `Precedent Transactions`).

2. **Time Axis Alignment & Side-by-Side Spacer Columns**:
   - Keep identical column letters across `IS`, `BS`, `CFS`, and aligned driver grids (e.g., Historicals `2023A-2025A` in `C:E`, Projections `2026E-2030E` in `F:J`), separated by a thin vertical border between the last historical `A` column and first projected `E` column.
   - Maintain a **single consistent formula structure left-to-right** across every projection row (`Flash_Fill_Right` discipline).
   - **Mandatory Spacer Column Between Side-by-Side Tables**: Whenever two tables sit side-by-side (e.g., LBO/M&A `Sources of Funds` vs. `Uses of Funds`, or DCF `Gordon Growth Bridge` vs. `Exit Multiple Cross-Check`), leave a dedicated blank spacer column (`width = 3-4`) between them so right-aligned numbers on the left table never visually bleed into left-aligned labels on the right table.

3. **Zero Buried Constants & Zero Blue Projections**:
   - Never bury hardcoded driver numbers inside formulas (such as `=IS!F6*0.11`); place every operating, working-capital, tax, fee-amortization, or scheduled debt-repayment driver in a `#FFFF99` yellow input box on `Assumptions`.
   - On financial statements (`IS`, `BS`, `CFS`) and returns summaries, `#0000FF` blue constants belong **only** in Historical Actual (`A`) columns. Projected (`E`/`P`) columns must contain 100% formulas (Black `#000000` or pure-link Green `#00B050`). Verify with `audit_biws_model(wb)`.

4. **DCF, 3-Statement & LBO Technical Rigor**:
   - **Balance Sheet & Cash Flow Integrity**: Always include `Balance Check (Assets - L&E)` (`0.00` in every historical and projected period) and `=IF(ABS(Check)<0.01, "OK", "ERROR")`. Default to beginning-of-period debt interest (or include a `Circ Switch` defaulting to `0 = Beginning Debt`) so workbooks open error-free without requiring Excel iterative calculation.
   - **DCF Mid-Year Convention & Cross-Check**: Include a `Mid-Year Convention Switch` (`1 = Mid-Year`, `0 = Year-End`) on `Assumptions` (`Discount Period = t - 0.5 * Switch`). With Mid-Year active, discount Gordon Growth Terminal Value by `(5 - 0.5 * Switch)` periods (`4.5` years on a 5-year DCF) while discounting Exit Multiple Terminal Value from full Year `5.0` period-end, and report both the Gordon Growth implied exit multiple and the Exit Multiple implied perpetual growth rate. Ensure the base-case center cell of the WACC vs. Terminal Growth sensitivity table ties identically to the DCF bridge implied share price.
   - **LBO Sources & Uses, Fee Amortization & Cash Sweep**: Ensure `Total Sources = Total Uses`, amortize capitalized Debt Financing Fees non-cash over the debt tenor (deductible in `EBT`, added back non-cash in `Free Cash Flow Available for Debt Service`), guard mandatory amortization and optional cash sweep with `MIN(Beginning_Balance, ...)` so debt never goes negative, and label closing debt balances `"2025A / PF"` when historical P&L and pro forma close leverage share a base column.

5. **Portable Native Formulas Only**:
   - Never emit VBA add-in UDFs such as `=CAGR(...)` inside `.xlsx` cells (`#NAME?` without `.xlam`). Use `cagr_formula(...)` and `error_wrap(...)` from `biws_style.py`, and stick to universal Excel functions (`SUM`, `SUMIFS`, `INDEX`, `MATCH`, `CHOOSE`, `NPV`, `IRR`, `YEARFRAC`, `IFERROR`, `_xlfn.SHEET`).

## Verification & MD Sign-Off Workflow

1. Construct the workbook with `openpyxl` + `biws_style.py`, call `finalize_biws_workbook(wb, build_toc=True)`, run `assert not audit_biws_model(wb)` to catch any buried constants or blue projection cells, and save via `wb.save(out_path)`.
2. Run `recalc_and_cache_values(out_path)` from `biws_style.py` to evaluate formulas via headless LibreOffice in a temporary copy and inject `<v>` formula caches **without** overwriting `openpyxl`'s `styles.xml` or resetting `showGridLines=False`.
3. Load `openpyxl.load_workbook(out_path, data_only=True)` to confirm zero `#REF!`, `#NAME?`, `#VALUE!`, `#DIV/0!`, or non-zero Balance Sheet check cells, and inspect rendered PDF/PNG previews to confirm clean single-page tab scaling, proper chart axis titles/layering, and zero text collisions.
- **Never shrink a spacer column that intersects a stacked table above or below (`###` trap).** Only force `width = 4` on a vertical gutter column if that column is completely empty across every stacked schedule on the sheet; when a wide time-series table sits below side-by-side summary cards, leave the blank gap column at its natural period width and merge wide card labels across adjacent columns (`G:I`) so year columns stay uniform.
