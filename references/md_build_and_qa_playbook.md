# End-to-End BIWS Model Construction & Closed-Loop MD QA Playbook

This playbook distills the battle-tested engineering and Managing Director (MD) review process used to build, debug, and sign off complex multi-tab investment banking models across **Microsoft Excel (`.xlsx`)** and **Google Sheets** (3-Statement + DCF, Multi-Tranche LBO, and M&A Merger / PPA / Accretion-Dilution + Synergy DCF).

---

## Why One-Shot Spreadsheet Generation Fails MD Review

Even when an AI knows corporate finance theory and BIWS colors, single-pass spreadsheet generation consistently fails institutional review due to five failure modes:

1. **Multi-Tab Context & Boilerplate Fatigue**: Writing repetitive cell-by-cell styling code causes quality decay by Tabs 5–7 (dropped total borders, missing `$` signs, unstyled summary columns, or skipped `B2` titles).
2. **Cross-Tab Column Drift**: Starting multi-year `Assumptions` tables in Column `C` (`2026E`) while financial statements put `2025A` in Column `C` and `2026E` in Column `D` shifts unanchored cross-sheet links off by one column (often pointing the final forecast year at an empty cell).
3. **Destructive Formula Recalculation in Excel**: Running `libreoffice --headless --convert-to xlsx` directly overwrites `openpyxl`'s `styles.xml` — re-enabling gridlines (`showGridLines=True`) and inserting backslash escapes into custom number formats that break byte-exact matching with `BIWS-Macros.xlam` (`Number_Format_Cycle`).
4. **Silent Visual & Print Defects**: Formula linters cannot see `#002060` banners stopping one column short, clipped headers across stacked schedules, price lines buried behind volume bars, wrapped 2-line chart date labels, or scratch chart-feeder blocks left visible in side columns of `Executive Summary`.
5. **Cross-Platform Formula & RGB Drift**: Excel `{=TABLE(...)}` data tables fail in Google Sheets; `=LET(...)` / `=XLOOKUP(...)` break older desktop Excel builds on `.xlsx` export; shorthand `"Jan-25"` strings misparse as `January 25` in Google Sheets; and 6-decimal float rounding truncates BIWS Green `#00B050` (`80/255`) to `#00B04F` (`79/255`), breaking `Ctrl+Shift+C` / `Ctrl+Shift+P` exact RGB checks.

The 5-phase workflow below eliminates every one of these failure modes systematically.

---

## Phase 1: Upfront Architecture & Column-Aligned Blueprint

Before writing a single formula or calling a spreadsheet tool, lock down four structural invariants:

1. **Left-to-Right Institutional Tab Sequence**:
   - `ToC` -> `Executive Summary` -> `Assumptions` -> Core Statements / Deal Setup (`IS`, `BS`, `CFS`, or `Sources, Uses & PPA` + `Pro Forma IS`) -> Supporting Schedules (`Operating & Debt`, `Debt Sweep & Credit`) -> Valuation & Sensitivities (`DCF`, `Synergy DCF`, `LBO Summary`, `Trading Comps`, `Precedent Transactions`).
2. **Locked Fiscal-Period Column Map Across Every Tab**:
   - Reserve Column `A` as a narrow left margin (`width = 3` in Excel; `28px` in Google Sheets) and Column `B` for line-item descriptions (`B2` = 14pt bold sheet title + unit convention).
   - Assign **identical column letters** to identical fiscal periods across every multi-year schedule — **including `Assumptions`**. If `IS`/`BS`/`CFS` use `C = 2025A` (or `2025A / PF`) and `D:G = 2026E:2029E`, include `C = 2025A` (with `"–"` placeholders in `#FFFF99` yellow / `#0000FF` blue) on `Assumptions` multi-year driver grids so column `D` means `2026E` everywhere.
3. **100% Centralized Drivers & Dynamic `TEXT(...)` Labels**:
   - Place every mutable operating, working-capital, tax, CapEx, fee-amortization, PPA, financing, cash-sweep, and valuation parameter on `Assumptions` inside `#FFFF99` yellow input boxes (`#B2B2B2` thin 4-sided borders), driven by a `Scenario Switch` (`1 = Base Case, 2 = Upside Case, 3 = Downside Case`) using `CHOOSE` or `INDEX`.
   - Whenever a row label or deal note mentions a mutable assumption (tax rate, share count, offer price, amortization life), write a live `TEXT(...)` formula (`="Less: Income Taxes ("&TEXT(Assumptions!$C$27,"0.0%")&")"`) rather than static text that goes stale when an MD flexes inputs.
4. **Non-Colliding Stacked vs. Side-by-Side Geometry**:
   - **Side-by-side blocks with nothing stacked below**: Separate left and right schedules with a dedicated narrow blank gutter column (`width = 4` / `36px`) and pad the shorter table so both terminal `DOUBLE`-underlined total rows sit on the exact same row number.
   - **Stacked multi-table tabs** (e.g., `Sources & Uses` stacked above `Purchase Price Allocation` and `Pro Forma Balance Sheet`): **Never** crush a shared middle column to `width = 4`, which truncates headers in wider tables above or below (`###` / clipped text). Size shared columns to fit the widest header across all stacked blocks (`155–180px`) and merge wide commentary columns cleanly inside the full `#002060` banner width.
   - **Chart staging blocks**: Place contiguous chart feeder ranges at the bottom of `Assumptions` under a `#002060` section banner using `#00B050` pure cross-sheet links — never in exposed side columns (`I:L`) on `Executive Summary`.

---

## Phase 2: Surface-Specific Build Execution

### Track A — Microsoft Excel (`.xlsx` via `openpyxl` + `scripts/biws_style.py`)

1. **Delegate Styling to `biws_style.py` Helpers**:
   - Initialize every content sheet with `init_biws_sheet(ws, "Title ($ in Millions, except per-share data)", freeze_cell="C6")` (sets hidden gridlines, Col `A` spacer, 14pt bold `B2`, and landscape `fitToWidth=1, fitToHeight=1`).
   - Build tables using `style_section_banner`, `style_table_headers`, `style_input_box`, `style_ratio_row`, `style_total_row`, and `set_number_format`.
   - Do **not** manually color individual formula/input fonts during construction; let `finalize_biws_workbook(wb)` run `apply_color_code(wb)` + `insert_toc(wb)` + `reset_workbook_views(wb)` deterministically after all formulas are written.
2. **Chart Z-Order & OOXML Axis Wiring**:
   - In `openpyxl`, dual-axis Price-Volume charts must instantiate `vol_chart = BarChart()` (`#B4C6E7`, `gapWidth=0`, right axis `axId=200`, `crosses="max"`) **first** and overlay `line_chart = LineChart()` (`#002060`, left axis `axId=100`) via `vol_chart += line_chart` (`add_price_volume_chart`), keeping the navy share-price line in front of volume bars with unswapped left/right axis titles and bottom legends.
3. **Auto-Fit + Targeted Width Overrides**:
   - Run `autofit_columns(ws)` across all tabs first, then apply explicit column widths for dedicated narrow gutters (`width = 4`) or wide label columns (`width = 34–42`) before `finalize_biws_workbook(wb)`.

### Track B — Google Sheets (Workspace Agent or `scripts/biws_gsheets.py`)

1. **Two-Pass Orchestration for Complex (6+ Tab) Live Sheets**:
   - Single-shot prompts for 6–8 tab Google Sheets models frequently hit output limits and drop tail-end formatting or sensitivity formulas. Split construction cleanly:
     - **Pass 0**: Create an empty spreadsheet (`mime_type="application/vnd.google-apps.spreadsheet"`).
     - **Pass 1 (Foundation & Core Schedules)**: Rename/reuse `Sheet1` as `ToC` (leaving zero orphan tabs), build `Assumptions` (using full ISO `yyyy-mm-dd` dates for `mmm-yy` trading series and bottom chart-staging blocks), and build core statement / PPA / debt-sweep tabs with full BIWS formatting.
     - **Pass 2 (Valuation, Executive Dashboard, Charts & `#gid` `ToC`)**: Build valuation & closed-form 2D sensitivity matrices, `Executive Summary` cards/tables + `COLUMN` and dual-axis `COMBO` Price-Volume charts, and populate `ToC` with `=ROW()-3` numbering, `='Tab'!B2` titles, and `#gid=<sheetId>` links.
2. **Google Sheets BIWS Style Contract Invariants**:
   - Use 8-decimal ceiling RGB floats (`hex_to_gsheets_rgb`) so `.xlsx` exports retain exact byte equality (`#00B050` stays `RGB(0, 176, 80)` instead of truncating to `#00B04F`).
   - Strip Excel `[$$-409]` LCID tags (`_("$"* #,##0_);...`), quote multiple suffixes (`_(0.0" x"_);(0.0" x");_("–"_);_(@_)`), right-align all period/numeric column headers, and keep negated cross-sheet formulas (`=-Assumptions!D80`) Black `#000000` (unary `-` is an arithmetic operator, not a pure passthrough link).
   - Never use Excel `{=TABLE(...)}` or version-fragile `=LET(...)` / `=LAMBDA(...)` / `=XLOOKUP(...)`; write closed-form universal Excel+Sheets algebra referencing `$RowHeader` and `ColHeader$`.

---

## Phase 3: Non-Destructive Formula Evaluation & Programmatic MD Tie-Outs

1. **Evaluate & Cache Without Corrupting Styles**:
   - **Excel**: Run `recalc_and_cache_values(xlsx_path)` (or CLI `--recalc`), which evaluates all formulas via headless LibreOffice in an isolated `/tmp` profile and injects `<v>` cached results directly into the `.xlsx` worksheet XML — preserving `styles.xml`, `showGridLines=False`, charts, and byte-exact `BIWS_FORMATS`.
   - **Google Sheets**: Export the live spreadsheet to both `.xlsx` and `.pdf` so every evaluated value, formula string, RGB color, and print page can be audited deterministically.
2. **Run the Automated BIWS & MD Linter (`0` Issues Required)**:
   - Execute `python3 scripts/biws_style.py <model_or_export.xlsx> --audit-only --check-colors` (or `biws_gsheets.py --audit-json`).
   - Confirm **zero** missing `B2` titles, **zero** formula errors, **zero** non-universal functions (`LET`, `LAMBDA`, `XLOOKUP`, `TABLE`), **zero** dead cross-sheet links to missing tabs or blank cells, **zero** forward period-header mismatches, **zero** buried magic constants, **zero** hardcoded numbers in projected (`E`/`P`) columns, and **100%** provenance font-color accuracy.
3. **Run Domain-Specific Mathematical Tie-Out Assertions**:

| Model Type | Mandatory Programmatic MD Tie-Out Assertions (`diff < 1e-6`) |
| :--- | :--- |
| **3-Statement & DCF** | `Assets - (Liabilities + Equity) == 0.00` (`"OK"`) in every `A`/`E` column; `BS Ending Cash == CFS Ending Cash`; Gordon Growth TV discounted by `(N - 0.5 * MidYearSwitch)` vs. Exit Multiple TV discounted by `N`; `5x5 WACC x TGR Center Cell == DCF Bridge Share Price / PV`. |
| **LBO & Debt Sweep** | `Total Sources == Total Uses`; capitalized financing fees amortized non-cash in `EBT` and added back in `FCF`; optional cash sweep guarded by `MIN(Beginning_Debt, MAX(0, FCF * Sweep_%))` with `Ending Debt >= 0` across all tranches; `Entry/Exit Matrix Center == Base Sponsor IRR & MoIC`. |
| **M&A Merger & PPA** | `Total Sources == Total Uses`; `Excess Purchase Price == Intangibles + PP&E Write-Up - DTL + New Goodwill`; Target equity & historical goodwill eliminated and expensed advisory fees deducted in PF Retained Earnings (`PF BS Check == 0.00` across all 4 columns); GAAP & Cash EPS accretion/dilution + break-even synergies reconcile; `5x5 WACC x TGR` and `Offer Price x % Stock` centers match live outputs. |

---

## Phase 4: Visual PDF Rendering & 8-Point MD Red-Pen Page Inspection

Never deliver an Excel or Google Sheets model without visually inspecting rendered page images. Chat `.xlsx` previewers strip OOXML styles, and programmatic cell checks cannot detect visual collisions.

1. **Render Per-Page PNGs & Contact Sheet**:
   - Run `python3 scripts/biws_style.py <model.xlsx_or_export.pdf> --audit-only --check-colors --render-qa qa_pages/` (generates `<stem>_page_1.png .. page_N.png` and `<stem>_contact_sheet.png`).
2. **Inspect Every Rendered Page Against the 8-Point Visual Checklist**:
   - **No Truncation**: Zero `###` cells, clipped row descriptions (`B` column wide enough for longest label), or truncated multi-word column headers.
   - **Full-Span Banners**: Every `#002060` dark navy section banner and `#D9D9D9` table header spans from Column `B` through the **final data/summary column** of that table (never stopping 1 column short on `CAGR` or `2029E`).
   - **Header & Cell Alignment**: All period and numeric headers (`2025A`, `2026E`, `$M`, `% of PP`) are right-aligned above right-aligned numbers; text/notes headers are left-aligned.
   - **Strict `$` & `DOUBLE` Border Discipline**: `$` appears *only* on top monetary rows and subtotal/total rows (interior rows use accounting format without `$`); `DOUBLE` bottom underlines appear *only* on terminal bottom lines and align horizontally across side-by-side tables.
   - **Summary Column Continuity**: Rightmost summary/terminal columns carry the exact same bolding and top/bottom rules on subtotal/total rows as period columns.
   - **Zero Stray Scratch Cells**: No exposed chart feeder blocks or scratch calculations to the right of or below presentation tables.
   - **Pitchbook Chart Polish**: Charts never overlap table rows or memo lines; Price-Volume charts show `#002060` Share Price line (`LEFT_AXIS`) in front of `#B4C6E7` Volume bars (`RIGHT_AXIS`) with bottom legends and single-line `mmm-yy` dates.
   - **Clean Landscape Pagination**: Every schedule fits 1-page wide in landscape without horizontal column splitting.

---

## Phase 5: Surgical Polish Pass, Re-Verification & Packaging Hygiene

1. **Batch All Visual & Tie-Out Fixes into One Surgical Pass**:
   - Fix column pixel widths, banner end-columns, `$` vs. accounting formats, dynamic `TEXT(...)` notes, or chart staging relocation in a single targeted pass (`openpyxl` rebuild for `.xlsx`, or a focused polish pass on Google Sheets).
2. **Re-Verify to Zero Defects**:
   - Re-run `--audit-only --check-colors` (`0` issues) and re-render `--render-qa` to visually confirm every modified page is pitchbook-ready.
   - If delivering `.xlsx` files inside a chat UI whose native spreadsheet previewer strips styling, consider pairing the `.xlsx` with its rendered visual preview `.pdf` when the user wants to inspect formatting inline.
3. **Skill Repository & Storage Hygiene**:
   - Whenever updating `scripts/biws_style.py` or `scripts/biws_gsheets.py` inside the skill package, delete `scripts/__pycache__` (`rm -rf .../scripts/__pycache__`) after running Python tests and before persisting the skill directory so `.pyc` binaries never trigger skill archive validation errors.
