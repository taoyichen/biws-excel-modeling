# End-to-End BIWS Model Construction & Closed-Loop MD QA Playbook

This playbook distills the battle-tested engineering and Managing Director (MD) review process used to build, debug, and sign off complex multi-tab corporate and Financial Institutions Group (FIG / Commercial Bank) models across **Microsoft Excel (`.xlsx`)** and **Google Sheets** (3-Statement + DCF, Multi-Tranche LBO, M&A Merger / PPA / Accretion-Dilution, Multi-Segment SOTP, and Commercial Bank NIM / CECL / Basel III RWA-CET1 / DDM / Residual Income / Regression Comps).

---

## Why One-Shot Spreadsheet Generation Fails MD Review

Even when an AI knows corporate finance theory and BIWS colors, single-pass spreadsheet generation consistently fails institutional review due to six failure modes:

1. **Multi-Tab Context & Boilerplate Fatigue**: Writing repetitive cell-by-cell styling code causes quality decay by Tabs 5–10 (dropped total borders, missing `$` signs, unstyled summary columns, or skipped `B2` titles).
2. **Cross-Tab Column Drift**: Starting multi-year `Assumptions` tables in Column `C` (`2026E`) while financial statements put `2024A`/`2025A` in Columns `C:D` and `2026E` in Column `E` shifts unanchored cross-sheet links off by one or two columns.
3. **Domain Misapplication on FIG / Commercial Banks**: Applying corporate templates (EBITDA, EV/EBITDA, WACC, DSO/DIO/DPO, or Unlevered FCF) to depository banks — or introducing circular average-cash/NII loops and forgetting `-NCOs` in investing loan cash flows so `Assets != L&E`.
4. **Destructive Formula Recalculation in Excel**: Running `libreoffice --headless --convert-to xlsx` directly overwrites `openpyxl`'s `styles.xml` — re-enabling gridlines (`showGridLines=True`) and corrupting `[$$-409]` custom number formats.
5. **Silent Visual & Print Defects**: Formula linters cannot see `#002060` banners stopping one column short, clipped indented hierarchy labels, swapped dual-axis Y-axis titles, price lines buried behind volume bars, or exposed chart-feeder scratch tables.
6. **Cross-Platform Formula & RGB Drift**: Excel `{=TABLE(...)}` data tables fail in Google Sheets; `=LET(...)` / `=XLOOKUP(...)` break older Excel builds; shorthand `"Jan-25"` strings misparse as `Month-Day` in Google Sheets; and 6-decimal float rounding truncates BIWS Green `#00B050` (`80/255`) to `#00B04F` (`79/255`).

The 5-phase workflow below eliminates every one of these failure modes systematically.

---

## Phase 1: Upfront Architecture & Column-Aligned Blueprint

Before writing a single formula or calling a spreadsheet tool, lock down four structural invariants:

1. **Left-to-Right Institutional Tab Sequence**:
   - **Corporate IB**: `ToC` -> `Executive Summary` -> `Assumptions` -> Segment/Backlog Build & Core Statements (`IS`, `BS`, `CFS`) -> `Debt & WC` -> Valuation & Comps (`DCF`, `LBO`, `SOTP & Comps`).
   - **FIG / Commercial Bank**: `ToC` -> `Executive Summary` -> `Assumptions` -> `Avg BS & NIM` -> `Loans & CECL` -> `Income Statement` -> `Balance Sheet` -> `Cash Flow Statement` -> `Reg Capital & RWA` -> `DDM & Residual Inc` -> `Bank Comps`.
2. **Locked Fiscal-Period Column Map Across Every Tab**:
   - Reserve Column `A` as a narrow left margin (`width = 3` in Excel; `28px` in Google Sheets) and Column `B` for line-item descriptions (`B2` = 14pt bold sheet title + unit convention).
   - Assign **identical column letters** to identical fiscal periods across every multi-year schedule — **including `Assumptions`**. On multi-column comps/SOTP schedules, group all left-aligned text metadata columns (`Company`, `Ticker`, `Tier / Methodology`) before right-aligned numeric columns so every column maintains 100% type and alignment homogeneity.
3. **100% Centralized Drivers & Dynamic `TEXT(...)` Labels**:
   - Place every mutable macro, rate-beta, credit/CECL, operating, regulatory-capital, tax, financing, and valuation driver on `Assumptions` inside `#FFFF99` yellow input boxes (`#B2B2B2` thin 4-sided borders), driven by a `Scenario Switch` (`1 = Base Case, 2 = Upside Case, 3 = Downside Case`) using `CHOOSE` or `INDEX`.
   - Use live `TEXT(...)` formulas for any row label or note citing a mutable assumption (`="Less: Income Taxes ("&TEXT(Assumptions!$C$36,"0.0%")&")"`).
4. **Non-Circular FIG / Commercial Bank Balancing Blueprint**:
   - Project core earning assets (`Loans by Category`, `AFS/HTM Securities`) and core funding (`Deposits by Type`, `Scheduled FHLB Advances`, `Subordinated/Senior Debt`) from exogenous growth/runoff drivers so their `(Beginning + Ending) / 2` average balances on `Avg BS & NIM` are **100% non-circular**.
   - Use `Beginning Interest-Bearing Deposits at Fed` (which carry a `0%` Basel III risk weight) for Fed Reserve interest income, solve CECL `Provision = Required Ending ACL - Beginning ACL + NCOs`, size `Share Repurchases = MAX(0, (Pre_Buyback_CET1 - Target_CET1_% * Total_RWA) * Sweep_%)`, and set `Investing Loan Originations = -(Ending Gross Loans - Beginning Gross Loans + NCOs)` on the Bank Cash Flow Statement so `+ Provision` in Operating Cash Flow reconciles $-\Delta\text{Net Loans}$ and `Ending Cash & Fed Reserves` balances the Bank Balance Sheet (`Assets - [L + E] == 0.00`) with zero circularity.

---

## Phase 2: Surface-Specific Build Execution

### Track A — Microsoft Excel (`.xlsx` via `openpyxl` + `scripts/biws_style.py`)

1. **Delegate Styling to `biws_style.py` Helpers**:
   - Initialize every content sheet with `init_biws_sheet(ws, "Title ($ in Millions, except per-share data)", freeze_cell="C6")`.
   - Build tables using `style_section_banner`, `style_table_headers`, `style_input_box`, `style_ratio_row`, `style_total_row`, and `set_number_format` (`percent_dec2` for NIM/NCO/CET1/$K_e$, `multiple_dec2` for `P / TBV`, `bps` for spread/NIM changes).
   - Let `finalize_biws_workbook(wb)` run `apply_color_code(wb)` + `insert_toc(wb)` + `reset_workbook_views(wb)` deterministically after all formulas are written.
2. **Chart Z-Order & OOXML Axis Wiring**:
   - Use `add_bar_line_combo_chart` for `$M` left-axis bars + `%` right-axis NIM/margin/ROTCE line charts, and `add_price_volume_chart` for left-axis `#002060` Share Price line layered in front of right-axis `#B4C6E7` Volume bars (`recalc_and_cache_values` normalizes `<valAx axPos="l">` before `<valAx axPos="r">` automatically).
3. **Auto-Fit + Targeted Width Overrides**:
   - Run `autofit_columns(ws)` (which accounts for bold text, `indent` padding, `" bps"`/`" x"` suffixes, and dynamic `TEXT(...)` labels) before `finalize_biws_workbook(wb)`.

### Track B — Google Sheets (Workspace Agent or `scripts/biws_gsheets.py`)

1. **Two-Pass Orchestration for Complex (6+ Tab) Live Sheets** or **Direct `.xlsx` Cross-Compilation**:
   - When building via Workspace `sheets_agent`, split 6+ tab builds into Pass 1 (Foundation & Core Schedules) and Pass 2 (Valuation, Executive Dashboard, Charts & `#gid` `ToC`).
   - When cross-compiling an audited `.xlsx` via `xlsx_to_gsheets_payloads`, all grid values, formulas, 8-decimal lossless RGB colors, borders, merges, `#gid` `ToC` links, and embedded `COLUMN` / dual-axis `COMBO` charts compile directly into `spreadsheets.create` + `batchUpdate` payloads.

---

## Phase 3: Non-Destructive Formula Evaluation & Programmatic MD Tie-Outs

1. **Evaluate & Cache Without Corrupting Styles**:
   - Run `recalc_and_cache_values(xlsx_path)` on `.xlsx` (or export `.xlsx` + `.pdf` from Google Sheets).
2. **Run the Automated BIWS & MD Linter (`0` Issues Required)**:
   - Execute `python3 scripts/biws_style.py <model_or_export.xlsx> --audit-only --check-colors` and `python3 scripts/biws_gsheets.py --from-xlsx <model.xlsx> --check-colors`.
3. **Run Domain-Specific Mathematical Tie-Out Assertions**:

| Model Type | Mandatory Programmatic MD Tie-Out Assertions (`diff < 1e-6`) |
| :--- | :--- |
| **3-Statement, SOTP & DCF** | `Assets - (Liabilities + Equity) == 0.00` (`"OK"`) in every `A`/`E` column; `Segment Sums == Consolidated IS`; `BS Ending Cash == CFS Ending Cash`; Gordon Growth vs. Exit Multiple TV discount conventions; `5x5 WACC x TGR / Exit Center == DCF Bridge Share Price`. |
| **LBO & Debt Sweep** | `Total Sources == Total Uses`; capitalized financing fees amortized non-cash in `EBT` and added back in `FCF`; optional cash sweep guarded by `MIN(Beginning_Debt, MAX(0, FCF * Sweep_%))` with `Ending Debt >= 0`; `Entry/Exit Matrix Center == Base Sponsor IRR & MoIC`. |
| **M&A Merger & PPA** | `Total Sources == Total Uses`; `Excess Purchase Price == Intangibles + PP&E Write-Up - DTL + New Goodwill`; Target equity & historical goodwill eliminated (`PF BS Check == 0.00`); GAAP & Cash EPS accretion/dilution + break-even synergies reconcile; `5x5 Matrix Centers == Live Outputs`. |
| **FIG / Commercial Bank** | `Total Assets == Total Liabilities + Equity` (`0.00`, `"OK"`) across all `A`/`E` years; `CFS Ending Cash & Fed Reserves == BS Cash + Fed Reserves`; `Beg ACL + Provision - NCOs == End ACL`; `NII == Avg IEA * Yield - Avg IBL * Cost` & `NIM == NII / Avg IEA`; `Tier 2 Qualifying ACL <= 1.25% * Credit RWA` & `Post-Buyback CET1 / RWA >= Target CET1 %`; `DDM (Gordon & Exit P/TBV) + Residual Income 5x5 Centers == Live Implied Share Prices`; `SLOPE/INTERCEPT P/TBV vs. ROTCE Regression R-squared & Implied Share Price reconcile`. |

---

## Phase 4: Visual PDF Rendering & 8-Point MD Red-Pen Page Inspection

1. **Render Per-Page PNGs & Contact Sheet**:
   - Run `python3 scripts/biws_style.py <model.xlsx_or_export.pdf> --audit-only --check-colors --render-qa qa_pages/`.
2. **Inspect Every Rendered Page Against the 8-Point Visual Checklist**:
   - **No Truncation**: Zero `###` cells, clipped indented hierarchy labels, or truncated multi-word headers.
   - **Full-Span Banners**: Every `#002060` banner and `#D9D9D9` header spans from Column `B` through the final summary column.
   - **Header & Cell Alignment**: Period/numeric headers right-aligned above right-aligned numbers; text metadata headers left-aligned.
   - **Strict `$` & `DOUBLE` Border Discipline**: `$` strictly on top monetary rows and subtotal/total rows; `DOUBLE` underlines strictly on terminal rows.
   - **Summary Column Continuity**: Rightmost CAGR/delta columns carry full bolding and top/bottom borders on subtotal/total rows.
   - **Zero Stray Scratch Cells**: Chart staging lives cleanly under Section 4 of `Assumptions`.
   - **Pitchbook Chart Polish**: Unswapped left/right axis titles, foreground lines in front of background bars, bottom legends, and single-line `mmm-yy` dates.
   - **Clean Landscape Pagination**: Every schedule fits 1-page wide in landscape without horizontal column splitting.

---

## Phase 5: Surgical Polish Pass, Re-Verification & Skill Hygiene

1. **Batch All Visual & Tie-Out Fixes into One Surgical Pass**, re-verify `0` linter issues, and re-inspect updated PNG pages.
2. **Always Install & Use the Latest Skill Package**: Delete `scripts/__pycache__` before persisting updates to skill storage, re-materialize the installed skill resources, and run model builds/audits directly against the installed skill directory.
