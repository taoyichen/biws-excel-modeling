# biws-excel-modeling

An AI agent skill, closed-loop Managing Director (MD) QA playbook, and dual Python styling, auditing, visual-preview, and cross-compilation toolkit for building institutional investment banking (IB) financial models in **both Microsoft Excel (`.xlsx`) and Google Sheets** — strictly aligned with **Breaking Into Wall Street (BIWS)** conventions and the desktop `BIWS-Macros.xlam` add-in (`Color_Code`, `Input_Box`, `Number_Format_Cycle`, `Print_Format`, `Price_Volume_Graph`, and `Insert_TOC`).

## Contents

- `SKILL.md` — Core agent skill specification covering dual surface routing (Excel `.xlsx` vs. Google Sheets Workspace agents & API v4), the **5-Phase End-to-End Construction & Closed-Loop MD QA Process**, BIWS RGB provenance rules, and platform-adapted 4-part accounting formats & `ToC` contracts.
- `references/md_build_and_qa_playbook.md` — Practitioner playbook distilling the full multi-model build & red-pen QA methodology: why one-shot builds fail MD review, cross-tab fiscal column alignment, 2-pass Google Sheets orchestration, non-destructive LibreOffice `<v>` XML formula caching, domain tie-out assertion matrices (3-Statement/DCF, LBO, M&A/PPA, Multi-Segment SOTP), and the 8-point visual PDF page-inspection checklist.
- `scripts/biws_style.py` — `openpyxl` Excel (`.xlsx`) styling, strict format-key validation (`currency_int`, `accounting_int`, `currency_dec1`, `accounting_dec1`, `currency_dec`, `accounting_dec`, `percent`, `multiple`, `integer`), bold/formula-aware `autofit_columns`, cross-sheet charting with dual-axis `<valAx>` XML normalization, non-destructive LibreOffice `<v>` formula-caching, MD-auditing (`--audit` / `--audit-only --check-colors`), and visual PDF + PNG contact-sheet QA renderer (`--render-qa`).
- `scripts/biws_gsheets.py` — Google Sheets API v4 (`spreadsheets.batchUpdate` / `gspread`) styling, lossless 8-decimal ceiling RGB converter (preserving exact `#00B050` on `.xlsx` round-trips), `#gid` `ToC` builder, dual-axis `COMBO` Price-Volume chart generator, live `includeGridData` `Color_Code` & MD linter, and `.xlsx` -> Google Sheets cross-compiler.

## End-to-End Closed-Loop MD Process

1. **Blueprint & Fiscal Column Alignment**: Lock identical column letters per fiscal year across all tabs (including historical `"–"` placeholders on multi-year `Assumptions` grids), group left-aligned text metadata columns before right-aligned numeric columns on multi-column comps/SOTP schedules, centralize 100% of drivers in `#FFFF99` yellow input boxes with a `CHOOSE`/`INDEX` scenario switch, and use live `TEXT(...)` formulas for dynamic labels/notes.
2. **Surface-Specific Build**: Use `biws_style.py` helpers + `finalize_biws_workbook` for `.xlsx`, or a 2-pass build for complex 6+ tab Google Sheets (reusing `Sheet1` as `ToC`, using ISO `yyyy-mm-dd` dates for `mmm-yy` charts, and writing closed-form universal Excel+Sheets algebra without `TABLE`, `LET`, `LAMBDA`, or `XLOOKUP`).
3. **Non-Destructive Evaluation, Linting & Tie-Outs**: Inject cached `<v>` values via `recalc_and_cache_values` (preserving `openpyxl` styles, dual-axis `<valAx>` order, and `showGridLines=False`), or export Google Sheets to `.xlsx` + `.pdf`. Require **0 issues** on `--audit-only --check-colors` and assert mathematical tie-outs (`Assets == L&E`, `Sources == Uses`, `Segment Sums == Consolidated IS`, `Sensitivity Center == Live Output`).
4. **Visual PDF & Contact-Sheet Red-Pen Review**: Render every page to high-DPI PNGs + a composite contact sheet (`--render-qa`) and inspect visually for full-span `#002060` banners, zero clipped headers across stacked tables, top/total-only `$` signs, terminal-only `DOUBLE` underlines, zero exposed chart helper tables, and foreground `#002060` price lines over `#B4C6E7` right-axis volume bars.
5. **Surgical Polish & Re-Verification**: Batch all visual/layout fixes into one surgical pass and re-verify `0` linter issues + clean rendered pages before delivery.

## Validated Reference Models

- **Excel (`.xlsx`) & Cross-Compiled Google Sheets API v4**:
  - 6-tab SaaS 3-Statement & DCF Model
  - 6-tab Industrial LBO & Multi-Tranche Debt Sweep Model
  - 9-tab Optical / AI Interconnect Integrated 3-Statement, Debt Sweep, Unlevered DCF, Public Comps, Precedent M&A & Football-Field Model (`Project Apex`)
  - 10-tab Aerospace & Defense Multi-Segment Contract Backlog Build, Integrated 3-Statement, Debt Sweep, DCF & Sum-of-the-Parts (SOTP) Spin-Off Model (`Project Vanguard`)
- **Google Sheets (Live Workspace + `.xlsx`/`.pdf` Round-Trip)**:
  - 7-tab M&A Merger, Purchase Price Allocation (PPA), Pro Forma Balance Sheet, Optional Cash-Sweep Debt Schedule, GAAP/Cash EPS Accretion-Dilution & Synergy DCF Model (`Project Photon`)

## Usage

### Excel (`.xlsx`) Post-Processor, Export Auditor & Visual PDF/PNG QA Renderer
```bash
python3 scripts/biws_style.py path/to/model.xlsx --recalc --audit --check-colors --render-qa qa_pages/
python3 scripts/biws_style.py path/to/gsheets_export.xlsx --audit-only --check-colors --render-qa qa_pages/
python3 scripts/biws_style.py path/to/gsheets_export.pdf --render-qa qa_pages/
python3 scripts/biws_style.py path/to/model.xlsx --print-mode
```

### Google Sheets API v4 Cross-Compiler & MD Linter
```bash
python3 scripts/biws_gsheets.py --from-xlsx path/to/model.xlsx --check-colors --out-json gsheets_payload.json
python3 scripts/biws_gsheets.py --audit-json spreadsheet_grid_data.json --check-colors
```
