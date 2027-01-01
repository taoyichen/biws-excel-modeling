# biws-excel-modeling

An AI agent skill and bundled Python `openpyxl` styling/auditing library for building institutional investment banking (IB) Microsoft Excel (`.xlsx`) financial models strictly compatible with **Breaking Into Wall Street (BIWS)** conventions, Managing Director (MD) review standards, and the desktop `BIWS-Macros.xlam` add-in (`Color_Code`, `Input_Box`, `Number_Format_Cycle`, `Print_Format`, `Price_Volume_Graph`, and `Insert_TOC`).

## Contents

- `SKILL.md` - Agent skill specification covering BIWS RGB palette rules, 4-part custom accounting formats, `B2` title & dynamic `ToC` contract, MD sign-off rules (side-by-side table spacers, double-underline discipline, DCF mid-year discounting, LBO fee amortization, zero buried formula constants), and non-destructive verification.
- `scripts/biws_style.py` - Reusable `openpyxl` styling, charting, formula-caching, and MD-auditing engine (`python3 scripts/biws_style.py model.xlsx --recalc --audit`).

## Key Features

- **Exact `BIWS-Macros.xlam` RGB interoperability:** `#FFFF99` solid fill with `#B2B2B2` thin grey borders for editable driver cells, `#D9D9D9` grey schedule headers, `#002060` IB navy banners, `#0000FF` blue font for hardcoded constants (and text/dropdown switches inside yellow boxes), `#00B050` green **strictly** for single-cell cross-sheet passthrough links, `#000000` black for same-sheet and calculated cross-sheet formulas, and `#FF0000` red for external workbook links.
- **Byte-identical 4-part custom number formats & non-destructive caching:** Preserves exact `BIWS-Macros.xlam` `Number_Format_Cycle` strings and `showGridLines=False` by evaluating formulas in headless LibreOffice and injecting cached `<v>` results directly into `openpyxl` XML (`recalc_and_cache_values`).
- **Dynamic Table of Contents (`ToC`) & MD delivery hygiene:** Reads each visible tab's `B2` title, builds clickable internal hyperlinks with `=_xlfn.SHEET(INDIRECT("'"&D5&"'!A1"))` tab numbering, opens on `ToC` at `100%` zoom, ungroups sheets, and resets every worksheet cursor to `A1`.
- **Institutional IB charts & MD hygiene linter:** Includes `style_ib_column_chart`, dual-axis `add_price_volume_chart` (left Share Price line in front of right-axis Volume bars), and `audit_biws_model` to catch buried numeric constants in formulas or hardcoded blue values in projected columns.

## Usage

### As an Agent Skill
Install or reference this repository so your agent loads `SKILL.md` and imports `scripts/biws_style.py` when generating `.xlsx` financial models (3-statement models, DCF, LBO, M&A accretion/dilution, trading comps, and precedent transactions).

### Standalone CLI Post-Processor & MD Linter
```bash
python3 scripts/biws_style.py path/to/model.xlsx --recalc --audit
python3 scripts/biws_style.py path/to/model.xlsx --no-toc
python3 scripts/biws_style.py path/to/model.xlsx --print-mode
```
