# biws-excel-modeling

An AI agent skill and bundled Python `openpyxl` helper library for building institutional investment banking (IB) Microsoft Excel (`.xlsx`) financial models strictly compatible with **Breaking Into Wall Street (BIWS)** formatting conventions and the desktop `BIWS-Macros.xlam` add-in (`Color_Code`, `Input_Box`, `Number_Format_Cycle`, `Print_Format`, and `Insert_TOC`).

## Contents

- `SKILL.md` - Agent skill instructions covering BIWS RGB palette rules, 4-part custom number formats, `B2` title & dynamic `ToC` contract, IB tab ordering, portable native formulas, and verification workflow.
- `scripts/biws_style.py` - Reusable `openpyxl` styling library and CLI post-processor (`python3 scripts/biws_style.py model.xlsx`) that applies exact BIWS formatting and builds an OOXML-compliant front `ToC` sheet.

## Key Features

- **Exact `BIWS-Macros.xlam` RGB interoperability:** Uses `#FFFF99` solid fill and `#B2B2B2` thin grey borders for input boxes, `#D9D9D9` grey schedule headers, `#0000FF` blue font for hardcoded numeric inputs (and text/dropdown switches inside yellow boxes), `#00B050` green **strictly** for pure single-cell cross-sheet passthrough links, `#000000` black for same-sheet and calculated cross-sheet formulas, and `#FF0000` red for external workbook links.
- **Byte-identical 4-part accounting formats:** `currency_int`, `accounting_int`, `currency_dec`, `percent`, `integer`, and `multiple` (plus `percent_int`, `bps`, `date`, `month_year`, and `year`).
- **Dynamic Table of Contents (`ToC`):** Reads each visible tab's `B2` title and generates clickable internal hyperlinks with `=_xlfn.SHEET(INDIRECT("'"&D5&"'!A1"))` tab numbering compatible with both Microsoft Excel and headless LibreOffice Calc.
- **Portable native formulas:** Replaces VBA add-in UDFs with native `YEARFRAC` CAGR and `IFERROR(..., "N/A")` helpers so recipients never see `#NAME?` errors.

## Usage

### As an Agent Skill
Install or reference this repository so your agent loads `SKILL.md` and imports `scripts/biws_style.py` when building `.xlsx` financial models (3-statement models, DCF, LBO, M&A accretion/dilution, trading comps, and precedent transactions).

### Standalone CLI Post-Processor
```bash
python3 scripts/biws_style.py path/to/model.xlsx
python3 scripts/biws_style.py path/to/model.xlsx --no-toc
python3 scripts/biws_style.py path/to/model.xlsx --print-mode
```
