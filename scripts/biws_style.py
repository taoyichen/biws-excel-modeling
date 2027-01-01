"""Strict Breaking Into Wall Street (BIWS) openpyxl styling, auditing & post-processing module.

Implements the exact formatting conventions, RGB palette, 4-part custom number formats
(including 2-decimal FIG/Bank NIM, CET1, P/TBV, and basis-point formats), cell provenance
color-coding, Table of Contents generator, portable CAGR/error formulas, dual-axis
Bar+Line & Price-Volume institutional IB charts, MD workbook hygiene (A1 cursor reset,
100% zoom, ToC active tab), non-destructive LibreOffice formula value caching, and
MD-level formula, cross-sheet link, period-alignment, and color-provenance auditing.
"""

from __future__ import annotations

import argparse
import os
from datetime import date, datetime
from pathlib import Path
import re
import shutil
import subprocess
import tempfile
import xml.etree.ElementTree as ET
import zipfile

import openpyxl
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.worksheet.views import Selection

# Exact BIWS RGB hex codes (6-char uppercase RGB for openpyxl)
COLOR_BLUE_INPUT = "0000FF"      # RGB(0, 0, 255) - hardcoded numeric inputs & yellow-box text inputs
COLOR_BLACK_FORMULA = "000000"   # RGB(0, 0, 0) - same-sheet formulas, cross-sheet math, labels
COLOR_GREEN_LINK = "00B050"      # RGB(0, 176, 80) - pure passthrough cross-sheet links (=Sheet!B5)
COLOR_RED_EXTERNAL = "FF0000"    # RGB(255, 0, 0) - external workbook links (=[Book.xlsx]Sheet!B5)

FILL_WHITE = "FFFFFF"            # RGB(255, 255, 255)
FILL_INPUT_YELLOW = "FFFF99"     # RGB(255, 255, 153) - exact BIWS Input_Box fill required by macros
FILL_HEADER_GREY = "D9D9D9"      # RGB(217, 217, 217) - exact BIWS ToC & schedule table header fill
FILL_BANNER_NAVY = "002060"      # Classic IB dark navy section banner fill (white bold text)
FILL_SUBHEADER_BLUE = "D9E1F2"   # Soft IB accent subheader fill

CHART_NAVY = "002060"            # Primary institutional chart series fill / line stroke
CHART_SLATE = "8EA9DB"           # Secondary institutional chart series fill
CHART_VOLUME_FILL = "B4C6E7"     # Muted steel-blue volume column fill behind dark navy price line
CHART_ACCENT_BURGUNDY = "C00000" # High-contrast institutional accent line for right-axis % margins/NIM

BORDER_INPUT_GREY = "B2B2B2"     # RGB(178, 178, 178) - exact BIWS Input_Box thin grey border
BORDER_BLACK = "000000"          # RGB(0, 0, 0) - table header & total underlines
COLOR_HYPERLINK = "0563C1"       # Standard Office hyperlink blue

FONT_FAMILY = "Calibri"

# Exact 6 BIWS Number_Format_Cycle strings (byte-identical to BIWS-Macros.xlam) plus IB & FIG companions
BIWS_FORMATS: dict[str, str] = {
    "currency_int": '_([$$-409]* #,##0_);_([$$-409]* (#,##0);_([$$-409]* "-"_);_(@_)',
    "accounting_int": '_(* #,##0_);_(* (#,##0);_(* "-"_);_(@_)',
    "currency_dec1": '_([$$-409]* #,##0.0_);_([$$-409]* (#,##0.0);_([$$-409]* "-"_);_(@_)',
    "accounting_dec1": '_(* #,##0.0_);_(* (#,##0.0);_(* "-"_);_(@_)',
    "currency_dec": '_([$$-409]* #,##0.00_);_([$$-409]* (#,##0.00);_([$$-409]* "-"??_);_(@_)',
    "accounting_dec": '_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)',
    "percent": '_(0.0%_);(0.0%);_("\u2013"_);_(@_)',
    "percent_dec2": '_(0.00%_);(0.00%);_("\u2013"_);_(@_)',
    "integer": '#,##0_);(#,##0);-_);@_)',
    "multiple": '_(0.0 x_);(0.0 x);_("\u2013"_);_(@_)',
    "multiple_dec2": '_(0.00 x_);(0.00 x);_("\u2013"_);_(@_)',
    # Additional IB & FIG modeling companion formats
    "percent_int": '_(0%_);(0%);_("\u2013"_);_(@_)',
    "bps": '_(#,##0" bps"_);(#,##0" bps");_("\u2013"_);_(@_)',
    "bps_dec1": '_(#,##0.0" bps"_);(#,##0.0" bps");_("\u2013"_);_(@_)',
    "date": "yyyy-mm-dd",
    "month_year": "mmm-yy",
    "year": "0",
}

# Operators excluded by BIWS Color_Code when testing whether a cross-sheet "!" formula is a pure link
_BIWS_DISALLOWED_OPERATORS = ("*", "+", "-", "/", "%", "^", ">=", "<=", "<>", ">", "<", "&")

# Strict single-cell cross-sheet passthrough pattern: =Sheet1!A1 or ='Income Statement'!$B$12
_PURE_SHEET_LINK_RE = re.compile(
    r"^=(?:'(?:[^']|'')+'|[A-Za-z_][A-Za-z0-9_.]*)!\$?[A-Za-z]{1,3}\$?[1-9][0-9]*$"
)

# External workbook reference pattern matching BIWS "*.xls*]*!*" or bracketed [Workbook]Sheet!Cell
_EXTERNAL_LINK_RE = re.compile(
    r"^=.*(?:\bIMPORTRANGE\s*\(|\bGOOGLEFINANCE\s*\(|\.xls[a-zA-Z]*\].*!|\[.+\].*!)",
    re.IGNORECASE,
)

# Regex helpers for MD formula hygiene auditing
_QUOTED_STR_RE = re.compile(r'"(?:""|[^"])*"')
_SHEET_PREFIX_RE = re.compile(r"(?:'(?:[^']|'')+'|(?<![A-Za-z0-9_$'])[A-Za-z_][A-Za-z0-9_.]*)!")
_CELL_REF_RE = re.compile(r"\$?[A-Za-z]{1,3}\$?[1-9][0-9]*")
_FUNC_NAME_RE = re.compile(r"\b(?:_xlfn\.)?[A-Za-z_][A-Za-z0-9_.]*\s*\(")
_NUM_LITERAL_RE = re.compile(r"(?<![A-Za-z0-9_.])(?:\d+\.\d+|\d+)(?![A-Za-z0-9_])")
_NON_PORTABLE_FUNC_RE = re.compile(
    r"\b(?:LET|LAMBDA|MAKEARRAY|MAP|REDUCE|SCAN|BYROW|BYCOL|XLOOKUP|XMATCH|TABLE)\s*\(",
    re.IGNORECASE,
)
_CROSS_SHEET_CELL_RE = re.compile(
    r"(?:'((?:[^']|'')+)'|(?<![A-Za-z0-9_$'])([A-Za-z_][A-Za-z0-9_.]*))!(\$?[A-Za-z]{1,3})(\$?[1-9][0-9]*)(?!\s*:)"
)
_PERIOD_YEAR_RE = re.compile(r"^(?:FY)?(20\d{2})\s*(?:[AEP]|/\s*(?:PF|Close))?$", re.IGNORECASE)
_ERROR_TOKENS = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#ERROR!")


def _norm_rgb(color_obj) -> str | None:
    """Extracts uppercase 6-char RGB hex from an openpyxl Color, or None if unset/theme."""
    if color_obj is None or getattr(color_obj, "type", None) != "rgb":
        return None
    rgb = getattr(color_obj, "rgb", None)
    if not rgb or not isinstance(rgb, str):
        return None
    rgb = rgb.upper()
    if len(rgb) == 8:
        if rgb == "00000000":
            return None
        return rgb[2:]
    return rgb if len(rgb) == 6 else None


def _rgb_matches(actual_hex: str | None, expected_hex: str, tol: int = 1) -> bool:
    """Compares two 6-char RGB hex strings with +/-tol channel tolerance for Google Sheets .xlsx exports."""
    if actual_hex is None:
        return expected_hex == COLOR_BLACK_FORMULA
    if len(actual_hex) != 6 or len(expected_hex) != 6:
        return False
    return (
        abs(int(actual_hex[0:2], 16) - int(expected_hex[0:2], 16)) <= tol
        and abs(int(actual_hex[2:4], 16) - int(expected_hex[2:4], 16)) <= tol
        and abs(int(actual_hex[4:6], 16) - int(expected_hex[4:6], 16)) <= tol
    )


def _classify_bg(cell) -> str:
    """Returns 'white', 'yellow', or 'other' matching BIWS Color_Code background rules."""
    fill = cell.fill
    if fill is None or fill.fill_type in (None, "none"):
        return "white"
    if fill.fill_type != "solid":
        return "other"
    fg = _norm_rgb(fill.start_color) or _norm_rgb(fill.fgColor)
    if fg in (None, FILL_WHITE):
        return "white"
    if fg and _rgb_matches(fg, FILL_INPUT_YELLOW, tol=2):
        return "yellow"
    if fg and _rgb_matches(fg, FILL_WHITE, tol=2):
        return "white"
    return "other"


def is_external_workbook_link(formula: str) -> bool:
    """True when a formula links to an external Excel workbook or Google Sheets external feed."""
    return bool(_EXTERNAL_LINK_RE.match(formula.strip()))


def is_pure_cross_sheet_link(formula: str) -> bool:
    """True only for direct single-cell cross-sheet links with no math/functions.

    Matches BIWS Color_Code rules (excludes +, -, *, /, %, ^, <, >, <=, >=, <>, &)
    and also rejects aggregation functions like =SUM(Sheet1!B2:B10) so calculated
    cross-sheet expressions remain black.
    """
    expr = formula.strip()
    if "!" not in expr or is_external_workbook_link(expr):
        return False
    if not _PURE_SHEET_LINK_RE.match(expr):
        return False
    bang_idx = expr.rfind("!")
    sheet_part = expr[1:bang_idx]
    ref_part = expr[bang_idx + 1 :]
    if sheet_part.startswith("'") and sheet_part.endswith("'"):
        check_str = ref_part
    else:
        check_str = expr[1:]
    return not any(op in check_str for op in _BIWS_DISALLOWED_OPERATORS)


def _copy_font_with_color(cell, rgb_hex: str) -> Font:
    """Preserves cell font styling while updating RGB font color."""
    f = cell.font or Font(name=FONT_FAMILY, size=11)
    return Font(
        name=f.name or FONT_FAMILY,
        size=f.size or 11,
        bold=f.bold,
        italic=f.italic,
        underline=f.underline,
        strike=f.strike,
        vertAlign=f.vertAlign,
        color=rgb_hex,
    )


def apply_color_code(wb: openpyxl.Workbook, print_mode: bool = False) -> None:
    """Applies BIWS Color_Code (Ctrl+Shift+C) or Print_Format (Ctrl+Shift+P) across all sheets."""
    for ws in wb.worksheets:
        if print_mode and ws.views.sheetView:
            ws.views.sheetView[0].showGridLines = False

        if ws.title == "ToC":
            continue

        for row in ws.iter_rows():
            for cell in row:
                val = cell.value
                if val is None or val == "":
                    continue
                if cell.hyperlink is not None:
                    continue

                bg = _classify_bg(cell)
                if bg == "other":
                    continue

                if print_mode:
                    cell.font = _copy_font_with_color(cell, COLOR_BLACK_FORMULA)
                    continue

                is_formula = (cell.data_type == "f") or (isinstance(val, str) and val.startswith("="))
                if is_formula:
                    f_str = str(val)
                    if is_external_workbook_link(f_str):
                        target_color = COLOR_RED_EXTERNAL
                    elif is_pure_cross_sheet_link(f_str):
                        target_color = COLOR_GREEN_LINK
                    else:
                        target_color = COLOR_BLACK_FORMULA
                    cell.font = _copy_font_with_color(cell, target_color)
                elif isinstance(val, (int, float, date, datetime)) and not isinstance(val, bool):
                    cell.font = _copy_font_with_color(cell, COLOR_BLUE_INPUT)
                elif isinstance(val, str):
                    target_color = COLOR_BLUE_INPUT if bg == "yellow" else COLOR_BLACK_FORMULA
                    cell.font = _copy_font_with_color(cell, target_color)


def set_number_format(cell, fmt_key: str) -> None:
    """Applies a named BIWS number format key (or validated custom mask), rejecting unknown snake_case keys."""
    if fmt_key in BIWS_FORMATS:
        cell.number_format = BIWS_FORMATS[fmt_key]
        return
    if re.match(r"^[a-z][a-z0-9_]*$", fmt_key):
        raise ValueError(f"Unknown BIWS number format key {fmt_key!r}; valid keys: {sorted(BIWS_FORMATS)}")
    cell.number_format = fmt_key


def style_input_box(
    cell,
    fmt: str | None = None,
    align: str = "right",
    bold: bool = False,
) -> None:
    """Applies exact BIWS Input_Box (Ctrl+Shift+I) styling (#FFFF99 fill, #B2B2B2 thin borders)."""
    cell.fill = PatternFill(start_color=FILL_INPUT_YELLOW, end_color=FILL_INPUT_YELLOW, fill_type="solid")
    thin_grey = Side(style="thin", color=BORDER_INPUT_GREY)
    cell.border = Border(left=thin_grey, right=thin_grey, top=thin_grey, bottom=thin_grey)

    val = cell.value
    is_formula = (cell.data_type == "f") or (isinstance(val, str) and val.startswith("="))
    color = COLOR_BLACK_FORMULA if is_formula else COLOR_BLUE_INPUT
    cell.font = Font(name=FONT_FAMILY, size=11, bold=bold, color=color)
    cell.alignment = Alignment(horizontal=align, vertical="center")
    if fmt:
        set_number_format(cell, fmt)


def init_biws_sheet(
    ws,
    sheet_title: str,
    subtitle: str | None = None,
    show_gridlines: bool = False,
    freeze_cell: str | None = None,
) -> None:
    """Initializes a worksheet with BIWS's B2 title contract (required by Insert_TOC)."""
    if ws.views.sheetView:
        ws.views.sheetView[0].showGridLines = show_gridlines
    ws.column_dimensions["A"].width = 3
    ws["B2"] = sheet_title
    ws["B2"].font = Font(name=FONT_FAMILY, size=14, bold=True, color=COLOR_BLACK_FORMULA)
    if subtitle:
        ws["B3"] = subtitle
        ws["B3"].font = Font(name=FONT_FAMILY, size=10, italic=True, color=COLOR_BLACK_FORMULA)
    if freeze_cell:
        ws.freeze_panes = freeze_cell
    ws.page_setup.orientation = "landscape"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1


def style_section_banner(ws, start_col: int, end_col: int, row: int, title: str, navy: bool = True) -> None:
    """Styles a section header row across columns [start_col..end_col] without breaking Color_Code."""
    fill_hex = FILL_BANNER_NAVY if navy else FILL_HEADER_GREY
    font_hex = FILL_WHITE if navy else COLOR_BLACK_FORMULA
    fill = PatternFill(start_color=fill_hex, end_color=fill_hex, fill_type="solid")
    bottom_border = Border(bottom=Side(style="thin", color=BORDER_BLACK))
    for col_idx in range(start_col, end_col + 1):
        c = ws.cell(row=row, column=col_idx)
        if col_idx == start_col:
            c.value = title
        c.fill = fill
        c.font = Font(name=FONT_FAMILY, size=11, bold=True, color=font_hex)
        if not navy:
            c.border = bottom_border
        c.alignment = Alignment(horizontal="left", vertical="center")


def style_table_headers(
    ws,
    row: int,
    headers: list[str],
    start_col: int = 2,
    navy: bool = False,
) -> None:
    """Styles a schedule column header row using BIWS #D9D9D9 grey (default) or IB #002060 navy."""
    fill_hex = FILL_BANNER_NAVY if navy else FILL_HEADER_GREY
    font_hex = FILL_WHITE if navy else COLOR_BLACK_FORMULA
    fill = PatternFill(start_color=fill_hex, end_color=fill_hex, fill_type="solid")
    border = Border(bottom=Side(style="thin", color=BORDER_BLACK))
    for offset, text in enumerate(headers):
        col_idx = start_col + offset
        c = ws.cell(row=row, column=col_idx, value=text)
        c.fill = fill
        c.font = Font(name=FONT_FAMILY, size=11, bold=True, color=font_hex)
        c.border = border
        c.alignment = Alignment(
            horizontal="left" if offset == 0 else "right",
            vertical="center",
        )


def style_ratio_row(
    ws,
    row: int,
    start_col: int,
    end_col: int,
    fmt: str | None = "percent",
    indent: int = 1,
) -> None:
    """Styles an analytical growth, margin, or leverage ratio row in italics with slight label indent."""
    lbl = ws.cell(row=row, column=start_col)
    lbl_color = _norm_rgb(lbl.font.color) if lbl.font and lbl.font.color else COLOR_BLACK_FORMULA
    lbl.font = Font(name=FONT_FAMILY, size=11, italic=True, color=lbl_color or COLOR_BLACK_FORMULA)
    lbl.alignment = Alignment(horizontal="left", vertical="center", indent=indent)
    for col_idx in range(start_col + 1, end_col + 1):
        c = ws.cell(row=row, column=col_idx)
        val = c.value
        c_color = _norm_rgb(c.font.color) if c.font and c.font.color else COLOR_BLACK_FORMULA
        c.font = Font(name=FONT_FAMILY, size=11, italic=True, color=c_color or COLOR_BLACK_FORMULA)
        if val is None:
            continue
        is_plain_text = isinstance(val, str) and not val.startswith("=")
        if is_plain_text:
            if val.strip() in ("\u2013", "-", "N/A"):
                c.alignment = Alignment(horizontal="right", vertical="center")
        elif fmt and c.number_format in (None, "", "General"):
            set_number_format(c, fmt)


def style_total_row(
    ws,
    row: int,
    start_col: int,
    end_col: int,
    fmt: str | None = "currency_int",
    double_bottom: bool = True,
) -> None:
    """Styles an IB subtotal (thin top/bottom) or terminal total row (thin top, double bottom)."""
    bottom_style = "double" if double_bottom else "thin"
    border = Border(
        top=Side(style="thin", color=BORDER_BLACK),
        bottom=Side(style=bottom_style, color=BORDER_BLACK),
    )
    for col_idx in range(start_col, end_col + 1):
        c = ws.cell(row=row, column=col_idx)
        c.border = border
        existing_color = _norm_rgb(c.font.color) if c.font and c.font.color else COLOR_BLACK_FORMULA
        c.font = Font(name=FONT_FAMILY, size=11, bold=True, color=existing_color or COLOR_BLACK_FORMULA)
        val = c.value
        is_plain_text = isinstance(val, str) and not val.startswith("=")
        if col_idx > start_col and fmt and not is_plain_text and c.number_format in (None, "", "General"):
            set_number_format(c, fmt)


def insert_toc(wb: openpyxl.Workbook) -> openpyxl.worksheet.worksheet.Worksheet:
    """Creates or refreshes the front 'ToC' tab matching BIWS Insert_TOC (Ctrl+Shift+Alt+T)."""
    toc_name = "ToC"
    if toc_name in wb.sheetnames:
        toc_ws = wb[toc_name]
        toc_ws.delete_rows(1, toc_ws.max_row + 5)
        wb.move_sheet(toc_ws, offset=-wb.sheetnames.index(toc_name))
    else:
        toc_ws = wb.create_sheet(title=toc_name, index=0)

    if toc_ws.views.sheetView:
        toc_ws.views.sheetView[0].showGridLines = False

    toc_ws.column_dimensions["A"].width = 3
    toc_ws["B2"] = "Table of Contents"
    toc_ws["B2"].font = Font(name=FONT_FAMILY, size=14, bold=True, color=COLOR_BLACK_FORMULA)

    headers = ["#", "Sheet Name", "Link to Sheet"]
    header_fill = PatternFill(start_color=FILL_HEADER_GREY, end_color=FILL_HEADER_GREY, fill_type="solid")
    header_border = Border(bottom=Side(style="thin", color=BORDER_BLACK))

    for offset, h_text in enumerate(headers):
        col_idx = 2 + offset
        c = toc_ws.cell(row=4, column=col_idx, value=h_text)
        c.font = Font(name=FONT_FAMILY, size=12, bold=True, color=COLOR_BLACK_FORMULA)
        c.fill = header_fill
        c.border = header_border
        c.alignment = Alignment(horizontal="center" if offset == 0 else "left", vertical="center")

    row_idx = 5
    for ws in wb.worksheets:
        if ws.title == toc_name or ws.sheet_state != "visible":
            continue

        b2_title = ws["B2"].value
        if b2_title is None or (isinstance(b2_title, str) and b2_title.startswith("=")):
            display_title = ws.title
        else:
            display_title = str(b2_title)

        num_cell = toc_ws.cell(
            row=row_idx,
            column=2,
            value=f'=_xlfn.SHEET(INDIRECT("\'"&D{row_idx}&"\'!A1"))',
        )
        num_cell.font = Font(name=FONT_FAMILY, size=12, color=COLOR_BLACK_FORMULA)
        num_cell.alignment = Alignment(horizontal="center", vertical="center")

        name_cell = toc_ws.cell(row=row_idx, column=3, value=display_title)
        name_cell.font = Font(name=FONT_FAMILY, size=12, color=COLOR_BLACK_FORMULA)
        name_cell.alignment = Alignment(horizontal="left", vertical="center")

        link_cell = toc_ws.cell(row=row_idx, column=4, value=ws.title)
        escaped_sheet = ws.title.replace("'", "''")
        link_cell.hyperlink = f"#'{escaped_sheet}'!A1"
        link_cell.font = Font(name=FONT_FAMILY, size=12, color=COLOR_HYPERLINK, underline="single")
        link_cell.alignment = Alignment(horizontal="left", vertical="center")

        row_idx += 1

    toc_ws.page_setup.orientation = "landscape"
    toc_ws.sheet_properties.pageSetUpPr.fitToPage = True
    toc_ws.page_setup.fitToWidth = 1
    toc_ws.page_setup.fitToHeight = 1
    autofit_columns(toc_ws, skip_rows={2}, min_width=8, max_width=105, preserve_col_a_spacer=True)
    return toc_ws


def cagr_formula(
    start_val_cell: str,
    end_val_cell: str,
    start_date_cell: str | None = None,
    end_date_cell: str | None = None,
    periods: int | float | str | None = None,
    wrap_iferror: bool = True,
) -> str:
    """Returns a portable native Excel CAGR formula (avoiding #NAME? from add-in UDFs)."""
    if start_date_cell and end_date_cell:
        exponent = f"1/YEARFRAC({start_date_cell},{end_date_cell},1)"
    elif periods is not None:
        exponent = f"1/({periods})"
    else:
        raise ValueError("Provide either (start_date_cell, end_date_cell) or periods.")
    core = f"({end_val_cell}/{start_val_cell})^({exponent})-1"
    return error_wrap(f"={core}") if wrap_iferror else f"={core}"


def error_wrap(formula: str, fallback: str = '"N/A"') -> str:
    """Wraps an Excel formula in =IFERROR(..., "N/A") matching BIWS Error_Wrap (Ctrl+Shift+E)."""
    clean = formula.strip()
    body = clean[1:] if clean.startswith("=") else clean
    if body.upper().startswith("IFERROR("):
        return f"={body}"
    return f"=IFERROR({body}, {fallback})"


def flip_sign_formula(formula: str) -> str:
    """Toggles =-(...) around a formula matching BIWS Flip_Signs (Ctrl+Shift+N)."""
    clean = formula.strip()
    if clean.startswith("=-(") and clean.endswith(")"):
        return "=" + clean[3:-1]
    body = clean[1:] if clean.startswith("=") else clean
    return f"=-({body})"


def style_ib_column_chart(
    chart: BarChart,
    series_colors: tuple[str, ...] = (CHART_NAVY, CHART_SLATE, CHART_VOLUME_FILL),
) -> None:
    """Applies cohesive institutional IB Navy/Slate colors, bottom legend, and clean axes to a BarChart."""
    chart.y_axis.majorGridlines = None
    chart.x_axis.majorGridlines = None
    chart.y_axis.delete = False
    chart.x_axis.delete = False
    if chart.legend is not None:
        chart.legend.position = "b"
    for idx, ser in enumerate(chart.series):
        ser.graphicalProperties.solidFill = series_colors[idx % len(series_colors)]


def add_bar_line_combo_chart(
    ws,
    anchor_cell: str,
    cat_col: int,
    bar_cols: list[int],
    line_col: int,
    header_row: int,
    end_row: int,
    title: str,
    left_axis_title: str = "$ in Millions",
    right_axis_title: str = "Margin / Rate (%)",
    left_number_format: str = "$#,##0",
    right_number_format: str = "0.00%",
    bar_colors: tuple[str, ...] = (CHART_NAVY, CHART_SLATE, CHART_VOLUME_FILL),
    line_color: str = CHART_ACCENT_BURGUNDY,
    data_ws=None,
    series_in_rows: bool = False,
    cat_row: int | None = None,
    bar_rows: list[int] | None = None,
    line_row: int | None = None,
    start_col: int | None = None,
    end_col: int | None = None,
    width: float = 16.5,
    height: float = 10.5,
) -> None:
    """Adds a dual-axis institutional Bar (left axis) + Line (right axis) combo chart.

    Supports both column-oriented staging tables (series_in_rows=False) and horizontal
    fiscal-period staging blocks (series_in_rows=True, e.g. NII & PPNR bars vs. NIM % line).
    """
    from openpyxl.chart.text import RichText
    from openpyxl.drawing.text import CharacterProperties, Paragraph, ParagraphProperties

    src_ws = data_ws if data_ws is not None else ws
    compact_ticks = RichText(
        p=[Paragraph(pPr=ParagraphProperties(defRPr=CharacterProperties(sz=850)), endParaRPr=CharacterProperties(sz=850))]
    )

    bar_chart = BarChart()
    bar_chart.type = "col"
    bar_chart.grouping = "clustered"
    bar_chart.title = title
    bar_chart.width = width
    bar_chart.height = height
    bar_chart.x_axis.axId = 10
    bar_chart.x_axis.axPos = "b"
    bar_chart.x_axis.crossAx = 100
    bar_chart.x_axis.majorGridlines = None
    bar_chart.x_axis.delete = False
    bar_chart.x_axis.txPr = compact_ticks

    bar_chart.y_axis.axId = 100
    bar_chart.y_axis.axPos = "l"
    bar_chart.y_axis.crossAx = 10
    bar_chart.y_axis.title = left_axis_title
    bar_chart.y_axis.number_format = left_number_format
    bar_chart.y_axis.majorGridlines = None
    bar_chart.y_axis.delete = False

    if series_in_rows:
        if cat_row is None or not bar_rows or line_row is None or start_col is None or end_col is None:
            raise ValueError("series_in_rows=True requires cat_row, bar_rows, line_row, start_col, and end_col.")
        cats_ref = Reference(src_ws, min_col=start_col + 1, min_row=cat_row, max_col=end_col)
        for r_idx in bar_rows:
            b_ref = Reference(src_ws, min_col=start_col, min_row=r_idx, max_col=end_col)
            bar_chart.add_data(b_ref, from_rows=True, titles_from_data=True)
    else:
        cats_ref = Reference(src_ws, min_col=cat_col, min_row=header_row + 1, max_row=end_row)
        for c_idx in bar_cols:
            b_ref = Reference(src_ws, min_col=c_idx, min_row=header_row, max_row=end_row)
            bar_chart.add_data(b_ref, titles_from_data=True)
    bar_chart.set_categories(cats_ref)
    for idx, ser in enumerate(bar_chart.series):
        ser.graphicalProperties.solidFill = bar_colors[idx % len(bar_colors)]

    line_chart = LineChart()
    line_chart.x_axis.axId = 10
    line_chart.x_axis.axPos = "b"
    line_chart.x_axis.crossAx = 200
    line_chart.x_axis.majorGridlines = None
    line_chart.x_axis.delete = False
    line_chart.x_axis.txPr = compact_ticks

    line_chart.y_axis.axId = 200
    line_chart.y_axis.axPos = "r"
    line_chart.y_axis.crossAx = 10
    line_chart.y_axis.crosses = "max"
    line_chart.y_axis.title = right_axis_title
    line_chart.y_axis.number_format = right_number_format
    line_chart.y_axis.majorGridlines = None
    line_chart.y_axis.delete = False

    if series_in_rows:
        l_ref = Reference(src_ws, min_col=start_col, min_row=line_row, max_col=end_col)
        line_chart.add_data(l_ref, from_rows=True, titles_from_data=True)
    else:
        l_ref = Reference(src_ws, min_col=line_col, min_row=header_row, max_row=end_row)
        line_chart.add_data(l_ref, titles_from_data=True)
    line_chart.set_categories(cats_ref)
    if line_chart.series:
        line_chart.series[0].graphicalProperties.line.solidFill = line_color
        line_chart.series[0].graphicalProperties.line.width = 28575

    bar_chart += line_chart
    if bar_chart.legend is not None:
        bar_chart.legend.position = "b"
    ws.add_chart(bar_chart, anchor_cell)


def add_price_volume_chart(
    ws,
    anchor_cell: str,
    date_col: int,
    price_col: int,
    volume_col: int,
    header_row: int,
    end_row: int,
    title: str = "Share Price & Trading Volume",
    data_ws=None,
    width: float = 21.0,
    height: float = 12.0,
) -> None:
    """Adds a dual-axis Share Price (left axis, front line) & Volume (right axis, background bars) chart."""
    from openpyxl.chart.text import RichText
    from openpyxl.drawing.text import CharacterProperties, Paragraph, ParagraphProperties

    src_ws = data_ws if data_ws is not None else ws
    compact_ticks = RichText(
        p=[Paragraph(pPr=ParagraphProperties(defRPr=CharacterProperties(sz=800)), endParaRPr=CharacterProperties(sz=800))]
    )

    vol_chart = BarChart()
    vol_chart.type = "col"
    vol_chart.title = title
    vol_chart.width = width
    vol_chart.height = height
    vol_chart.gapWidth = 0
    vol_chart.x_axis.axId = 10
    vol_chart.x_axis.axPos = "b"
    vol_chart.x_axis.crossAx = 100
    vol_chart.y_axis.axId = 200
    vol_chart.y_axis.axPos = "r"
    vol_chart.y_axis.crossAx = 10
    vol_chart.y_axis.crosses = "max"
    vol_chart.y_axis.title = "Volume Traded (Millions)"
    vol_chart.y_axis.number_format = r'0,, "M"'
    vol_chart.y_axis.majorGridlines = None
    vol_chart.x_axis.majorGridlines = None
    vol_chart.x_axis.delete = False
    vol_chart.y_axis.delete = False

    vol_chart.x_axis.txPr = compact_ticks
    n_pts = max(0, end_row - header_row)
    if width < 18.0 and n_pts >= 10:
        vol_chart.x_axis.tickLblSkip = 2
    vol_ref = Reference(src_ws, min_col=volume_col, min_row=header_row, max_row=end_row)
    cats_ref = Reference(src_ws, min_col=date_col, min_row=header_row + 1, max_row=end_row)
    vol_chart.add_data(vol_ref, titles_from_data=True)
    vol_chart.set_categories(cats_ref)
    if vol_chart.series:
        vol_chart.series[0].graphicalProperties.solidFill = CHART_VOLUME_FILL

    line_chart = LineChart()
    line_chart.x_axis.axId = 10
    line_chart.x_axis.axPos = "b"
    line_chart.x_axis.crossAx = 100
    line_chart.x_axis.majorGridlines = None
    line_chart.x_axis.delete = False
    line_chart.y_axis.axId = 100
    line_chart.y_axis.axPos = "l"
    line_chart.y_axis.crossAx = 10
    line_chart.y_axis.title = "Share Price ($)"
    line_chart.y_axis.number_format = "$#,##0.00"
    line_chart.y_axis.majorGridlines = None
    line_chart.y_axis.delete = False

    line_chart.x_axis.txPr = compact_ticks
    if width < 18.0 and n_pts >= 10:
        line_chart.x_axis.tickLblSkip = 2
    price_ref = Reference(src_ws, min_col=price_col, min_row=header_row, max_row=end_row)
    line_chart.add_data(price_ref, titles_from_data=True)
    line_chart.set_categories(cats_ref)
    if line_chart.series:
        line_chart.series[0].graphicalProperties.line.solidFill = CHART_NAVY
        line_chart.series[0].graphicalProperties.line.width = 28575

    vol_chart += line_chart
    vol_chart.plot_area.catAx = line_chart.x_axis
    vol_chart.plot_area.valAx = line_chart.y_axis
    vol_chart.plot_area.valAx = vol_chart.y_axis
    if vol_chart.legend is not None:
        vol_chart.legend.position = "b"
    ws.add_chart(vol_chart, anchor_cell)


_TEXT_FN_MASK_RE = re.compile(r'TEXT\s*\([^,]+,\s*"([^"]*)"\s*\)', re.IGNORECASE)


def autofit_columns(
    ws,
    skip_rows: set[int] | None = None,
    min_width: int = 12,
    max_width: int = 64,
    preserve_col_a_spacer: bool = True,
) -> None:
    """Auto-fits worksheet column widths (accounting for bold headers, indent, suffixes & dynamic TEXT formulas)."""
    if skip_rows is None:
        skip_rows = {1, 2, 3}
    merged_multi = {
        cell.coordinate
        for rng in ws.merged_cells.ranges
        if rng.min_col != rng.max_col
        for row in ws[rng.coord]
        for cell in row
    }
    for col in ws.columns:
        col_idx = col[0].column
        col_letter = get_column_letter(col_idx)
        if preserve_col_a_spacer and col_idx == 1:
            has_col_a_content = any(c.value not in (None, "") for c in col)
            if not has_col_a_content:
                ws.column_dimensions[col_letter].width = 3
                continue
        best = 0
        for cell in col:
            if cell.row in skip_rows or cell.coordinate in merged_multi or cell.value is None:
                continue
            s = str(cell.value)
            is_bold = bool(cell.font and cell.font.bold)
            indent_pad = int(getattr(cell.alignment, "indent", 0) or 0) * 2 if cell.alignment else 0
            nf = str(cell.number_format or "")
            suffix_pad = 4 if "bps" in nf else (2 if " x" in nf else 0)
            if s.startswith("="):
                if "&" in s and '"' in s:
                    masks = _TEXT_FN_MASK_RE.findall(s)
                    masked_s = _TEXT_FN_MASK_RE.sub("TEXT_PLACEHOLDER", s)
                    lits = _QUOTED_STR_RE.findall(masked_s)
                    lit_len = sum(max(0, len(tok) - 2) for tok in lits)
                    mask_len = sum(max(5, len(m)) + 1 for m in masks)
                    est = lit_len + mask_len + indent_pad
                    char_w = int(round(est * (1.15 if is_bold else 1.06)))
                    best = max(best, max(13, char_w))
                else:
                    best = max(best, 13 + suffix_pad)
            else:
                char_w = int(round((len(s) + indent_pad + suffix_pad) * (1.18 if is_bold else 1.02)))
                best = max(best, char_w)
        ws.column_dimensions[col_letter].width = min(max(best + 4, min_width), max_width)


def reset_workbook_views(wb: openpyxl.Workbook, zoom_scale: int = 100) -> None:
    """MD delivery hygiene: opens on Sheet 0 (ToC), ungroups tabs, resets cursor to A1, sets 100% zoom."""
    wb.active = 0
    for idx, ws in enumerate(wb.worksheets):
        if not ws.views.sheetView:
            continue
        sv = ws.views.sheetView[0]
        sv.tabSelected = idx == 0
        sv.zoomScale = zoom_scale
        sv.topLeftCell = "A1"
        if not ws.freeze_panes:
            sv.selection = [Selection(activeCell="A1", sqref="A1")]


def finalize_biws_workbook(
    wb: openpyxl.Workbook,
    build_toc: bool = True,
    print_mode: bool = False,
) -> None:
    """Runs final BIWS Color_Code, builds/refreshes the front ToC tab, and resets views for MD sign-off."""
    apply_color_code(wb, print_mode=print_mode)
    if build_toc:
        insert_toc(wb)
    reset_workbook_views(wb, zoom_scale=100)


def audit_biws_model(
    wb: openpyxl.Workbook,
    check_colors: bool = False,
    wb_values: openpyxl.Workbook | None = None,
) -> list[str]:
    """Runs MD-level institutional IB & FIG hygiene checks across an openpyxl Workbook.

    Flags:
    1. Missing B2 title on any visible tab.
    2. Formula evaluation errors (#REF!, #DIV/0!, #VALUE!, #NAME?, #N/A, #NUM!, #ERROR!) and
       non-universal functions (LET, LAMBDA, XLOOKUP, TABLE) that break cross-version round-trips.
    3. Buried magic numbers inside formulas and hardcoded blue values inside projected ('E'/'P') columns.
    4. Dead cross-sheet links referencing non-existent tabs or empty cells (catching off-by-one shifts).
    5. Forward cross-sheet period-header mismatches (e.g. a 2026E cell linking forward to a 2027E column).
    6. Optional BIWS cell-provenance color-code verification (check_colors=True, tolerating +/-1 RGB
       channel quantization from Google Sheets .xlsx exports).
    """
    allowed_literals = {
        "0", "1", "0.25", "0.5", "0.01", "2", "3", "4", "5", "6", "7", "8", "9",
        "10", "12", "100", "360", "365", "1000", "10000",
    }
    findings: list[str] = []

    visible_map = {ws.title: ws for ws in wb.worksheets if ws.sheet_state == "visible"}
    cell_period_year: dict[tuple[str, int, int], int] = {}

    for title, ws in visible_map.items():
        active_years: dict[int, int] = {}
        for row in ws.iter_rows():
            header_years: dict[int, int] = {}
            header_count = 0
            for c in row:
                if c.value not in (None, "") and _classify_bg(c) == "other":
                    header_count += 1
                    sval = str(c.value).strip() if not str(c.value).startswith("=") else ""
                    m_yr = _PERIOD_YEAR_RE.match(sval)
                    if m_yr:
                        header_years[c.column] = int(m_yr.group(1))
            if header_count >= 2:
                active_years = header_years
                continue
            r_idx = row[0].row if row else 0
            for col_i, yr in active_years.items():
                cell_period_year[(title, r_idx, col_i)] = yr

    for ws in wb.worksheets:
        if ws.sheet_state != "visible":
            continue
        if not ws["B2"].value:
            findings.append(f"[{ws.title}!B2] Missing mandatory BIWS B2 sheet title.")
        if ws.title == "ToC":
            continue

        ws_val = wb_values[ws.title] if (wb_values and ws.title in wb_values.sheetnames) else None
        proj_cols: set[int] = set()
        check_proj = "assump" not in ws.title.lower()

        for row in ws.iter_rows():
            if check_proj:
                header_cells = [
                    c for c in row
                    if c.value not in (None, "") and _classify_bg(c) == "other"
                ]
                if len(header_cells) >= 2:
                    proj_cols = {
                        c.column
                        for c in header_cells
                        if isinstance(c.value, str)
                        and re.match(r"^(?:FY)?20\d{2}[EP]$", c.value.strip())
                    }
                    continue
            for cell in row:
                val = cell.value
                if val is None or val == "":
                    continue
                if ws_val is not None:
                    cval = ws_val.cell(cell.row, cell.column).value
                    if isinstance(cval, str) and any(tok in cval for tok in _ERROR_TOKENS):
                        findings.append(
                            f"[{ws.title}!{cell.coordinate}] Evaluated formula error {cval!r} (formula={val!r})."
                        )
                elif isinstance(val, str) and any(tok in val for tok in _ERROR_TOKENS):
                    findings.append(f"[{ws.title}!{cell.coordinate}] Error literal/reference in {val!r}.")

                bg = _classify_bg(cell)
                is_formula = (cell.data_type == "f") or (isinstance(val, str) and val.startswith("="))

                if is_formula:
                    f_str = str(val)
                    unquoted_full = _QUOTED_STR_RE.sub("", f_str[1:] if f_str.startswith("=") else f_str)
                    m_np = _NON_PORTABLE_FUNC_RE.search(unquoted_full)
                    if m_np:
                        findings.append(
                            f"[{ws.title}!{cell.coordinate}] Non-universal function '{m_np.group(0).rstrip('(').strip()}' in {f_str!r}; use portable Excel+Sheets algebra."
                        )

                    src_yr = cell_period_year.get((ws.title, cell.row, cell.column))
                    for m_ref in _CROSS_SHEET_CELL_RE.finditer(unquoted_full):
                        raw_sheet = (m_ref.group(1) or m_ref.group(2)).replace("''", "'")
                        raw_col = m_ref.group(3)
                        raw_row = m_ref.group(4)
                        t_col_let = raw_col.lstrip("$").upper()
                        t_col = column_index_from_string(t_col_let)
                        t_row = int(raw_row.lstrip("$"))
                        t_coord = f"{t_col_let}{t_row}"
                        if raw_sheet not in visible_map:
                            if not is_external_workbook_link(f_str):
                                findings.append(
                                    f"[{ws.title}!{cell.coordinate}] Cross-sheet reference to missing tab '{raw_sheet}!{t_coord}' in {f_str!r}."
                                )
                        else:
                            t_val = visible_map[raw_sheet].cell(t_row, t_col).value
                            if t_val is None or t_val == "":
                                findings.append(
                                    f"[{ws.title}!{cell.coordinate}] Dead cross-sheet link to empty cell '{raw_sheet}!{t_coord}' in {f_str!r}."
                                )
                            elif src_yr is not None and not raw_col.startswith("$"):
                                tgt_yr = cell_period_year.get((raw_sheet, t_row, t_col))
                                if tgt_yr is not None and tgt_yr > src_yr:
                                    findings.append(
                                        f"[{ws.title}!{cell.coordinate}] Cross-sheet period mismatch ({src_yr} column links forward to {tgt_yr} cell '{raw_sheet}!{t_coord}')."
                                    )

                    expr = _SHEET_PREFIX_RE.sub("", unquoted_full)
                    expr = _CELL_REF_RE.sub("", expr)
                    expr = _FUNC_NAME_RE.sub("(", expr)
                    for lit in _NUM_LITERAL_RE.findall(expr):
                        if lit not in allowed_literals:
                            findings.append(
                                f"[{ws.title}!{cell.coordinate}] Buried numeric constant '{lit}' in formula {val!r}; move driver to Assumptions."
                            )

                    if check_colors and bg in ("white", "yellow") and cell.hyperlink is None:
                        fg_hex = _norm_rgb(cell.font.color) if cell.font and cell.font.color else None
                        if is_external_workbook_link(f_str):
                            exp_hex = COLOR_RED_EXTERNAL
                        elif is_pure_cross_sheet_link(f_str):
                            exp_hex = COLOR_GREEN_LINK
                        else:
                            exp_hex = COLOR_BLACK_FORMULA
                        if not _rgb_matches(fg_hex, exp_hex, tol=1):
                            findings.append(
                                f"[{ws.title}!{cell.coordinate}] Provenance color mismatch on {f_str!r}: expected #{exp_hex}, got #{fg_hex or '000000'}."
                            )
                elif isinstance(val, (int, float, date, datetime)) and not isinstance(val, bool):
                    if isinstance(val, (int, float)) and cell.column in proj_cols and bg == "white":
                        findings.append(
                            f"[{ws.title}!{cell.coordinate}] Hardcoded constant {val!r} in projected column; drive from Assumptions or formula."
                        )
                    if check_colors and bg in ("white", "yellow") and cell.hyperlink is None:
                        fg_hex = _norm_rgb(cell.font.color) if cell.font and cell.font.color else None
                        if not _rgb_matches(fg_hex, COLOR_BLUE_INPUT, tol=1):
                            findings.append(
                                f"[{ws.title}!{cell.coordinate}] Hardcoded input {val!r} must be BIWS Blue #{COLOR_BLUE_INPUT}, got #{fg_hex or '000000'}."
                            )
    return findings


def _fix_dual_valax_order_xml(chart_xml_bytes: bytes) -> bytes:
    """Orders <valAx axPos='l'> before <valAx axPos='r'> in dual-axis combo charts.

    Keeps <barChart> before <lineChart> so foreground line series render in front of
    column bars, while preventing LibreOffice from swapping left/right Y-axis titles.
    """
    ns_c = "http://schemas.openxmlformats.org/drawingml/2006/chart"
    ns_a = "http://schemas.openxmlformats.org/drawingml/2006/main"
    ET.register_namespace("", ns_c)
    ET.register_namespace("a", ns_a)
    root = ET.fromstring(chart_xml_bytes)
    plot_area = root.find(f"{{{ns_c}}}chart/{{{ns_c}}}plotArea")
    if plot_area is None:
        return chart_xml_bytes
    children = list(plot_area)
    val_indices = [i for i, el in enumerate(children) if el.tag == f"{{{ns_c}}}valAx"]
    if len(val_indices) == 2:
        ax0, ax1 = children[val_indices[0]], children[val_indices[1]]
        pos0 = ax0.find(f"{{{ns_c}}}axPos")
        pos1 = ax1.find(f"{{{ns_c}}}axPos")
        if (
            pos0 is not None
            and pos1 is not None
            and pos0.attrib.get("val") == "r"
            and pos1.attrib.get("val") == "l"
        ):
            plot_area[val_indices[0]] = ax1
            plot_area[val_indices[1]] = ax0
            return ET.tostring(root, encoding="utf-8", xml_declaration=True)
    return chart_xml_bytes


def recalc_and_cache_values(xlsx_path: str | Path, timeout: int = 45) -> None:
    """Evaluates formulas via headless LibreOffice and injects cached <v> values into openpyxl XML.

    Preserves 100% of openpyxl's styles.xml, byte-exact BIWS_FORMATS strings, charts,
    and showGridLines=False settings (which direct LibreOffice --convert-to xlsx overwrites).
    """
    xlsx_path = Path(xlsx_path).resolve()
    with tempfile.TemporaryDirectory(prefix="biws_lo_") as tmpdir:
        tmp = Path(tmpdir)
        lo_profile = tmp / "profile"
        out_dir = tmp / "out"
        out_dir.mkdir()
        subprocess.run(
            [
                "libreoffice",
                f"-env:UserInstallation=file://{lo_profile}",
                "--headless", "--nologo", "--nolockcheck", "--norestore",
                "--calc", "--convert-to", "xlsx",
                "--outdir", str(out_dir),
                str(xlsx_path),
            ],
            env={**os.environ, "HOME": "/tmp", "TMPDIR": "/tmp"},
            timeout=timeout,
            check=True,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
        )
        wb_val = openpyxl.load_workbook(out_dir / xlsx_path.name, data_only=True)
        cached: dict[str, dict[str, object]] = {}
        for ws in wb_val.worksheets:
            cached[ws.title] = {
                c.coordinate: c.value
                for row in ws.iter_rows()
                for c in row
                if c.value is not None
            }

    ns_main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    ns_rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("", ns_main)
    ET.register_namespace("r", ns_rel)

    with zipfile.ZipFile(xlsx_path, "r") as zin:
        wb_xml = ET.fromstring(zin.read("xl/workbook.xml"))
        rels_xml = ET.fromstring(zin.read("xl/_rels/workbook.xml.rels"))
        rid_to_target = {
            rel.attrib["Id"]: "xl/" + rel.attrib["Target"].lstrip("/")
            for rel in rels_xml
        }
        sheet_xml_to_title = {
            rid_to_target[sh.attrib[f"{{{ns_rel}}}id"]].replace("xl/xl/", "xl/"): sh.attrib["name"]
            for sh in wb_xml.findall(f".//{{{ns_main}}}sheet")
        }

        patched: dict[str, bytes] = {}
        for item in zin.infolist():
            raw = zin.read(item.filename)
            if item.filename in sheet_xml_to_title:
                s_map = cached.get(sheet_xml_to_title[item.filename], {})
                root = ET.fromstring(raw)
                for c_el in root.findall(f".//{{{ns_main}}}c"):
                    if c_el.find(f"{{{ns_main}}}f") is None:
                        continue
                    coord = c_el.attrib.get("r", "")
                    if coord not in s_map:
                        continue
                    val = s_map[coord]
                    v_el = c_el.find(f"{{{ns_main}}}v")
                    if v_el is None:
                        v_el = ET.SubElement(c_el, f"{{{ns_main}}}v")
                    if isinstance(val, bool):
                        c_el.attrib["t"] = "b"
                        v_el.text = "1" if val else "0"
                    elif isinstance(val, (int, float)):
                        c_el.attrib.pop("t", None)
                        v_el.text = str(val)
                    else:
                        s_val = str(val)
                        c_el.attrib["t"] = "e" if (s_val.startswith("#") or s_val.startswith("Err:")) else "str"
                        v_el.text = s_val
                patched[item.filename] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            elif item.filename.startswith("xl/charts/chart") and item.filename.endswith(".xml"):
                patched[item.filename] = _fix_dual_valax_order_xml(raw)
            else:
                patched[item.filename] = raw

    tmp_zip = xlsx_path.with_suffix(".patched.xlsx")
    with zipfile.ZipFile(tmp_zip, "w", zipfile.ZIP_DEFLATED) as zout:
        for fn, data in patched.items():
            zout.writestr(fn, data)
    shutil.move(tmp_zip, xlsx_path)


def render_visual_qa_previews(
    input_path: str | Path,
    out_dir: str | Path,
    scale: float = 2.0,
    max_pages: int = 20,
    timeout: int = 45,
) -> dict[str, object]:
    """Renders an .xlsx workbook or exported Google Sheets .pdf into per-page PNGs + a contact sheet.

    Enables closed-loop visual MD red-pen inspection for clipped labels, short #002060 banners,
    interior '$' clutter, stray chart staging blocks, and dual-axis combo chart layering.
    """
    src = Path(input_path).resolve()
    out = Path(out_dir).resolve()
    out.mkdir(parents=True, exist_ok=True)

    if src.suffix.lower() == ".pdf":
        pdf_path = src
    else:
        with tempfile.TemporaryDirectory(prefix="biws_pdf_") as lo_profile:
            subprocess.run(
                [
                    "libreoffice",
                    f"-env:UserInstallation=file://{lo_profile}",
                    "--headless", "--nologo", "--nolockcheck", "--norestore",
                    "--calc", "--convert-to", "pdf",
                    "--outdir", str(out),
                    str(src),
                ],
                env={**os.environ, "HOME": "/tmp", "TMPDIR": "/tmp"},
                timeout=timeout,
                check=True,
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
            )
        pdf_path = out / f"{src.stem}.pdf"

    page_paths: list[Path] = []
    contact_sheet_path: Path | None = None

    try:
        import pypdfium2 as pdfium
        from PIL import Image

        doc = pdfium.PdfDocument(str(pdf_path))
        tiles = []
        try:
            n_pages = min(len(doc), max_pages)
            cols = 2 if n_pages <= 4 else 3
            tw = 900 if cols == 2 else 720
            for i in range(n_pages):
                im = doc[i].render(scale=scale).to_pil().convert("RGB")
                img_p = out / f"{src.stem}_page_{i + 1}.png"
                im.save(str(img_p))
                page_paths.append(img_p)
                tiles.append(im.resize((tw, max(1, int(round(im.height * tw / max(1, im.width)))))))
        finally:
            doc.close()

        if tiles:
            th = max(t.height for t in tiles)
            rows = (len(tiles) + cols - 1) // cols
            sheet = Image.new("RGB", (cols * (tw + 10) + 10, rows * (th + 10) + 10), (64, 64, 64))
            for idx, t in enumerate(tiles):
                sheet.paste(t, (10 + (idx % cols) * (tw + 10), 10 + (idx // cols) * (th + 10)))
            contact_sheet_path = out / f"{src.stem}_contact_sheet.png"
            sheet.save(str(contact_sheet_path))
    except ImportError:
        prefix = out / f"{src.stem}_page"
        subprocess.run(
            ["pdftoppm", "-png", "-r", "150", str(pdf_path), str(prefix)],
            check=True,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
        )
        page_paths = sorted(out.glob(f"{src.stem}_page*.png"))

    return {
        "pdf_path": pdf_path,
        "page_paths": page_paths,
        "contact_sheet_path": contact_sheet_path,
    }


def _cli() -> None:
    parser = argparse.ArgumentParser(
        description="Apply strict BIWS formatting, ToC, non-destructive caching, MD audit, and visual PDF/PNG QA rendering."
    )
    parser.add_argument("xlsx_path", help="Path to the .xlsx workbook (or exported .pdf when used with --render-qa).")
    parser.add_argument("--no-toc", action="store_true", help="Skip creating/updating the front ToC tab.")
    parser.add_argument("--print-mode", action="store_true", help="Apply Print_Format (all black fonts, no gridlines).")
    parser.add_argument("--recalc", action="store_true", help="Cache formula values via headless LibreOffice without overwriting openpyxl styles.")
    parser.add_argument("--audit", action="store_true", help="Run MD-level IB hygiene audit and fail on violations.")
    parser.add_argument("--audit-only", action="store_true", help="Audit an existing .xlsx (such as a Google Sheets export) without modifying it.")
    parser.add_argument("--check-colors", action="store_true", help="Verify cell-provenance font colors (#0000FF/#00B050/#000000/#FF0000) during audit.")
    parser.add_argument("--render-qa", metavar="OUT_DIR", help="Render PDF, per-page PNGs, and a contact-sheet PNG into OUT_DIR for visual MD review.")
    args = parser.parse_args()

    target = Path(args.xlsx_path)
    if target.suffix.lower() == ".pdf":
        if not args.render_qa:
            parser.error("PDF input requires --render-qa OUT_DIR.")
        res = render_visual_qa_previews(target, args.render_qa)
        print(f"Rendered {len(res['page_paths'])} visual QA pages -> {args.render_qa} (contact_sheet={res['contact_sheet_path']})")
        return

    wb = openpyxl.load_workbook(args.xlsx_path, data_only=False)
    if args.audit_only:
        wb_v = openpyxl.load_workbook(args.xlsx_path, data_only=True)
        issues = audit_biws_model(wb, check_colors=args.check_colors, wb_values=wb_v)
        if issues:
            for item in issues:
                print(f"MD AUDIT ISSUE: {item}")
            raise SystemExit(1)
        print(f"Passed read-only BIWS MD audit on {args.xlsx_path} (0 issues).")
        if args.render_qa:
            res = render_visual_qa_previews(target, args.render_qa)
            print(f"Rendered {len(res['page_paths'])} visual QA pages -> {args.render_qa} (contact_sheet={res['contact_sheet_path']})")
        return

    finalize_biws_workbook(wb, build_toc=not args.no_toc, print_mode=args.print_mode)
    if args.audit:
        issues = audit_biws_model(wb, check_colors=args.check_colors)
        if issues:
            for item in issues:
                print(f"MD AUDIT ISSUE: {item}")
            raise SystemExit(1)
    wb.save(args.xlsx_path)
    if args.recalc:
        recalc_and_cache_values(args.xlsx_path)
    if args.render_qa:
        res = render_visual_qa_previews(target, args.render_qa)
        print(f"Rendered {len(res['page_paths'])} visual QA pages -> {args.render_qa} (contact_sheet={res['contact_sheet_path']})")
    print(f"Finalized BIWS formatting on {args.xlsx_path} (toc={not args.no_toc}, print_mode={args.print_mode}, recalc={args.recalc})")


if __name__ == "__main__":
    _cli()
