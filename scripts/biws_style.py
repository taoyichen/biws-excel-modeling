"""Strict Breaking Into Wall Street (BIWS) openpyxl styling, auditing & post-processing module.

Implements the exact formatting conventions, RGB palette, 4-part custom number formats,
cell provenance color-coding, Table of Contents generator, portable CAGR/error formulas,
dual-axis Price-Volume & institutional IB charts, MD workbook hygiene (A1 cursor reset,
100% zoom, ToC active tab), non-destructive LibreOffice formula value caching, and
MD-level formula/hardcode auditing.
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
from openpyxl.utils import get_column_letter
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

BORDER_INPUT_GREY = "B2B2B2"     # RGB(178, 178, 178) - exact BIWS Input_Box thin grey border
BORDER_BLACK = "000000"          # RGB(0, 0, 0) - table header & total underlines
COLOR_HYPERLINK = "0563C1"       # Standard Office hyperlink blue

FONT_FAMILY = "Calibri"

# Exact 6 BIWS Number_Format_Cycle strings (byte-identical to BIWS-Macros.xlam) plus IB companions
BIWS_FORMATS: dict[str, str] = {
    "currency_int": '_([$$-409]* #,##0_);_([$$-409]* (#,##0);_([$$-409]* "-"_);_(@_)',
    "accounting_int": '_(* #,##0_);_(* (#,##0);_(* "-"_);_(@_)',
    "currency_dec": '_([$$-409]* #,##0.00_);_([$$-409]* (#,##0.00);_([$$-409]* "-"??_);_(@_)',
    "percent": '_(0.0%_);(0.0%);_("\u2013"_);_(@_)',
    "integer": '#,##0_);(#,##0);-_);@_)',
    "multiple": '_(0.0 x_);(0.0 x);_("\u2013"_);_(@_)',
    # Additional IB modeling companion formats
    "percent_int": '_(0%_);(0%);_("\u2013"_);_(@_)',
    "bps": '#,##0" bps";(#,##0" bps");"-"',
    "date": "yyyy-mm-dd",
    "month_year": "mmm-yy",
    "year": "0",
}

# Operators excluded by BIWS Color_Code when testing whether a cross-sheet "!" formula is a pure link
_BIWS_DISALLOWED_OPERATORS = ("*", "+", "-", "/", "%", "^", ">=", "<=", "<>", ">", "<", "&")

# Strict single-cell cross-sheet passthrough pattern: =Sheet1!A1 or ='Income Statement'!$B$12
_PURE_SHEET_LINK_RE = re.compile(
    r"^=(?:'(?:[^']|'')+'|[A-Za-z0-9_.\-]+)!\$?[A-Za-z]{1,3}\$?[1-9][0-9]*$"
)

# External workbook reference pattern matching BIWS "*.xls*]*!*" or bracketed [Workbook]Sheet!Cell
_EXTERNAL_LINK_RE = re.compile(r"^=.*(?:\bIMPORTRANGE\s*\(|\bGOOGLEFINANCE\s*\(|\.xls[a-zA-Z]*\].*!|\[.+\].*!)", re.IGNORECASE)

# Regex helpers for MD formula hygiene auditing
_QUOTED_STR_RE = re.compile(r'"(?:""|[^"])*"')
_SHEET_PREFIX_RE = re.compile(r"(?:'(?:[^']|'')+'|[A-Za-z0-9_.\-]+)!")
_CELL_REF_RE = re.compile(r"\$?[A-Za-z]{1,3}\$?[1-9][0-9]*")
_FUNC_NAME_RE = re.compile(r"\b(?:_xlfn\.)?[A-Za-z_][A-Za-z0-9_.]*\s*\(")
_NUM_LITERAL_RE = re.compile(r"(?<![A-Za-z0-9_.])(?:\d+\.\d+|\d+)(?![A-Za-z0-9_])")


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
    if fg == FILL_INPUT_YELLOW:
        return "yellow"
    return "other"


def is_external_workbook_link(formula: str) -> bool:
    """True when a formula links to an external Excel workbook."""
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
    """Applies a named BIWS number format key (or custom string) and right-aligns numeric cells."""
    cell.number_format = BIWS_FORMATS.get(fmt_key, fmt_key)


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
            c.alignment = Alignment(horizontal="right", vertical="center")
        elif fmt and c.number_format in (None, "", "General"):
            c.number_format = BIWS_FORMATS.get(fmt, fmt)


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
            c.number_format = BIWS_FORMATS.get(fmt, fmt)


def insert_toc(wb: openpyxl.Workbook) -> openpyxl.worksheet.worksheet.Worksheet:
    """Creates or refreshes the front 'ToC' tab matching BIWS Insert_TOC (Ctrl+Shift+Alt+T).

    - Places 'ToC' at index 0, base font Calibri 12pt, gridlines hidden.
    - B2 = 'Table of Contents' (14pt Bold); B4:D4 = ['#', 'Sheet Name', 'Link to Sheet'] (#D9D9D9 fill).
    - Reads each visible sheet's B2 title, creates internal hyperlink #'Sheet'!A1,
      and writes =_xlfn.SHEET(INDIRECT("'"&D5&"'!A1")) so tab reorders update dynamically.
    """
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
    autofit_columns(toc_ws, skip_rows={2}, min_width=8, max_width=80, preserve_col_a_spacer=True)
    return toc_ws


def cagr_formula(
    start_val_cell: str,
    end_val_cell: str,
    start_date_cell: str | None = None,
    end_date_cell: str | None = None,
    periods: int | float | str | None = None,
    wrap_iferror: bool = True,
) -> str:
    """Returns a portable native Excel CAGR formula (avoiding #NAME? from add-in UDFs).

    Uses YEARFRAC(start_date, end_date, 1) (Actual/Actual) when date cells are supplied,
    matching BIWS Custom_Functions.calculateCAGR, or integer period count otherwise.
    """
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


def add_price_volume_chart(
    ws,
    anchor_cell: str,
    date_col: int,
    price_col: int,
    volume_col: int,
    header_row: int,
    end_row: int,
    title: str = "Share Price & Trading Volume",
) -> None:
    """Adds a dual-axis Share Price (left axis, front line) & Volume (right axis, background bars) chart.

    Matches BIWS Price_Volume_Graph while ensuring:
    1. Volume columns (#B4C6E7, gapWidth=0) render behind the Share Price line (#002060).
    2. Primary valAx[0] is Share Price ($) on the left ('l'); secondary valAx[1] is Volume (Millions)
       crossing at X-max on the right ('r'), with bottom category X-axis ('b').
    3. Bottom legend maximizes plot width so 12-month category labels stay on a single line.
    """
    vol_chart = BarChart()
    vol_chart.type = "col"
    vol_chart.title = title
    vol_chart.width = 23.0
    vol_chart.height = 12.7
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

    vol_ref = Reference(ws, min_col=volume_col, min_row=header_row, max_row=end_row)
    cats_ref = Reference(ws, min_col=date_col, min_row=header_row + 1, max_row=end_row)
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

    price_ref = Reference(ws, min_col=price_col, min_row=header_row, max_row=end_row)
    line_chart.add_data(price_ref, titles_from_data=True)
    line_chart.set_categories(cats_ref)
    if line_chart.series:
        line_chart.series[0].graphicalProperties.line.solidFill = CHART_NAVY
        line_chart.series[0].graphicalProperties.line.width = 28575

    vol_chart += line_chart
    # Force primary valAx[0] = Share Price (left) and secondary valAx[1] = Volume (right) while keeping barChart behind lineChart
    vol_chart.plot_area.catAx = line_chart.x_axis
    vol_chart.plot_area.valAx = line_chart.y_axis
    vol_chart.plot_area.valAx = vol_chart.y_axis
    if vol_chart.legend is not None:
        vol_chart.legend.position = "b"
    ws.add_chart(vol_chart, anchor_cell)


def autofit_columns(
    ws,
    skip_rows: set[int] | None = None,
    min_width: int = 11,
    max_width: int = 42,
    preserve_col_a_spacer: bool = True,
) -> None:
    """Auto-fits worksheet column widths while ignoring B2/B3 titles and multi-column merges."""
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
            if s.startswith("="):
                best = max(best, 12)
            else:
                best = max(best, len(s))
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


def audit_biws_model(wb: openpyxl.Workbook) -> list[str]:
    """Runs MD-level institutional IB hygiene checks across a workbook.

    Flags:
    1. Missing B2 title on any visible tab.
    2. Buried magic numbers inside formulas (e.g. =IS!F6*0.11 instead of linking Assumptions).
       Allows standard structural constants (0, 1, 0.5, 2..12, 100, 360, 365, and 0.01 check tolerances).
    3. Hardcoded blue numeric inputs inside projected columns (headers ending in 'E' or 'P') on
       financial statement or returns tabs (excludes yellow #FFFF99 sensitivity headers/drivers).
    """
    allowed_literals = {"0", "1", "0.5", "0.01", "2", "3", "4", "5", "6", "7", "8", "9", "10", "12", "100", "360", "365"}
    findings: list[str] = []

    for ws in wb.worksheets:
        if ws.sheet_state != "visible":
            continue
        if not ws["B2"].value:
            findings.append(f"[{ws.title}!B2] Missing mandatory BIWS B2 sheet title.")
        if ws.title == "ToC":
            continue

        # Dynamically scope projection columns per stacked table header row (headers like '2026E', 'FY27P')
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
                bg = _classify_bg(cell)
                is_formula = (cell.data_type == "f") or (isinstance(val, str) and val.startswith("="))

                if is_formula:
                    expr = _QUOTED_STR_RE.sub("", str(val)[1:])
                    expr = _SHEET_PREFIX_RE.sub("", expr)
                    expr = _CELL_REF_RE.sub("", expr)
                    expr = _FUNC_NAME_RE.sub("(", expr)
                    for lit in _NUM_LITERAL_RE.findall(expr):
                        if lit not in allowed_literals:
                            findings.append(
                                f"[{ws.title}!{cell.coordinate}] Buried numeric constant '{lit}' in formula {val!r}; move driver to Assumptions."
                            )
                elif (
                    isinstance(val, (int, float))
                    and not isinstance(val, bool)
                    and cell.column in proj_cols
                    and bg == "white"
                ):
                    findings.append(
                        f"[{ws.title}!{cell.coordinate}] Hardcoded constant {val!r} in projected column; drive from Assumptions or formula."
                    )
    return findings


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
            else:
                patched[item.filename] = raw

    tmp_zip = xlsx_path.with_suffix(".patched.xlsx")
    with zipfile.ZipFile(tmp_zip, "w", zipfile.ZIP_DEFLATED) as zout:
        for fn, data in patched.items():
            zout.writestr(fn, data)
    shutil.move(tmp_zip, xlsx_path)


def _cli() -> None:
    parser = argparse.ArgumentParser(description="Apply strict BIWS formatting, ToC, caching, and MD audit to an .xlsx workbook.")
    parser.add_argument("xlsx_path", help="Path to the .xlsx file to post-process in place.")
    parser.add_argument("--no-toc", action="store_true", help="Skip creating/updating the front ToC tab.")
    parser.add_argument("--print-mode", action="store_true", help="Apply Print_Format (all black fonts, no gridlines).")
    parser.add_argument("--recalc", action="store_true", help="Cache formula values via headless LibreOffice without overwriting openpyxl styles.")
    parser.add_argument("--audit", action="store_true", help="Run MD-level IB hygiene audit and fail on violations.")
    args = parser.parse_args()

    wb = openpyxl.load_workbook(args.xlsx_path)
    finalize_biws_workbook(wb, build_toc=not args.no_toc, print_mode=args.print_mode)
    if args.audit:
        issues = audit_biws_model(wb)
        if issues:
            for item in issues:
                print(f"MD AUDIT ISSUE: {item}")
            raise SystemExit(1)
    wb.save(args.xlsx_path)
    if args.recalc:
        recalc_and_cache_values(args.xlsx_path)
    print(f"Finalized BIWS formatting on {args.xlsx_path} (toc={not args.no_toc}, print_mode={args.print_mode}, recalc={args.recalc})")


if __name__ == "__main__":
    _cli()
