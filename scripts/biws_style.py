"""Strict Breaking Into Wall Street (BIWS) openpyxl styling & post-processing module.

Implements the exact formatting conventions, RGB palette, 4-part custom number formats,
cell provenance color-coding, Table of Contents generator, portable CAGR/error formulas,
and dual-axis Price-Volume chart specifications from BIWS-Macros.xlam alongside standard
investment banking multi-tab workbook conventions.
"""

from __future__ import annotations

import argparse
from datetime import date, datetime
import re
import openpyxl
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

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
_EXTERNAL_LINK_RE = re.compile(r"^=.*(?:\.xls[a-zA-Z]*\]|\[.+\]).*!.*", re.IGNORECASE)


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
    # Strip quoted sheet name before checking raw BIWS operator tokens
    bang_idx = expr.rfind("!")
    sheet_part = expr[1:bang_idx]
    ref_part = expr[bang_idx + 1 :]
    if sheet_part.startswith("'") and sheet_part.endswith("'"):
        check_str = ref_part
    else:
        check_str = expr[1:]
    return not any(op in check_str for op in _BIWS_DISALLOWED_OPERATORS)


def _copy_font_with_color(cell, hex_color: str) -> Font:
    """Preserves existing cell font family, size, bold, italic, and underline while updating color."""
    f = cell.font
    if f is None:
        return Font(name=FONT_FAMILY, size=11, color=hex_color)
    return Font(
        name=f.name or FONT_FAMILY,
        size=f.size or 11,
        bold=f.bold,
        italic=f.italic,
        underline=f.underline,
        strike=f.strike,
        vertAlign=f.vertAlign,
        color=hex_color,
    )


def _is_numeric_constant(val) -> bool:
    """True for int/float values (excluding booleans and dates)."""
    if isinstance(val, bool) or isinstance(val, (datetime, date)):
        return False
    return isinstance(val, (int, float))


def apply_color_code(wb_or_ws, print_mode: bool = False) -> None:
    """Applies BIWS Color_Code (Ctrl+Shift+C) or Print_Format (Ctrl+Shift+P) across sheets.

    - Leaves blank cells, 'ToC' hyperlink cells, and colored headers (non-white/non-yellow) untouched.
    - Numeric constants on white or #FFFF99 yellow backgrounds -> Blue (#0000FF).
    - Non-numeric constants (text/dropdowns/dates) -> Black (#000000) on white, Blue (#0000FF) on #FFFF99 yellow.
    - Formulas on #FFFF99 yellow backgrounds -> Black (#000000).
    - Formulas on white backgrounds -> Red (#FF0000) for external file links,
      Green (#00B050) for pure single-cell cross-sheet links, Black (#000000) otherwise.
    - When print_mode=True, forces all eligible cell fonts to Black (#000000) and hides gridlines.
    """
    sheets = wb_or_ws.worksheets if isinstance(wb_or_ws, openpyxl.Workbook) else [wb_or_ws]
    for ws in sheets:
        if ws.title == "ToC":
            if print_mode and ws.views.sheetView:
                ws.views.sheetView[0].showGridLines = False
            continue
        if print_mode and ws.views.sheetView:
            ws.views.sheetView[0].showGridLines = False

        for row in ws.iter_rows():
            for cell in row:
                val = cell.value
                if val is None or val == "" or cell.hyperlink is not None:
                    continue

                bg = _classify_bg(cell)
                if bg == "other":
                    continue

                if print_mode:
                    cell.font = _copy_font_with_color(cell, COLOR_BLACK_FORMULA)
                    continue

                if isinstance(val, str) and val.startswith("="):
                    if bg == "yellow":
                        target_color = COLOR_BLACK_FORMULA
                    elif is_external_workbook_link(val):
                        target_color = COLOR_RED_EXTERNAL
                    elif is_pure_cross_sheet_link(val):
                        target_color = COLOR_GREEN_LINK
                    else:
                        target_color = COLOR_BLACK_FORMULA
                elif _is_numeric_constant(val):
                    target_color = COLOR_BLUE_INPUT
                else:
                    target_color = COLOR_BLUE_INPUT if bg == "yellow" else COLOR_BLACK_FORMULA

                cell.font = _copy_font_with_color(cell, target_color)


def style_input_box(
    cell,
    fmt: str | None = None,
    align: str = "center",
    bold: bool = False,
) -> None:
    """Applies exact BIWS Input_Box (Ctrl+Shift+I) styling to an assumption or driver cell.

    Uses #FFFF99 solid fill, thin #B2B2B2 borders, blue font for constants (black for formulas),
    and horizontal center alignment by default (pass align='right' inside projection tables).
    """
    thin_grey = Side(style="thin", color=BORDER_INPUT_GREY)
    cell.fill = PatternFill(start_color=FILL_INPUT_YELLOW, end_color=FILL_INPUT_YELLOW, fill_type="solid")
    cell.border = Border(left=thin_grey, right=thin_grey, top=thin_grey, bottom=thin_grey)
    cell.alignment = Alignment(horizontal=align, vertical="center")
    is_formula = isinstance(cell.value, str) and cell.value.startswith("=")
    color = COLOR_BLACK_FORMULA if is_formula else COLOR_BLUE_INPUT
    cell.font = Font(name=FONT_FAMILY, size=11, bold=bold, color=color)
    if fmt:
        cell.number_format = BIWS_FORMATS.get(fmt, fmt)


def set_number_format(cell, fmt_key: str) -> None:
    """Applies a named BIWS format key (e.g. 'currency_int', 'percent', 'multiple') or raw code."""
    cell.number_format = BIWS_FORMATS.get(fmt_key, fmt_key)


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


def style_total_row(
    ws,
    row: int,
    start_col: int,
    end_col: int,
    fmt: str | None = "currency_int",
    double_bottom: bool = True,
) -> None:
    """Styles an IB subtotal (thin top/bottom) or final total row (thin top, double bottom)."""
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
        if col_idx > start_col and fmt:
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

    autofit_columns(toc_ws, skip_rows={2}, min_width=8, max_width=48, preserve_col_a_spacer=True)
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
    """Adds a dual-axis Share Price (line) & Volume (zero-gap column) chart per BIWS Price_Volume."""
    line_chart = LineChart()
    line_chart.title = title
    line_chart.width = 21.1   # ~598.5 pt
    line_chart.height = 12.7  # ~359.1 pt
    line_chart.y_axis.title = "Share Price"
    line_chart.y_axis.number_format = "$#,##0.00"
    line_chart.y_axis.majorGridlines = None

    price_ref = Reference(ws, min_col=price_col, min_row=header_row, max_row=end_row)
    cats_ref = Reference(ws, min_col=date_col, min_row=header_row + 1, max_row=end_row)
    line_chart.add_data(price_ref, titles_from_data=True)
    line_chart.set_categories(cats_ref)

    vol_chart = BarChart()
    vol_chart.type = "col"
    vol_chart.gapWidth = 0
    vol_chart.y_axis.axId = 200
    vol_chart.y_axis.title = "Volume of Shares Traded (Millions)"
    vol_chart.y_axis.number_format = r"0,, \M"
    vol_chart.y_axis.crosses = "max"
    vol_chart.y_axis.majorGridlines = None

    vol_ref = Reference(ws, min_col=volume_col, min_row=header_row, max_row=end_row)
    vol_chart.add_data(vol_ref, titles_from_data=True)

    line_chart += vol_chart
    ws.add_chart(line_chart, anchor_cell)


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


def finalize_biws_workbook(
    wb: openpyxl.Workbook,
    build_toc: bool = True,
    print_mode: bool = False,
) -> None:
    """Runs final BIWS Color_Code across all tabs and generates/refreshes the front ToC tab."""
    apply_color_code(wb, print_mode=print_mode)
    if build_toc:
        insert_toc(wb)


def _cli() -> None:
    parser = argparse.ArgumentParser(description="Apply strict BIWS formatting and ToC to an .xlsx workbook.")
    parser.add_argument("xlsx_path", help="Path to the .xlsx file to post-process in place.")
    parser.add_argument("--no-toc", action="store_true", help="Skip creating/updating the front ToC tab.")
    parser.add_argument("--print-mode", action="store_true", help="Apply Print_Format (all black fonts, no gridlines).")
    args = parser.parse_args()

    wb = openpyxl.load_workbook(args.xlsx_path)
    finalize_biws_workbook(wb, build_toc=not args.no_toc, print_mode=args.print_mode)
    wb.save(args.xlsx_path)
    print(f"Finalized BIWS formatting on {args.xlsx_path} (toc={not args.no_toc}, print_mode={args.print_mode})")


if __name__ == "__main__":
    _cli()
