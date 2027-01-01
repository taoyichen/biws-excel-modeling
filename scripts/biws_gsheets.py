"""Strict Breaking Into Wall Street (BIWS) Google Sheets API v4 styling, auditing & cross-compilation engine.

Brings 100% BIWS formatting, provenance color-coding, 4-part accounting number formats
(including 2-decimal FIG/Bank NIM, CET1, P/TBV, and basis-point formats), #gid Table of Contents
generation, institutional IB column & dual-axis combo charts, Managing Director (MD) hygiene
auditing, and full grid + embedded chart .xlsx -> Google Sheets cross-compilation.
"""

from __future__ import annotations

import argparse
from datetime import date, datetime
import json
import math
from pathlib import Path
import re
from typing import Any

# Exact BIWS RGB hex codes shared with biws_style.py
COLOR_BLUE_INPUT = "0000FF"      # Hardcoded numeric constants & yellow-box text switches
COLOR_BLACK_FORMULA = "000000"   # Same-sheet formulas, cross-sheet calculations, labels
COLOR_GREEN_LINK = "00B050"      # Pure single-cell cross-sheet links (=Assumptions!C5)
COLOR_RED_EXTERNAL = "FF0000"    # External links (=IMPORTRANGE(...), =GOOGLEFINANCE(...))

FILL_WHITE = "FFFFFF"
FILL_INPUT_YELLOW = "FFFF99"     # Exact BIWS Input_Box fill RGB(255, 255, 153)
FILL_HEADER_GREY = "D9D9D9"      # Schedule & ToC table header fill RGB(217, 217, 217)
FILL_BANNER_NAVY = "002060"      # IB dark navy section banner fill RGB(0, 32, 96)

CHART_NAVY = "002060"
CHART_SLATE = "8EA9DB"
CHART_VOLUME_FILL = "B4C6E7"
CHART_ACCENT_BURGUNDY = "C00000"

BORDER_INPUT_GREY = "B2B2B2"     # Thin 4-sided input box border RGB(178, 178, 178)
BORDER_BLACK = "000000"
COLOR_HYPERLINK = "0563C1"

FONT_FAMILY = "Calibri"

# Google Sheets 4-part BIWS custom number formats (strips Excel-only [$$-409] LCID tags and quotes " x")
GSHEETS_BIWS_FORMATS: dict[str, tuple[str, str]] = {
    "currency_int": ("NUMBER", '_("$"* #,##0_);_("$"* (#,##0);_("$"* "-"_);_(@_)'),
    "accounting_int": ("NUMBER", '_(* #,##0_);_(* (#,##0);_(* "-"_);_(@_)'),
    "currency_dec1": ("NUMBER", '_("$"* #,##0.0_);_("$"* (#,##0.0);_("$"* "-"_);_(@_)'),
    "accounting_dec1": ("NUMBER", '_(* #,##0.0_);_(* (#,##0.0);_(* "-"_);_(@_)'),
    "currency_dec": ("NUMBER", '_("$"* #,##0.00_);_("$"* (#,##0.00);_("$"* "-"??_);_(@_)'),
    "accounting_dec": ("NUMBER", '_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)'),
    "percent": ("NUMBER", '_(0.0%_);(0.0%);_("\u2013"_);_(@_)'),
    "percent_dec2": ("NUMBER", '_(0.00%_);(0.00%);_("\u2013"_);_(@_)'),
    "integer": ("NUMBER", '#,##0_);(#,##0);-_);@_)'),
    "multiple": ("NUMBER", '_(0.0" x"_);(0.0" x");_("\u2013"_);_(@_)'),
    "multiple_dec2": ("NUMBER", '_(0.00" x"_);(0.00" x");_("\u2013"_);_(@_)'),
    "percent_int": ("NUMBER", '_(0%_);(0%);_("\u2013"_);_(@_)'),
    "bps": ("NUMBER", '_(#,##0" bps"_);(#,##0" bps");_("\u2013"_);_(@_)'),
    "bps_dec1": ("NUMBER", '_(#,##0.0" bps"_);(#,##0.0" bps");_("\u2013"_);_(@_)'),
    "date": ("DATE", "yyyy-mm-dd"),
    "month_year": ("DATE", "mmm-yy"),
    "year": ("NUMBER", "0"),
}

_BIWS_DISALLOWED_OPERATORS = ("*", "+", "-", "/", "%", "^", ">=", "<=", "<>", ">", "<", "&")

_PURE_SHEET_LINK_RE = re.compile(
    r"^=(?:'(?:[^']|'')+'|[A-Za-z_][A-Za-z0-9_.]*)!\$?[A-Za-z]{1,3}\$?[1-9][0-9]*$"
)

_GSHEETS_EXTERNAL_RE = re.compile(
    r"^=.*(?:\bIMPORTRANGE\s*\(|\bGOOGLEFINANCE\s*\(|\.xls[a-zA-Z]*\]|\[.+\].*!)",
    re.IGNORECASE,
)

_QUOTED_STR_RE = re.compile(r'"(?:""|[^"])*"')
_SHEET_PREFIX_RE = re.compile(r"(?:'(?:[^']|'')+'|(?<![A-Za-z0-9_$'])[A-Za-z_][A-Za-z0-9_.]*)!")
_CELL_REF_RE = re.compile(r"\$?[A-Za-z]{1,3}\$?[1-9][0-9]*")
_FUNC_NAME_RE = re.compile(r"\b(?:_xlfn\.)?[A-Za-z_][A-Za-z0-9_.]*\s*\(")
_NUM_LITERAL_RE = re.compile(r"(?<![A-Za-z0-9_.])(?:\d+\.\d+|\d+)(?![A-Za-z0-9_])")
_XLFN_SHEET_TOC_RE = re.compile(r"^=_xlfn\.SHEET\(INDIRECT\(.*\)\)$", re.IGNORECASE)
_NON_PORTABLE_FUNC_RE = re.compile(r"\b(?:LET|LAMBDA|MAKEARRAY|MAP|REDUCE|SCAN|BYROW|BYCOL|XLOOKUP|XMATCH|TABLE)\s*\(", re.IGNORECASE)
_CROSS_SHEET_CELL_RE = re.compile(
    r"(?:'((?:[^']|'')+)'|(?<![A-Za-z0-9_$'])([A-Za-z_][A-Za-z0-9_.]*))!(\$?[A-Za-z]{1,3})(\$?[1-9][0-9]*)(?!\s*:)"
)
_CHART_REF_RE = re.compile(
    r"^(?:'((?:[^']|'')+)'|([A-Za-z_][A-Za-z0-9_.]*))!\$([A-Za-z]{1,3})\$(\d+)(?::\$([A-Za-z]{1,3})\$(\d+))?$"
)
_PERIOD_YEAR_RE = re.compile(r"^(?:FY)?(20\d{2})\s*(?:[AEP]|/\s*(?:PF|Close))?$", re.IGNORECASE)
_ERROR_TOKENS = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#ERROR!")


def hex_to_gsheets_rgb(rgb_hex: str) -> dict[str, float]:
    """Converts a 6-char hex string ('00B050') to a Google Sheets API v4 Color dict (0.0..1.0 floats).

    Uses 8-decimal precision (e.g. 80 / 255 = 0.31372549 instead of 6-decimal 0.313725) so
    Google Sheets .xlsx export does not truncate int(0.313725 * 255) = 79 (0x4F -> #00B04F),
    preserving exact RGB equality with desktop BIWS-Macros.xlam.
    """
    clean = rgb_hex.strip().lstrip("#").upper()
    if len(clean) == 8:
        clean = clean[2:]
    if len(clean) != 6:
        raise ValueError(f"Expected 6-char RGB hex, got {rgb_hex!r}")
    return {
        "red": math.ceil((int(clean[0:2], 16) / 255.0) * 1e8) / 1e8,
        "green": math.ceil((int(clean[2:4], 16) / 255.0) * 1e8) / 1e8,
        "blue": math.ceil((int(clean[4:6], 16) / 255.0) * 1e8) / 1e8,
    }


def gsheets_rgb_to_hex(color_dict: dict[str, Any] | None) -> str | None:
    """Converts a Google Sheets API Color dict ({'red': 1, 'green': 1, 'blue': 0.6}) back to 6-char hex."""
    if not color_dict:
        return None
    if "rgbColor" in color_dict:
        color_dict = color_dict["rgbColor"]
    if not isinstance(color_dict, dict):
        return None
    r = round(float(color_dict.get("red", 0.0)) * 255)
    g = round(float(color_dict.get("green", 0.0)) * 255)
    b = round(float(color_dict.get("blue", 0.0)) * 255)
    return f"{max(0, min(255, r)):02X}{max(0, min(255, g)):02X}{max(0, min(255, b)):02X}"


def _rgb_matches(actual_hex: str | None, expected_hex: str, tol: int = 1) -> bool:
    """Compares two 6-char RGB hex strings with +/-tol channel tolerance for float quantization."""
    if actual_hex is None:
        return expected_hex == COLOR_BLACK_FORMULA
    a = actual_hex.lstrip("#").upper()
    e = expected_hex.lstrip("#").upper()
    if len(a) == 8:
        a = a[2:]
    if len(a) != 6 or len(e) != 6:
        return False
    return (
        abs(int(a[0:2], 16) - int(e[0:2], 16)) <= tol
        and abs(int(a[2:4], 16) - int(e[2:4], 16)) <= tol
        and abs(int(a[4:6], 16) - int(e[4:6], 16)) <= tol
    )


def classify_gsheets_bg(bg_color: dict[str, Any] | None) -> str:
    """Classifies a Google Sheets cell background as 'white', 'yellow', or 'other' (with +/-2 quantization tolerance)."""
    hex_code = gsheets_rgb_to_hex(bg_color)
    if hex_code in (None, FILL_WHITE):
        return "white"
    r, g, b = int(hex_code[0:2], 16), int(hex_code[2:4], 16), int(hex_code[4:6], 16)
    if abs(r - 255) <= 2 and abs(g - 255) <= 2 and abs(b - 153) <= 2:
        return "yellow"
    if abs(r - 255) <= 2 and abs(g - 255) <= 2 and abs(b - 255) <= 2:
        return "white"
    return "other"


def is_external_gsheets_link(formula: str) -> bool:
    """True for external Google Sheets / Excel data feeds (=IMPORTRANGE, =GOOGLEFINANCE, =[Book.xlsx]...)."""
    return bool(_GSHEETS_EXTERNAL_RE.match(formula.strip()))


def is_pure_cross_sheet_link(formula: str) -> bool:
    """True strictly for direct single-cell cross-sheet references (=Assumptions!C5 or ='IS'!$F$12)."""
    expr = formula.strip()
    if "!" not in expr or is_external_gsheets_link(expr):
        return False
    if not _PURE_SHEET_LINK_RE.match(expr):
        return False
    bang_idx = expr.rfind("!")
    sheet_part = expr[1:bang_idx]
    ref_part = expr[bang_idx + 1 :]
    check_str = ref_part if (sheet_part.startswith("'") and sheet_part.endswith("'")) else expr[1:]
    return not any(op in check_str for op in _BIWS_DISALLOWED_OPERATORS)


def excel_fmt_to_gsheets(excel_fmt: str | None) -> dict[str, str] | None:
    """Translates an Excel/BIWS number_format string or named key into a Google Sheets numberFormat object."""
    if not excel_fmt or excel_fmt == "General":
        return None
    if excel_fmt in GSHEETS_BIWS_FORMATS:
        fmt_type, pattern = GSHEETS_BIWS_FORMATS[excel_fmt]
        return {"type": fmt_type, "pattern": pattern}
    if re.match(r"^[a-z][a-z0-9_]*$", excel_fmt):
        raise ValueError(
            f"Unknown Google Sheets BIWS format key {excel_fmt!r}; valid keys: {sorted(GSHEETS_BIWS_FORMATS)}"
        )
    pattern = excel_fmt.replace("[$$-409]", '"$"')
    pattern = pattern.replace("_(0.0 x_)", '_(0.0" x"_)').replace("(0.0 x)", '(0.0" x")')
    pattern = pattern.replace("_(0.00 x_)", '_(0.00" x"_)').replace("(0.00 x)", '(0.00" x")')
    fmt_type = "DATE" if any(tok in pattern.lower() for tok in ("yyyy", "mmm", "dd")) else "NUMBER"
    return {"type": fmt_type, "pattern": pattern}


def excel_formula_to_gsheets(formula: str, row_1based: int | None = None) -> str:
    """Translates Excel-specific BIWS formulas (such as _xlfn.SHEET on ToC) to portable Google Sheets formulas."""
    clean = formula.strip()
    if _XLFN_SHEET_TOC_RE.match(clean):
        return "=ROW()-3"
    if "_xlfn." in clean:
        clean = clean.replace("_xlfn.", "")
    return clean


def grid_range(
    sheet_id: int,
    start_row: int,
    end_row: int,
    start_col: int,
    end_col: int,
) -> dict[str, int]:
    """Builds a 0-indexed half-open Google Sheets GridRange from 1-indexed inclusive Excel row/col bounds."""
    return {
        "sheetId": sheet_id,
        "startRowIndex": start_row - 1,
        "endRowIndex": end_row,
        "startColumnIndex": start_col - 1,
        "endColumnIndex": end_col,
    }


def gsheets_init_sheet_requests(
    sheet_id: int,
    hide_gridlines: bool = True,
    frozen_rows: int = 0,
    frozen_cols: int = 0,
    col_a_px: int = 28,
) -> list[dict[str, Any]]:
    """Returns Google Sheets batchUpdate requests to hide gridlines, freeze panes, and size Col A margin."""
    grid_props: dict[str, Any] = {
        "hideGridlines": hide_gridlines,
        "frozenRowCount": frozen_rows,
        "frozenColumnCount": frozen_cols,
    }
    return [
        {
            "updateSheetProperties": {
                "properties": {"sheetId": sheet_id, "gridProperties": grid_props},
                "fields": "gridProperties.hideGridlines,gridProperties.frozenRowCount,gridProperties.frozenColumnCount",
            }
        },
        {
            "updateDimensionProperties": {
                "range": {
                    "sheetId": sheet_id,
                    "dimension": "COLUMNS",
                    "startIndex": 0,
                    "endIndex": 1,
                },
                "properties": {"pixelSize": col_a_px},
                "fields": "pixelSize",
            }
        },
    ]


def gsheets_column_width_request(sheet_id: int, col_1based: int, pixel_size: int) -> dict[str, Any]:
    """Sets exact pixel width on a 1-indexed column (e.g. 36px for dedicated vertical gutter columns)."""
    return {
        "updateDimensionProperties": {
            "range": {
                "sheetId": sheet_id,
                "dimension": "COLUMNS",
                "startIndex": col_1based - 1,
                "endIndex": col_1based,
            },
            "properties": {"pixelSize": pixel_size},
            "fields": "pixelSize",
        }
    }


def gsheets_input_box_request(
    sheet_id: int,
    start_row: int,
    end_row: int,
    start_col: int,
    end_col: int,
    fmt_key: str | None = None,
    is_formula: bool = False,
    align: str = "RIGHT",
    bold: bool = False,
) -> list[dict[str, Any]]:
    """Builds repeatCell + updateBorders requests for exact BIWS #FFFF99 yellow input boxes (#B2B2B2 thin border)."""
    rng = grid_range(sheet_id, start_row, end_row, start_col, end_col)
    font_hex = COLOR_BLACK_FORMULA if is_formula else COLOR_BLUE_INPUT
    cell_fmt: dict[str, Any] = {
        "backgroundColor": hex_to_gsheets_rgb(FILL_INPUT_YELLOW),
        "horizontalAlignment": align.upper(),
        "verticalAlignment": "MIDDLE",
        "textFormat": {
            "fontFamily": FONT_FAMILY,
            "fontSize": 11,
            "bold": bold,
            "foregroundColor": hex_to_gsheets_rgb(font_hex),
        },
    }
    fields = [
        "userEnteredFormat.backgroundColor",
        "userEnteredFormat.horizontalAlignment",
        "userEnteredFormat.verticalAlignment",
        "userEnteredFormat.textFormat",
    ]
    nf = excel_fmt_to_gsheets(fmt_key)
    if nf:
        cell_fmt["numberFormat"] = nf
        fields.append("userEnteredFormat.numberFormat")

    grey_side = {"style": "SOLID", "color": hex_to_gsheets_rgb(BORDER_INPUT_GREY)}
    return [
        {
            "repeatCell": {
                "range": rng,
                "cell": {"userEnteredFormat": cell_fmt},
                "fields": ",".join(fields),
            }
        },
        {
            "updateBorders": {
                "range": rng,
                "top": grey_side,
                "bottom": grey_side,
                "left": grey_side,
                "right": grey_side,
                "innerHorizontal": grey_side,
                "innerVertical": grey_side,
            }
        },
    ]


def gsheets_banner_or_header_request(
    sheet_id: int,
    row: int,
    start_col: int,
    end_col: int,
    navy: bool = True,
    align: str = "LEFT",
    bottom_border: bool = True,
) -> list[dict[str, Any]]:
    """Styles a BIWS #002060 dark navy banner or #D9D9D9 grey schedule header row."""
    rng = grid_range(sheet_id, row, row, start_col, end_col)
    bg_hex = FILL_BANNER_NAVY if navy else FILL_HEADER_GREY
    fg_hex = FILL_WHITE if navy else COLOR_BLACK_FORMULA
    reqs: list[dict[str, Any]] = [
        {
            "repeatCell": {
                "range": rng,
                "cell": {
                    "userEnteredFormat": {
                        "backgroundColor": hex_to_gsheets_rgb(bg_hex),
                        "horizontalAlignment": align.upper(),
                        "verticalAlignment": "MIDDLE",
                        "textFormat": {
                            "fontFamily": FONT_FAMILY,
                            "fontSize": 11,
                            "bold": True,
                            "foregroundColor": hex_to_gsheets_rgb(fg_hex),
                        },
                    }
                },
                "fields": "userEnteredFormat(backgroundColor,horizontalAlignment,verticalAlignment,textFormat)",
            }
        }
    ]
    if bottom_border:
        reqs.append(
            {
                "updateBorders": {
                    "range": rng,
                    "bottom": {"style": "SOLID", "color": hex_to_gsheets_rgb(BORDER_BLACK)},
                }
            }
        )
    return reqs


def gsheets_total_row_request(
    sheet_id: int,
    row: int,
    start_col: int,
    end_col: int,
    fmt_key: str | None = "currency_int",
    double_bottom: bool = True,
) -> list[dict[str, Any]]:
    """Styles an IB subtotal (thin top/bottom) or terminal total row (thin top, DOUBLE bottom) in Google Sheets."""
    full_rng = grid_range(sheet_id, row, row, start_col, end_col)
    reqs: list[dict[str, Any]] = [
        {
            "repeatCell": {
                "range": full_rng,
                "cell": {
                    "userEnteredFormat": {
                        "textFormat": {
                            "fontFamily": FONT_FAMILY,
                            "fontSize": 11,
                            "bold": True,
                        }
                    }
                },
                "fields": "userEnteredFormat.textFormat(fontFamily,fontSize,bold)",
            }
        },
        {
            "updateBorders": {
                "range": full_rng,
                "top": {"style": "SOLID", "color": hex_to_gsheets_rgb(BORDER_BLACK)},
                "bottom": {
                    "style": "DOUBLE" if double_bottom else "SOLID",
                    "color": hex_to_gsheets_rgb(BORDER_BLACK),
                },
            }
        },
    ]
    nf = excel_fmt_to_gsheets(fmt_key)
    if nf and end_col > start_col:
        num_rng = grid_range(sheet_id, row, row, start_col + 1, end_col)
        reqs.append(
            {
                "repeatCell": {
                    "range": num_rng,
                    "cell": {"userEnteredFormat": {"numberFormat": nf}},
                    "fields": "userEnteredFormat.numberFormat",
                }
            }
        )
    return reqs


def gsheets_column_chart_request(
    sheet_id: int,
    anchor_row_1based: int,
    anchor_col_1based: int,
    domain_range: dict[str, int],
    series_ranges: list[dict[str, int]],
    title: str,
    y_axis_title: str = "$ in Millions",
    x_axis_title: str = "Fiscal Year",
    width_px: int = 720,
    height_px: int = 360,
) -> dict[str, Any]:
    """Builds a cohesive IB Navy (#002060) & Slate (#8EA9DB) clustered column chart in Google Sheets."""
    palette = (CHART_NAVY, CHART_SLATE, CHART_VOLUME_FILL)
    series_specs = [
        {
            "series": {"sourceRange": {"sources": [s_rng]}},
            "targetAxis": "LEFT_AXIS",
            "color": hex_to_gsheets_rgb(palette[idx % len(palette)]),
        }
        for idx, s_rng in enumerate(series_ranges)
    ]
    return {
        "addChart": {
            "chart": {
                "spec": {
                    "title": title,
                    "basicChart": {
                        "chartType": "COLUMN",
                        "legendPosition": "BOTTOM_LEGEND",
                        "headerCount": 1,
                        "axis": [
                            {"position": "BOTTOM_AXIS", "title": x_axis_title},
                            {"position": "LEFT_AXIS", "title": y_axis_title},
                        ],
                        "domains": [{"domain": {"sourceRange": {"sources": [domain_range]}}}],
                        "series": series_specs,
                    },
                },
                "position": {
                    "overlayPosition": {
                        "anchorCell": {
                            "sheetId": sheet_id,
                            "rowIndex": anchor_row_1based - 1,
                            "columnIndex": anchor_col_1based - 1,
                        },
                        "widthPixels": width_px,
                        "heightPixels": height_px,
                    }
                },
            }
        }
    }


def gsheets_bar_line_combo_chart_request(
    sheet_id: int,
    anchor_row_1based: int,
    anchor_col_1based: int,
    domain_range: dict[str, int],
    bar_series_ranges: list[dict[str, int]],
    line_series_range: dict[str, int],
    title: str,
    left_axis_title: str = "$ in Millions",
    right_axis_title: str = "Margin / Rate (%)",
    bar_colors: tuple[str, ...] = (CHART_NAVY, CHART_SLATE, CHART_VOLUME_FILL),
    line_color: str = CHART_ACCENT_BURGUNDY,
    width_px: int = 740,
    height_px: int = 380,
) -> dict[str, Any]:
    """Builds a dual-axis institutional Bar (LEFT_AXIS) + Line (RIGHT_AXIS) COMBO chart in Google Sheets."""
    series_specs: list[dict[str, Any]] = [
        {
            "series": {"sourceRange": {"sources": [b_rng]}},
            "type": "COLUMN",
            "targetAxis": "LEFT_AXIS",
            "color": hex_to_gsheets_rgb(bar_colors[idx % len(bar_colors)]),
        }
        for idx, b_rng in enumerate(bar_series_ranges)
    ]
    series_specs.append(
        {
            "series": {"sourceRange": {"sources": [line_series_range]}},
            "type": "LINE",
            "targetAxis": "RIGHT_AXIS",
            "color": hex_to_gsheets_rgb(line_color),
            "lineStyle": {"width": 3, "type": "SOLID"},
        }
    )
    return {
        "addChart": {
            "chart": {
                "spec": {
                    "title": title,
                    "basicChart": {
                        "chartType": "COMBO",
                        "legendPosition": "BOTTOM_LEGEND",
                        "headerCount": 1,
                        "axis": [
                            {"position": "BOTTOM_AXIS"},
                            {"position": "LEFT_AXIS", "title": left_axis_title},
                            {"position": "RIGHT_AXIS", "title": right_axis_title},
                        ],
                        "domains": [{"domain": {"sourceRange": {"sources": [domain_range]}}}],
                        "series": series_specs,
                    },
                },
                "position": {
                    "overlayPosition": {
                        "anchorCell": {
                            "sheetId": sheet_id,
                            "rowIndex": anchor_row_1based - 1,
                            "columnIndex": anchor_col_1based - 1,
                        },
                        "widthPixels": width_px,
                        "heightPixels": height_px,
                    }
                },
            }
        }
    }


def gsheets_price_volume_chart_request(
    sheet_id: int,
    anchor_row_1based: int,
    anchor_col_1based: int,
    header_row: int,
    end_row: int,
    date_col: int,
    price_col: int,
    volume_col: int,
    title: str = "Share Price & Trading Volume",
    data_sheet_id: int | None = None,
    width_px: int = 760,
    height_px: int = 400,
) -> dict[str, Any]:
    """Builds a BIWS dual-axis Price-Volume COMBO chart in Google Sheets.

    - Series 0: Volume Traded as #B4C6E7 background columns on RIGHT_AXIS.
    - Series 1: Share Price ($) as #002060 dark navy foreground line on LEFT_AXIS.
    - Bottom legend so 12-month category labels render cleanly on a single line.
    """
    src_sid = data_sheet_id if data_sheet_id is not None else sheet_id
    dom_rng = grid_range(src_sid, header_row, end_row, date_col, date_col)
    vol_rng = grid_range(src_sid, header_row, end_row, volume_col, volume_col)
    px_rng = grid_range(src_sid, header_row, end_row, price_col, price_col)
    return {
        "addChart": {
            "chart": {
                "spec": {
                    "title": title,
                    "basicChart": {
                        "chartType": "COMBO",
                        "legendPosition": "BOTTOM_LEGEND",
                        "headerCount": 1,
                        "axis": [
                            {"position": "BOTTOM_AXIS"},
                            {"position": "LEFT_AXIS", "title": "Share Price ($)"},
                            {"position": "RIGHT_AXIS", "title": "Volume Traded"},
                        ],
                        "domains": [{"domain": {"sourceRange": {"sources": [dom_rng]}}}],
                        "series": [
                            {
                                "series": {"sourceRange": {"sources": [vol_rng]}},
                                "type": "COLUMN",
                                "targetAxis": "RIGHT_AXIS",
                                "color": hex_to_gsheets_rgb(CHART_VOLUME_FILL),
                            },
                            {
                                "series": {"sourceRange": {"sources": [px_rng]}},
                                "type": "LINE",
                                "targetAxis": "LEFT_AXIS",
                                "color": hex_to_gsheets_rgb(CHART_NAVY),
                                "lineStyle": {"width": 3, "type": "SOLID"},
                            },
                        ],
                    },
                },
                "position": {
                    "overlayPosition": {
                        "anchorCell": {
                            "sheetId": sheet_id,
                            "rowIndex": anchor_row_1based - 1,
                            "columnIndex": anchor_col_1based - 1,
                        },
                        "widthPixels": width_px,
                        "heightPixels": height_px,
                    }
                },
            }
        }
    }


def build_gsheets_toc_requests(
    toc_sheet_id: int,
    content_sheets: list[tuple[int, str, str]],
) -> list[dict[str, Any]]:
    """Generates batchUpdate requests to populate a dynamic front 'ToC' tab with native #gid hyperlinks."""
    reqs = gsheets_init_sheet_requests(toc_sheet_id, hide_gridlines=True, col_a_px=28)

    header_rows = [
        {
            "values": [
                {"userEnteredValue": {"stringValue": "Table of Contents"}},
            ]
        }
    ]
    reqs.append(
        {
            "updateCells": {
                "range": grid_range(toc_sheet_id, 2, 2, 2, 2),
                "rows": header_rows,
                "fields": "userEnteredValue",
            }
        }
    )
    reqs.append(
        {
            "repeatCell": {
                "range": grid_range(toc_sheet_id, 2, 2, 2, 2),
                "cell": {
                    "userEnteredFormat": {
                        "textFormat": {
                            "fontFamily": FONT_FAMILY,
                            "fontSize": 14,
                            "bold": True,
                            "foregroundColor": hex_to_gsheets_rgb(COLOR_BLACK_FORMULA),
                        }
                    }
                },
                "fields": "userEnteredFormat.textFormat",
            }
        }
    )

    toc_header_cells = [
        {
            "userEnteredValue": {"stringValue": h},
            "userEnteredFormat": {
                "backgroundColor": hex_to_gsheets_rgb(FILL_HEADER_GREY),
                "horizontalAlignment": "CENTER" if idx == 0 else "LEFT",
                "verticalAlignment": "MIDDLE",
                "textFormat": {
                    "fontFamily": FONT_FAMILY,
                    "fontSize": 12,
                    "bold": True,
                    "foregroundColor": hex_to_gsheets_rgb(COLOR_BLACK_FORMULA),
                },
            },
        }
        for idx, h in enumerate(["#", "Sheet Name", "Link to Sheet"])
    ]
    reqs.append(
        {
            "updateCells": {
                "range": grid_range(toc_sheet_id, 4, 4, 2, 4),
                "rows": [{"values": toc_header_cells}],
                "fields": "userEnteredValue,userEnteredFormat",
            }
        }
    )
    reqs.append(
        {
            "updateBorders": {
                "range": grid_range(toc_sheet_id, 4, 4, 2, 4),
                "bottom": {"style": "SOLID", "color": hex_to_gsheets_rgb(BORDER_BLACK)},
            }
        }
    )

    body_rows = []
    for target_gid, tab_title, b2_desc in content_sheets:
        display_name = b2_desc if (b2_desc and not b2_desc.startswith("=")) else tab_title
        body_rows.append(
            {
                "values": [
                    {
                        "userEnteredValue": {"formulaValue": "=ROW()-3"},
                        "userEnteredFormat": {
                            "horizontalAlignment": "CENTER",
                            "verticalAlignment": "MIDDLE",
                            "textFormat": {
                                "fontFamily": FONT_FAMILY,
                                "fontSize": 12,
                                "foregroundColor": hex_to_gsheets_rgb(COLOR_BLACK_FORMULA),
                            },
                        },
                    },
                    {
                        "userEnteredValue": {"stringValue": display_name},
                        "userEnteredFormat": {
                            "horizontalAlignment": "LEFT",
                            "verticalAlignment": "MIDDLE",
                            "textFormat": {
                                "fontFamily": FONT_FAMILY,
                                "fontSize": 12,
                                "foregroundColor": hex_to_gsheets_rgb(COLOR_BLACK_FORMULA),
                            },
                        },
                    },
                    {
                        "userEnteredValue": {"stringValue": tab_title},
                        "userEnteredFormat": {
                            "horizontalAlignment": "LEFT",
                            "verticalAlignment": "MIDDLE",
                            "textFormat": {
                                "fontFamily": FONT_FAMILY,
                                "fontSize": 12,
                                "underline": True,
                                "foregroundColor": hex_to_gsheets_rgb(COLOR_HYPERLINK),
                                "link": {"uri": f"#gid={target_gid}"},
                            },
                        },
                    },
                ]
            }
        )

    if body_rows:
        end_r = 4 + len(body_rows)
        reqs.append(
            {
                "updateCells": {
                    "range": grid_range(toc_sheet_id, 5, end_r, 2, 4),
                    "rows": body_rows,
                    "fields": "userEnteredValue,userEnteredFormat",
                }
            }
        )
        reqs.append(
            {
                "autoResizeDimensions": {
                    "dimensions": {
                        "sheetId": toc_sheet_id,
                        "dimension": "COLUMNS",
                        "startIndex": 1,
                        "endIndex": 4,
                    }
                }
            }
        )
    return reqs


def build_gsheets_color_code_requests(
    spreadsheet_json: dict[str, Any],
    print_mode: bool = False,
) -> list[dict[str, Any]]:
    """Reads a Google Sheets spreadsheets.get(includeGridData=True) dict and emits BIWS Color_Code requests."""
    requests: list[dict[str, Any]] = []
    for sheet in spreadsheet_json.get("sheets", []):
        props = sheet.get("properties", {})
        if props.get("hidden", False):
            continue
        title = props.get("title", "")
        sheet_id = props.get("sheetId", 0)
        if print_mode:
            requests.append(
                {
                    "updateSheetProperties": {
                        "properties": {"sheetId": sheet_id, "gridProperties": {"hideGridlines": True}},
                        "fields": "gridProperties.hideGridlines",
                    }
                }
            )
        if title == "ToC":
            continue

        for grid in sheet.get("data", []):
            r_offset = int(grid.get("startRow", 0))
            c_offset = int(grid.get("startColumn", 0))
            for r_idx, row_data in enumerate(grid.get("rowData", [])):
                for c_idx, cell in enumerate(row_data.get("values", [])):
                    uev = cell.get("userEnteredValue")
                    if not uev:
                        continue
                    eff_fmt = cell.get("effectiveFormat") or cell.get("userEnteredFormat") or {}
                    tf = eff_fmt.get("textFormat") or {}
                    if tf.get("link") or cell.get("hyperlink"):
                        continue

                    bg_class = classify_gsheets_bg(eff_fmt.get("backgroundColor"))
                    if bg_class == "other":
                        continue

                    if print_mode:
                        target_hex = COLOR_BLACK_FORMULA
                    elif "formulaValue" in uev:
                        f_str = str(uev["formulaValue"])
                        if is_external_gsheets_link(f_str):
                            target_hex = COLOR_RED_EXTERNAL
                        elif is_pure_cross_sheet_link(f_str):
                            target_hex = COLOR_GREEN_LINK
                        else:
                            target_hex = COLOR_BLACK_FORMULA
                    elif "numberValue" in uev:
                        target_hex = COLOR_BLUE_INPUT
                    elif "stringValue" in uev:
                        if not uev["stringValue"]:
                            continue
                        target_hex = COLOR_BLUE_INPUT if bg_class == "yellow" else COLOR_BLACK_FORMULA
                    else:
                        continue

                    row_1 = r_offset + r_idx + 1
                    col_1 = c_offset + c_idx + 1
                    requests.append(
                        {
                            "repeatCell": {
                                "range": grid_range(sheet_id, row_1, row_1, col_1, col_1),
                                "cell": {
                                    "userEnteredFormat": {
                                        "textFormat": {"foregroundColor": hex_to_gsheets_rgb(target_hex)}
                                    }
                                },
                                "fields": "userEnteredFormat.textFormat.foregroundColor",
                            }
                        }
                    )
    return requests


def _col_letter_to_idx(col_let: str) -> int:
    idx = 0
    for ch in col_let.lstrip("$").upper():
        idx = idx * 26 + (ord(ch) - 64)
    return idx


def _col_idx_to_letter(col_idx: int) -> str:
    res = []
    while col_idx > 0:
        col_idx, rem = divmod(col_idx - 1, 26)
        res.append(chr(65 + rem))
    return "".join(reversed(res))


def _cell_has_content(cell: dict[str, Any] | None) -> bool:
    if not cell:
        return False
    uev = cell.get("userEnteredValue") or {}
    if "numberValue" in uev or "boolValue" in uev or "formulaValue" in uev:
        return True
    sval = uev.get("stringValue")
    return bool(sval is not None and sval != "")


def audit_gsheets_model(
    spreadsheet_json: dict[str, Any],
    check_colors: bool = False,
) -> list[str]:
    """Runs MD-level institutional IB & FIG hygiene checks across a Google Sheets includeGridData JSON payload."""
    allowed_literals = {
        "0", "1", "0.25", "0.5", "0.01", "2", "3", "4", "5", "6", "7", "8", "9",
        "10", "12", "100", "360", "365", "1000", "10000",
    }
    findings: list[str] = []

    all_sheets: dict[str, dict[tuple[int, int], dict[str, Any]]] = {}
    sheet_bounds: dict[str, tuple[int, int]] = {}
    cell_period_year: dict[tuple[str, int, int], int] = {}

    for sheet in spreadsheet_json.get("sheets", []):
        props = sheet.get("properties", {})
        if props.get("hidden", False):
            continue
        title = props.get("title", "")
        sheet_rows: dict[tuple[int, int], dict[str, Any]] = {}
        max_r, max_c = 0, 0
        for grid in sheet.get("data", []):
            r0 = int(grid.get("startRow", 0))
            c0 = int(grid.get("startColumn", 0))
            for r_i, row_data in enumerate(grid.get("rowData", [])):
                for c_i, cell in enumerate(row_data.get("values", [])):
                    rr, cc = r0 + r_i + 1, c0 + c_i + 1
                    sheet_rows[(rr, cc)] = cell
                    max_r = max(max_r, rr)
                    max_c = max(max_c, cc)
        all_sheets[title] = sheet_rows
        sheet_bounds[title] = (max_r, max_c)

        active_years: dict[int, int] = {}
        for r in range(1, max_r + 1):
            header_years: dict[int, int] = {}
            header_count = 0
            for c in range(1, max_c + 1):
                cell = sheet_rows.get((r, c)) or {}
                uev = cell.get("userEnteredValue") or {}
                eff = cell.get("effectiveFormat") or cell.get("userEnteredFormat") or {}
                sval = uev.get("stringValue")
                if sval is None and "numberValue" in uev and float(uev["numberValue"]).is_integer():
                    sval = str(int(uev["numberValue"]))
                if (sval or uev.get("formulaValue")) and classify_gsheets_bg(eff.get("backgroundColor")) == "other":
                    header_count += 1
                    if isinstance(sval, str):
                        m_yr = _PERIOD_YEAR_RE.match(sval.strip())
                        if m_yr:
                            header_years[c] = int(m_yr.group(1))
            if header_count >= 2:
                active_years = header_years
                continue
            for c, yr in active_years.items():
                cell_period_year[(title, r, c)] = yr

    for title, sheet_rows in all_sheets.items():
        max_r, max_c = sheet_bounds[title]
        b2 = (sheet_rows.get((2, 2)) or {}).get("userEnteredValue") or {}
        if not (b2.get("stringValue") or b2.get("formulaValue")):
            findings.append(f"[{title}!B2] Missing mandatory BIWS B2 sheet title.")
        if title == "ToC":
            continue

        proj_cols: set[int] = set()
        check_proj = "assump" not in title.lower()

        for r in range(1, max_r + 1):
            if check_proj:
                header_cells = []
                for c in range(1, max_c + 1):
                    cell = sheet_rows.get((r, c)) or {}
                    uev = cell.get("userEnteredValue") or {}
                    eff = cell.get("effectiveFormat") or cell.get("userEnteredFormat") or {}
                    if (uev.get("stringValue") or uev.get("formulaValue")) and classify_gsheets_bg(eff.get("backgroundColor")) == "other":
                        header_cells.append((c, uev.get("stringValue", "")))
                if len(header_cells) >= 2:
                    proj_cols = {
                        c
                        for c, sval in header_cells
                        if isinstance(sval, str) and re.match(r"^(?:FY)?20\d{2}[EP]$", sval.strip())
                    }
                    continue

            for c in range(1, max_c + 1):
                cell = sheet_rows.get((r, c))
                if not cell:
                    continue
                uev = cell.get("userEnteredValue")
                if not uev:
                    continue
                eff = cell.get("effectiveFormat") or cell.get("userEnteredFormat") or {}
                bg = classify_gsheets_bg(eff.get("backgroundColor"))
                col_let = _col_idx_to_letter(c)
                coord = f"{col_let}{r}"

                eff_val = cell.get("effectiveValue") or {}
                fmt_val = str(cell.get("formattedValue") or "")
                if "errorValue" in eff_val or any(tok in fmt_val for tok in _ERROR_TOKENS):
                    err_msg = (eff_val.get("errorValue") or {}).get("type") or fmt_val
                    findings.append(f"[{title}!{coord}] Formula error {err_msg!r} detected.")

                if "formulaValue" in uev:
                    f_str = str(uev["formulaValue"])
                    if "_xlfn." in f_str:
                        findings.append(f"[{title}!{coord}] Excel-only '_xlfn.' prefix in Google Sheets formula {f_str!r}.")

                    unquoted_full = _QUOTED_STR_RE.sub("", f_str[1:] if f_str.startswith("=") else f_str)
                    m_np = _NON_PORTABLE_FUNC_RE.search(unquoted_full)
                    if m_np:
                        findings.append(
                            f"[{title}!{coord}] Non-universal function '{m_np.group(0).rstrip('(').strip()}' in {f_str!r}; use portable Excel+Sheets algebra."
                        )

                    src_yr = cell_period_year.get((title, r, c))
                    for m_ref in _CROSS_SHEET_CELL_RE.finditer(unquoted_full):
                        raw_sheet = (m_ref.group(1) or m_ref.group(2)).replace("''", "'")
                        raw_col = m_ref.group(3)
                        raw_row = m_ref.group(4)
                        t_col = _col_letter_to_idx(raw_col)
                        t_row = int(raw_row.lstrip("$"))
                        t_coord = f"{raw_col.lstrip('$').upper()}{t_row}"
                        if raw_sheet not in all_sheets:
                            findings.append(
                                f"[{title}!{coord}] Cross-sheet reference to missing tab '{raw_sheet}!{t_coord}' in {f_str!r}."
                            )
                        else:
                            t_cell = all_sheets[raw_sheet].get((t_row, t_col))
                            if not _cell_has_content(t_cell):
                                findings.append(
                                    f"[{title}!{coord}] Dead cross-sheet link to empty cell '{raw_sheet}!{t_coord}' in {f_str!r}."
                                )
                            elif src_yr is not None and not raw_col.startswith("$"):
                                tgt_yr = cell_period_year.get((raw_sheet, t_row, t_col))
                                if tgt_yr is not None and tgt_yr > src_yr:
                                    findings.append(
                                        f"[{title}!{coord}] Cross-sheet period mismatch ({src_yr} column links forward to {tgt_yr} cell '{raw_sheet}!{t_coord}')."
                                    )

                    expr = _SHEET_PREFIX_RE.sub("", unquoted_full)
                    expr = _CELL_REF_RE.sub("", expr)
                    expr = _FUNC_NAME_RE.sub("(", expr)
                    for lit in _NUM_LITERAL_RE.findall(expr):
                        if lit not in allowed_literals:
                            findings.append(
                                f"[{title}!{coord}] Buried numeric constant '{lit}' in formula {f_str!r}; move driver to Assumptions."
                            )

                    if check_colors and bg in ("white", "yellow"):
                        tf = eff.get("textFormat") or {}
                        if not (tf.get("link") or cell.get("hyperlink")):
                            fg_hex = gsheets_rgb_to_hex(tf.get("foregroundColor"))
                            if is_external_gsheets_link(f_str):
                                exp_hex = COLOR_RED_EXTERNAL
                            elif is_pure_cross_sheet_link(f_str):
                                exp_hex = COLOR_GREEN_LINK
                            else:
                                exp_hex = COLOR_BLACK_FORMULA
                            if not _rgb_matches(fg_hex, exp_hex, tol=1):
                                findings.append(
                                    f"[{title}!{coord}] Provenance color mismatch on {f_str!r}: expected #{exp_hex}, got #{fg_hex or '000000'}."
                                )
                elif "numberValue" in uev:
                    if c in proj_cols and bg == "white":
                        findings.append(
                            f"[{title}!{coord}] Hardcoded constant {uev['numberValue']!r} in projected column; drive from Assumptions or formula."
                        )
                    if check_colors and bg in ("white", "yellow"):
                        tf = eff.get("textFormat") or {}
                        fg_hex = gsheets_rgb_to_hex(tf.get("foregroundColor"))
                        if not _rgb_matches(fg_hex, COLOR_BLUE_INPUT, tol=1):
                            findings.append(
                                f"[{title}!{coord}] Hardcoded numeric input {uev['numberValue']!r} must be BIWS Blue #{COLOR_BLUE_INPUT}, got #{fg_hex or '000000'}."
                            )
    return findings


def _parse_openpyxl_ref_to_grid_range(
    ref_str: str | None,
    sheet_id_map: dict[str, int],
) -> tuple[int, int, int, int, int] | None:
    """Parses an openpyxl chart formula ref ('Assumptions!$B$81:$B$92') into (sid, r1, r2, c1, c2)."""
    if not ref_str:
        return None
    m = _CHART_REF_RE.match(ref_str.strip())
    if not m:
        return None
    sh_name = (m.group(1) or m.group(2)).replace("''", "'")
    if sh_name not in sheet_id_map:
        return None
    c1 = _col_letter_to_idx(m.group(3))
    r1 = int(m.group(4))
    c2 = _col_letter_to_idx(m.group(5)) if m.group(5) else c1
    r2 = int(m.group(6)) if m.group(6) else r1
    return (sheet_id_map[sh_name], min(r1, r2), max(r1, r2), min(c1, c2), max(c1, c2))


def _extract_chart_title_text(title_obj: Any) -> str:
    if title_obj is None:
        return ""
    if isinstance(title_obj, str):
        return title_obj
    tx = getattr(title_obj, "tx", None)
    if tx and getattr(tx, "rich", None):
        parts = []
        for p in getattr(tx.rich, "paragraphs", []) or []:
            for r in getattr(p, "r", []) or []:
                if getattr(r, "t", None):
                    parts.append(str(r.t))
        if parts:
            return "".join(parts)
    return ""


def _openpyxl_chart_to_gsheets_request(
    chart_obj: Any,
    host_sid: int,
    sheet_id_map: dict[str, int],
) -> dict[str, Any] | None:
    """Translates an openpyxl BarChart or composite BarChart+LineChart into a Google Sheets addChart request."""
    from openpyxl.utils.cell import coordinate_to_tuple

    anchor = getattr(chart_obj, "anchor", None)
    anchor_r, anchor_c = 1, 1
    if isinstance(anchor, str):
        anchor_r, anchor_c = coordinate_to_tuple(anchor)
    else:
        fr = getattr(anchor, "_from", None)
        if fr is not None:
            anchor_r = int(getattr(fr, "row", 0)) + 1
            anchor_c = int(getattr(fr, "col", 0)) + 1

    width_px = max(360, int(round(float(getattr(chart_obj, "width", 16.0) or 16.0) * 38)))
    height_px = max(240, int(round(float(getattr(chart_obj, "height", 10.0) or 10.0) * 36)))
    title_str = _extract_chart_title_text(getattr(chart_obj, "title", None))

    sub_charts = [chart_obj] + list(getattr(chart_obj, "_charts", []) or [])
    is_combo = len(sub_charts) > 1

    domain_grid: dict[str, int] | None = None
    series_specs: list[dict[str, Any]] = []
    left_title = ""
    right_title = ""
    palette = (CHART_NAVY, CHART_SLATE, CHART_VOLUME_FILL)

    for sub_idx, sc in enumerate(sub_charts):
        cls_name = sc.__class__.__name__.lower()
        s_type = "LINE" if "line" in cls_name else "COLUMN"
        y_ax = getattr(sc, "y_axis", None)
        ax_pos = getattr(y_ax, "axPos", None) or ("r" if (is_combo and sub_idx > 0) else "l")
        target_axis = "RIGHT_AXIS" if ax_pos == "r" else "LEFT_AXIS"
        y_title = _extract_chart_title_text(getattr(y_ax, "title", None))
        if target_axis == "RIGHT_AXIS" and y_title:
            right_title = y_title
        elif target_axis == "LEFT_AXIS" and y_title:
            left_title = y_title

        for ser_i, ser in enumerate(getattr(sc, "series", []) or []):
            val_ref = getattr(getattr(ser, "val", None), "numRef", None)
            val_f = getattr(val_ref, "f", None)
            parsed_val = _parse_openpyxl_ref_to_grid_range(val_f, sheet_id_map)
            if not parsed_val:
                continue
            v_sid, vr1, vr2, vc1, vc2 = parsed_val

            title_ref = getattr(getattr(ser, "title", None), "strRef", None)
            parsed_t = _parse_openpyxl_ref_to_grid_range(getattr(title_ref, "f", None), sheet_id_map)
            if parsed_t and parsed_t[0] == v_sid:
                vr1 = min(vr1, parsed_t[1])
                vc1 = min(vc1, parsed_t[3])

            if domain_grid is None:
                cat_obj = getattr(ser, "cat", None)
                cat_ref = getattr(cat_obj, "numRef", None) or getattr(cat_obj, "strRef", None)
                parsed_cat = _parse_openpyxl_ref_to_grid_range(getattr(cat_ref, "f", None), sheet_id_map)
                if parsed_cat:
                    csid, cr1, cr2, cc1, cc2 = parsed_cat
                    if cr1 == vr1 + 1 and cr2 == vr2:
                        cr1 = vr1
                    elif cc1 == vc1 + 1 and cc2 == vc2:
                        cc1 = vc1
                    domain_grid = grid_range(csid, cr1, cr2, cc1, cc2)

            color_hex = palette[ser_i % len(palette)]
            gp = getattr(ser, "graphicalProperties", None)
            if gp is not None:
                if s_type == "LINE" and getattr(getattr(gp, "line", None), "solidFill", None):
                    sf = getattr(gp.line.solidFill, "srgbClr", None) or gp.line.solidFill
                    if isinstance(sf, str) and len(sf) in (6, 8):
                        color_hex = sf[-6:]
                elif getattr(gp, "solidFill", None):
                    sf = getattr(gp.solidFill, "srgbClr", None) or gp.solidFill
                    if isinstance(sf, str) and len(sf) in (6, 8):
                        color_hex = sf[-6:]

            spec_entry: dict[str, Any] = {
                "series": {"sourceRange": {"sources": [grid_range(v_sid, vr1, vr2, vc1, vc2)]}},
                "targetAxis": target_axis,
                "color": hex_to_gsheets_rgb(color_hex),
            }
            if is_combo:
                spec_entry["type"] = s_type
                if s_type == "LINE":
                    spec_entry["lineStyle"] = {"width": 3, "type": "SOLID"}
            series_specs.append(spec_entry)

    if not series_specs or domain_grid is None:
        return None

    axes = [{"position": "BOTTOM_AXIS"}, {"position": "LEFT_AXIS", "title": left_title}]
    if is_combo and any(s.get("targetAxis") == "RIGHT_AXIS" for s in series_specs):
        axes.append({"position": "RIGHT_AXIS", "title": right_title})

    return {
        "addChart": {
            "chart": {
                "spec": {
                    "title": title_str,
                    "basicChart": {
                        "chartType": "COMBO" if is_combo else "COLUMN",
                        "legendPosition": "BOTTOM_LEGEND",
                        "headerCount": 1,
                        "axis": axes,
                        "domains": [{"domain": {"sourceRange": {"sources": [domain_grid]}}}],
                        "series": series_specs,
                    },
                },
                "position": {
                    "overlayPosition": {
                        "anchorCell": {
                            "sheetId": host_sid,
                            "rowIndex": anchor_r - 1,
                            "columnIndex": anchor_c - 1,
                        },
                        "widthPixels": width_px,
                        "heightPixels": height_px,
                    }
                },
            }
        }
    }


def xlsx_to_gsheets_payloads(xlsx_path: str | Path) -> dict[str, Any]:
    """Cross-compiles an audited BIWS .xlsx model into Google Sheets API v4 create + batchUpdate JSON payloads.

    Automatically translates:
    1. Excel [$$-409] LCID & '0.0 x'/'0.00 x' number formats -> Google Sheets 4-part custom NUMBER/DATE patterns.
    2. Excel ToC =_xlfn.SHEET(...) -> =ROW()-3 and #'Tab'!A1 hyperlinks -> native #gid=<sheetId> links.
    3. Exact openpyxl RGB fonts, fills, borders (including DOUBLE bottom underlines), merges, freeze panes,
       column pixel widths, showGridLines=False, and embedded Bar/Combo charts -> Google Sheets batchUpdate payloads.
    """
    import openpyxl

    wb = openpyxl.load_workbook(xlsx_path, data_only=False)
    visible_sheets = [ws for ws in wb.worksheets if ws.sheet_state == "visible"]
    sheet_id_map = {ws.title: idx for idx, ws in enumerate(visible_sheets)}

    sheets_create_list: list[dict[str, Any]] = []
    batch_requests: list[dict[str, Any]] = []

    side_style_map = {
        "thin": "SOLID",
        "medium": "SOLID_MEDIUM",
        "thick": "SOLID_THICK",
        "double": "DOUBLE",
        "dashed": "DASHED",
        "dotted": "DOTTED",
    }

    for ws in visible_sheets:
        sid = sheet_id_map[ws.title]
        hide_grid = True
        if ws.views.sheetView and ws.views.sheetView[0].showGridLines is True:
            hide_grid = False

        frozen_r, frozen_c = 0, 0
        if ws.freeze_panes:
            from openpyxl.utils.cell import coordinate_to_tuple

            fr, fc = coordinate_to_tuple(str(ws.freeze_panes))
            frozen_r, frozen_c = max(0, fr - 1), max(0, fc - 1)

        sheets_create_list.append(
            {
                "properties": {
                    "sheetId": sid,
                    "title": ws.title,
                    "index": sid,
                    "gridProperties": {
                        "rowCount": max(ws.max_row + 25, 50),
                        "columnCount": max(ws.max_column + 5, 15),
                        "hideGridlines": hide_grid,
                        "frozenRowCount": frozen_r,
                        "frozenColumnCount": frozen_c,
                    },
                }
            }
        )

        for col_idx in range(1, ws.max_column + 1):
            col_let = _col_idx_to_letter(col_idx)
            w = ws.column_dimensions[col_let].width
            if w is not None:
                px = max(24, int(round(float(w) * 7.5 + 5)))
                batch_requests.append(gsheets_column_width_request(sid, col_idx, px))

        for rng in ws.merged_cells.ranges:
            batch_requests.append(
                {
                    "mergeCells": {
                        "range": grid_range(sid, rng.min_row, rng.max_row, rng.min_col, rng.max_col),
                        "mergeType": "MERGE_ALL",
                    }
                }
            )

        row_payloads = []
        for r in range(1, ws.max_row + 1):
            val_cells = []
            for c in range(1, ws.max_column + 1):
                cell = ws.cell(row=r, column=c)
                c_dict: dict[str, Any] = {}
                v = cell.value

                if v is not None and v != "":
                    if (cell.data_type == "f") or (isinstance(v, str) and v.startswith("=")):
                        c_dict["userEnteredValue"] = {
                            "formulaValue": excel_formula_to_gsheets(str(v), row_1based=r)
                        }
                    elif isinstance(v, bool):
                        c_dict["userEnteredValue"] = {"boolValue": v}
                    elif isinstance(v, (int, float)):
                        c_dict["userEnteredValue"] = {"numberValue": float(v)}
                    elif isinstance(v, (date, datetime)):
                        c_dict["userEnteredValue"] = {"stringValue": v.strftime("%Y-%m-%d")}
                    else:
                        c_dict["userEnteredValue"] = {"stringValue": str(v)}

                uef: dict[str, Any] = {}
                if cell.fill and cell.fill.fill_type == "solid":
                    fg = getattr(cell.fill.start_color, "rgb", None)
                    if isinstance(fg, str) and fg not in ("00000000", ""):
                        uef["backgroundColor"] = hex_to_gsheets_rgb(fg)

                if cell.font:
                    tf: dict[str, Any] = {
                        "fontFamily": cell.font.name or FONT_FAMILY,
                        "fontSize": int(cell.font.size or 11),
                        "bold": bool(cell.font.bold),
                        "italic": bool(cell.font.italic),
                        "underline": bool(cell.font.underline),
                    }
                    f_rgb = getattr(cell.font.color, "rgb", None) if cell.font.color else None
                    if isinstance(f_rgb, str) and len(f_rgb) in (6, 8) and f_rgb != "00000000":
                        tf["foregroundColor"] = hex_to_gsheets_rgb(f_rgb)
                    if cell.hyperlink and cell.hyperlink.target:
                        tgt = str(cell.hyperlink.target)
                        m = re.match(r"^#'?(.+?)'?![A-Z]+\d+$", tgt)
                        if m:
                            target_sheet_name = m.group(1).replace("''", "'")
                            if target_sheet_name in sheet_id_map:
                                tf["link"] = {"uri": f"#gid={sheet_id_map[target_sheet_name]}"}
                        elif tgt.startswith(("http://", "https://", "#gid=")):
                            tf["link"] = {"uri": tgt}
                    uef["textFormat"] = tf

                if cell.alignment:
                    if cell.alignment.horizontal:
                        h_map = {"left": "LEFT", "center": "CENTER", "right": "RIGHT"}
                        if cell.alignment.horizontal in h_map:
                            uef["horizontalAlignment"] = h_map[cell.alignment.horizontal]
                    if cell.alignment.vertical:
                        v_map = {"top": "TOP", "center": "MIDDLE", "bottom": "BOTTOM"}
                        if cell.alignment.vertical in v_map:
                            uef["verticalAlignment"] = v_map[cell.alignment.vertical]

                nf = excel_fmt_to_gsheets(cell.number_format)
                if nf:
                    uef["numberFormat"] = nf

                if cell.border:
                    b_dict: dict[str, Any] = {}
                    for side_name in ("top", "bottom", "left", "right"):
                        side_obj = getattr(cell.border, side_name, None)
                        if side_obj and side_obj.style in side_style_map:
                            s_rgb = getattr(side_obj.color, "rgb", None) if side_obj.color else None
                            b_color = (
                                hex_to_gsheets_rgb(s_rgb)
                                if (isinstance(s_rgb, str) and len(s_rgb) in (6, 8) and s_rgb != "00000000")
                                else hex_to_gsheets_rgb(BORDER_BLACK)
                            )
                            b_dict[side_name] = {
                                "style": side_style_map[side_obj.style],
                                "color": b_color,
                            }
                    if b_dict:
                        uef["borders"] = b_dict

                if uef:
                    c_dict["userEnteredFormat"] = uef
                val_cells.append(c_dict)
            row_payloads.append({"values": val_cells})

        if row_payloads:
            batch_requests.append(
                {
                    "updateCells": {
                        "range": grid_range(sid, 1, ws.max_row, 1, ws.max_column),
                        "rows": row_payloads,
                        "fields": "userEnteredValue,userEnteredFormat",
                    }
                }
            )

        for chart_obj in getattr(ws, "_charts", []) or []:
            chart_req = _openpyxl_chart_to_gsheets_request(chart_obj, sid, sheet_id_map)
            if chart_req is not None:
                batch_requests.append(chart_req)

    simulated_grid = {
        "properties": {"title": Path(xlsx_path).stem},
        "sheets": [
            {
                "properties": s["properties"],
                "data": [
                    {
                        "startRow": 0,
                        "startColumn": 0,
                        "rowData": next(
                            (
                                req["updateCells"]["rows"]
                                for req in batch_requests
                                if "updateCells" in req
                                and req["updateCells"]["range"]["sheetId"] == s["properties"]["sheetId"]
                            ),
                            [],
                        ),
                    }
                ],
            }
            for s in sheets_create_list
        ],
    }

    return {
        "create_body": {
            "properties": {"title": Path(xlsx_path).stem},
            "sheets": sheets_create_list,
        },
        "batch_update_body": {"requests": batch_requests},
        "grid_snapshot": simulated_grid,
    }


def _cli() -> None:
    parser = argparse.ArgumentParser(
        description="Cross-compile BIWS .xlsx models to Google Sheets API v4 payloads or audit Google Sheets JSON."
    )
    parser.add_argument("--from-xlsx", help="Path to an audited BIWS .xlsx file to compile into Google Sheets API v4 JSON.")
    parser.add_argument("--out-json", help="Optional output path for the generated Google Sheets API v4 payload JSON.")
    parser.add_argument("--audit-json", help="Path to a Google Sheets spreadsheets.get(includeGridData=True) JSON file to audit.")
    parser.add_argument("--check-colors", action="store_true", help="Also audit cell-provenance font colors (#0000FF/#00B050/#000000/#FF0000).")
    args = parser.parse_args()

    if args.from_xlsx:
        payloads = xlsx_to_gsheets_payloads(args.from_xlsx)
        issues = audit_gsheets_model(payloads["grid_snapshot"], check_colors=args.check_colors)
        if issues:
            for item in issues:
                print(f"GSHEETS MD AUDIT ISSUE: {item}")
            raise SystemExit(1)
        if args.out_json:
            out_p = Path(args.out_json)
            out_p.write_text(
                json.dumps(
                    {
                        "create_body": payloads["create_body"],
                        "batch_update_body": payloads["batch_update_body"],
                    },
                    indent=2,
                ),
                encoding="utf-8",
            )
            print(f"Compiled Google Sheets API v4 payload ({len(payloads['batch_update_body']['requests'])} requests) -> {out_p}")
        else:
            print(
                f"Verified Google Sheets compilation for {args.from_xlsx}: "
                f"{len(payloads['create_body']['sheets'])} tabs, "
                f"{len(payloads['batch_update_body']['requests'])} batchUpdate requests, 0 MD audit issues."
            )

    if args.audit_json:
        data = json.loads(Path(args.audit_json).read_text(encoding="utf-8"))
        issues = audit_gsheets_model(data, check_colors=args.check_colors)
        if issues:
            for item in issues:
                print(f"GSHEETS MD AUDIT ISSUE: {item}")
            raise SystemExit(1)
        cc_reqs = build_gsheets_color_code_requests(data)
        print(f"Google Sheets JSON passed MD audit (generated {len(cc_reqs)} Color_Code requests).")


if __name__ == "__main__":
    _cli()
