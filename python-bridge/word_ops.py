from __future__ import annotations

import time
from typing import Any, Optional

try:
    import win32com.client  # type: ignore
except ImportError:  # pragma: no cover - non-Windows offline tests
    win32com = None  # type: ignore

try:
    from com_attach import attach_word_by_hwnd
except ImportError:  # pragma: no cover - non-Windows offline tests
    def attach_word_by_hwnd(_hwnd: Optional[int] = None) -> Any:
        return None

from com_utils import CM_TO_PT, OfficeBridgeError, hex_to_bgr_int, wrap_com_error


_preferred_word_hwnd: Optional[int] = None
_word_outline_cache: dict[str, Any] = {
    "sig": None,
    "ts": 0.0,
    "outline": [],
    "preview": "",
    "pages": 1,
    "words": 0,
    "tablesPreview": [],
    "pageLayout": None,
}
OUTLINE_CACHE_TTL_SEC = 3.0


def invalidate_word_cache() -> None:
    _word_outline_cache["sig"] = None
    _word_outline_cache["ts"] = 0.0


def set_preferred_word_hwnd(hwnd: Optional[int]) -> None:
    global _preferred_word_hwnd
    _preferred_word_hwnd = hwnd


WD_ALIGN_MAP = {
    "left": 0,     # wdAlignParagraphLeft
    "center": 1,   # wdAlignParagraphCenter
    "right": 2,    # wdAlignParagraphRight
    "justify": 3,  # wdAlignParagraphJustify
}

WD_STYLE_MAP = {
    "normal": -1,    # wdStyleNormal
    "heading1": -2,  # wdStyleHeading1
    "heading2": -3,  # wdStyleHeading2
    "heading3": -4,  # wdStyleHeading3
    "title": -63,    # wdStyleTitle
    "subtitle": -75, # wdStyleSubtitle
}

WD_LINE_SPACE_MULTIPLE = 5
WD_LINE_SPACE_EXACTLY = 4
WD_ORIENT_PORTRAIT = 0
WD_ORIENT_LANDSCAPE = 1
WD_PAGE_BREAK = 7
WD_REPLACE_ALL = 2
WD_AUTOFIT_FIXED = 0
WD_AUTOFIT_CONTENT = 1
WD_AUTOFIT_WINDOW = 2
WD_HEADER_FOOTER_PRIMARY = 1
WD_ALIGN_PAGE_NUMBER_CENTER = 1

# Word Selection.Information constants
WD_WITH_IN_TABLE = 12
WD_START_ROW = 13
WD_END_ROW = 14
WD_MAX_ROWS = 15
WD_START_COL = 16
WD_END_COL = 17
WD_MAX_COLS = 18

# Word table sizing, alignment & borders
WD_PREFERRED_WIDTH_PERCENT = 2
WD_PREFERRED_WIDTH_POINTS = 3
WD_ROW_HEIGHT_AUTO = 0
WD_ROW_HEIGHT_AT_LEAST = 1
WD_ROW_HEIGHT_EXACT = 2
ROW_HEIGHT_RULE_MAP = {
    "auto": WD_ROW_HEIGHT_AUTO,
    "at_least": WD_ROW_HEIGHT_AT_LEAST,
    "exact": WD_ROW_HEIGHT_EXACT,
}
WD_CELL_ALIGN_VERTICAL_MAP = {
    "top": 0,
    "center": 1,
    "middle": 1,
    "bottom": 3,
}
WD_BORDER_TOP = -1
WD_BORDER_LEFT = -2
WD_BORDER_BOTTOM = -3
WD_BORDER_RIGHT = -4
WD_BORDER_HORIZONTAL = -5
WD_BORDER_VERTICAL = -6
WD_LINE_STYLE_NONE = 0
WD_LINE_STYLE_SINGLE = 1
WD_LINE_WIDTH_075PT = 6
WD_LINE_WIDTH_150PT = 12

PAPER_SIZES_CM: dict[str, tuple[float, float]] = {
    "a4": (21.0, 29.7),
    "a3": (29.7, 42.0),
    "a5": (14.8, 21.0),
    "b5": (18.2, 25.7),
    "letter": (21.59, 27.94),
    "legal": (21.59, 35.56),
}

MARGIN_PRESETS_CM: dict[str, tuple[float, float, float, float]] = {
    "normal": (2.54, 2.54, 3.18, 3.18),
    "narrow": (1.27, 1.27, 1.27, 1.27),
    "moderate": (2.54, 2.54, 1.91, 1.91),
    "wide": (2.54, 2.54, 5.08, 5.08),
    "official": (3.7, 3.5, 2.8, 2.6),
}

TYPESET_PRESETS: dict[str, dict[str, Any]] = {
    "business": {
        "titleFont": "微软雅黑",
        "titleSize": 20,
        "titleColor": "#0F172A",
        "headingFont": "微软雅黑",
        "h1Size": 15,
        "h2Size": 13,
        "h3Size": 12,
        "headingColor": "#1E3A8A",
        "bodyFont": "微软雅黑",
        "bodySize": 10.5,
        "bodyColor": "#1F2937",
        "lineSpacing": 1.35,
        "spaceAfter": 6,
        "firstLineIndentChars": 0,
        "align": "justify",
        "margins": "normal",
        "headerFill": "#1E3A8A",
        "headerFontColor": "#FFFFFF",
        "zebraFill": "#F8FAFC",
    },
    "academic": {
        "titleFont": "黑体",
        "titleSize": 18,
        "titleColor": "#111827",
        "headingFont": "黑体",
        "h1Size": 15,
        "h2Size": 14,
        "h3Size": 12,
        "headingColor": "#111827",
        "bodyFont": "宋体",
        "bodySize": 12,
        "bodyColor": "#111827",
        "lineSpacing": 1.5,
        "spaceAfter": 0,
        "firstLineIndentChars": 2,
        "align": "justify",
        "margins": "normal",
        "headerFill": "#E5E7EB",
        "headerFontColor": "#111827",
        "zebraFill": "#F9FAFB",
    },
    "official": {
        "titleFont": "方正小标宋简体",
        "titleSize": 22,
        "titleColor": "#111827",
        "headingFont": "黑体",
        "h1Size": 16,
        "h2Size": 16,
        "h3Size": 16,
        "headingColor": "#111827",
        "bodyFont": "仿宋_GB2312",
        "bodySize": 16,
        "bodyColor": "#111827",
        "lineSpacing": 1.5,
        "spaceAfter": 0,
        "firstLineIndentChars": 2,
        "align": "justify",
        "margins": "official",
        "headerFill": "#F3F4F6",
        "headerFontColor": "#111827",
        "zebraFill": None,
    },
    "clean": {
        "titleFont": "微软雅黑",
        "titleSize": 18,
        "titleColor": "#111827",
        "headingFont": "微软雅黑",
        "h1Size": 14,
        "h2Size": 12.5,
        "h3Size": 11.5,
        "headingColor": "#111827",
        "bodyFont": "微软雅黑",
        "bodySize": 11,
        "bodyColor": "#1F2937",
        "lineSpacing": 1.4,
        "spaceAfter": 6,
        "firstLineIndentChars": 0,
        "align": "left",
        "margins": "moderate",
        "headerFill": "#F1F5F9",
        "headerFontColor": "#0F172A",
        "zebraFill": "#F8FAFC",
    },
}


def get_word_app(allow_create: bool = False) -> Any:
    app = attach_word_by_hwnd(_preferred_word_hwnd)
    if app is not None:
        return app
    if allow_create and win32com is not None:
        app = win32com.client.DispatchEx("Word.Application")
        app.Visible = True
        return app
    raise OfficeBridgeError("未检测到正在运行的 Word 实例，请先打开一个文档。")


def _apply_font_and_paragraph_format(rng: Any, params: dict[str, Any]) -> None:
    if params.get("style"):
        style_key = str(params["style"]).lower().strip()
        if style_key in WD_STYLE_MAP:
            try:
                rng.Style = WD_STYLE_MAP[style_key]
            except Exception:
                pass
    if params.get("fontName"):
        fname = str(params["fontName"])
        rng.Font.Name = fname
        try:
            rng.Font.NameFarEast = fname
        except Exception:
            pass
    if params.get("fontSize") is not None:
        rng.Font.Size = float(params["fontSize"])
    if params.get("bold") is not None:
        rng.Font.Bold = 1 if params["bold"] else 0
    if params.get("italic") is not None:
        rng.Font.Italic = 1 if params["italic"] else 0
    if params.get("underline") is not None:
        rng.Font.Underline = 1 if params["underline"] else 0
    if params.get("fontColor"):
        rng.Font.Color = hex_to_bgr_int(str(params["fontColor"]))

    pf = rng.ParagraphFormat
    if params.get("align"):
        align_val = WD_ALIGN_MAP.get(str(params["align"]).lower().strip())
        if align_val is not None:
            pf.Alignment = align_val
    if params.get("lineSpacing") is not None:
        ls = float(params["lineSpacing"])
        if ls > 0:
            if ls <= 5.0:
                pf.LineSpacingRule = WD_LINE_SPACE_MULTIPLE
                pf.LineSpacing = ls * 12.0
            else:
                pf.LineSpacingRule = WD_LINE_SPACE_EXACTLY
                pf.LineSpacing = ls
    if params.get("spaceBefore") is not None:
        pf.SpaceBefore = float(params["spaceBefore"])
    if params.get("spaceAfter") is not None:
        pf.SpaceAfter = float(params["spaceAfter"])
    if params.get("firstLineIndentChars") is not None:
        chars = float(params["firstLineIndentChars"])
        try:
            pf.CharacterUnitFirstLineIndent = chars
        except Exception:
            fsize = float(params.get("fontSize") or 12)
            pf.FirstLineIndent = chars * fsize
    elif params.get("firstLineIndent") is not None:
        pf.FirstLineIndent = float(params["firstLineIndent"])

    list_type = str(params.get("listType") or "").lower().strip()
    if list_type == "bullet":
        try:
            rng.ListFormat.ApplyBulletDefault()
        except Exception:
            pass
    elif list_type == "number":
        try:
            rng.ListFormat.ApplyNumberDefault()
        except Exception:
            pass
    elif list_type == "none":
        try:
            rng.ListFormat.RemoveNumbers()
        except Exception:
            pass


def strip_cell_marker(raw: str) -> str:
    """Remove only trailing Word cell-end marker (\\r\\x07 or \\x07) while preserving exact char offsets."""
    if raw.endswith("\r\x07"):
        return raw[:-2]
    if raw.endswith("\x07"):
        return raw[:-1]
    return raw


def clean_cell_text(raw: str) -> str:
    """Clean Word table cell text for human/LLM preview."""
    text = strip_cell_marker(str(raw or ""))
    if text.endswith("\r"):
        text = text[:-1]
    return text.replace("\x0b", "\n").replace("\r", "\n")


def format_cursor_marker(text: str, start_offset: int, end_offset: int) -> str:
    """Insert │ for collapsed cursor or wrap selection in 【...】; display breaks as ↵."""
    n = len(text)
    s = max(0, min(n, int(start_offset)))
    e = max(s, min(n, int(end_offset)))

    def _vis(seg: str) -> str:
        return seg.replace("\r", "↵").replace("\x0b", "↵").replace("\x07", "")

    if s == e:
        return f"{_vis(text[:s])}│{_vis(text[s:])}"
    return f"{_vis(text[:s])}【{_vis(text[s:e])}】{_vis(text[e:])}"


def detect_paper_name(width_cm: float, height_cm: float) -> str:
    """Match paper dimensions (portrait or landscape) against common ISO/US paper sizes."""
    w = float(width_cm)
    h = float(height_cm)
    for name, (pw, ph) in PAPER_SIZES_CM.items():
        if (abs(w - pw) <= 0.4 and abs(h - ph) <= 0.4) or (abs(w - ph) <= 0.4 and abs(h - pw) <= 0.4):
            return name.upper()
    return f"{w:.1f}x{h:.1f}cm"


def _safe_info_int(sel: Any, info_id: int, default: int = 0) -> int:
    try:
        val = sel.Information(info_id)
        return int(val) if val is not None else default
    except Exception:
        return default


def _get_active_table_info(doc: Any, sel: Any) -> tuple[bool, Optional[dict[str, Any]]]:
    try:
        in_table = bool(sel.Information(WD_WITH_IN_TABLE))
    except Exception:
        return False, None
    if not in_table:
        return False, None

    total_tables = 0
    try:
        total_tables = int(doc.Tables.Count)
    except Exception:
        total_tables = 0

    sel_start = int(getattr(sel, "Start", 0) or 0)
    sel_end = int(getattr(sel, "End", sel_start) or sel_start)

    target_idx = 0
    target_tbl = None
    best_span: Optional[int] = None
    for idx in range(1, total_tables + 1):
        try:
            tbl = doc.Tables(idx)
            t_start = int(tbl.Range.Start)
            t_end = int(tbl.Range.End)
            if t_start <= sel_start <= t_end:
                span = t_end - t_start
                if best_span is None or span < best_span:
                    best_span = span
                    target_idx = idx
                    target_tbl = tbl
        except Exception:
            continue

    row_count = 0
    col_count = 0
    if target_tbl is not None:
        try:
            row_count = int(target_tbl.Rows.Count)
        except Exception:
            pass
        try:
            col_count = int(target_tbl.Columns.Count)
        except Exception:
            pass
    if row_count <= 0:
        row_count = _safe_info_int(sel, WD_MAX_ROWS, 0)
    if col_count <= 0:
        col_count = _safe_info_int(sel, WD_MAX_COLS, 0)

    start_row = _safe_info_int(sel, WD_START_ROW, 0)
    end_row = _safe_info_int(sel, WD_END_ROW, start_row)
    start_col = _safe_info_int(sel, WD_START_COL, 0)
    end_col = _safe_info_int(sel, WD_END_COL, start_col)

    info: dict[str, Any] = {
        "tableIndex": target_idx if target_idx > 0 else 1,
        "rowCount": row_count,
        "colCount": col_count,
        "startRow": start_row,
        "endRow": end_row if end_row > 0 else start_row,
        "startCol": start_col,
        "endCol": end_col if end_col > 0 else start_col,
    }

    sel_cell_count = 0
    try:
        sel_cell_count = int(sel.Cells.Count)
    except Exception:
        sel_cell_count = 0

    is_single_cell = (
        (start_row > 0 and start_row == info["endRow"] and start_col > 0 and start_col == info["endCol"])
        or sel_cell_count == 1
    )
    if is_single_cell:
        cell = None
        if sel_cell_count >= 1:
            try:
                cell = sel.Cells(1)
            except Exception:
                cell = None
        if cell is None and target_tbl is not None and start_row > 0 and start_col > 0:
            try:
                cell = target_tbl.Cell(start_row, start_col)
            except Exception:
                cell = None
        if cell is not None:
            try:
                cell_start = int(cell.Range.Start)
                raw_cell = str(cell.Range.Text or "")
                body_cell = strip_cell_marker(raw_cell)
                rel_start = max(0, min(len(body_cell), sel_start - cell_start))
                rel_end = max(rel_start, min(len(body_cell), sel_end - cell_start))
                info["cellText"] = clean_cell_text(raw_cell)[:1200]
                info["cellCursorOffset"] = rel_start
                info["cellCursorEndOffset"] = rel_end
                info["cellTextWithCursor"] = format_cursor_marker(body_cell, rel_start, rel_end)[:1200]
            except Exception:
                pass

    return True, info


def _collect_tables_preview(
    doc: Any,
    max_tables: int = 8,
    max_rows: int = 12,
    max_cols: int = 10,
) -> list[dict[str, Any]]:
    previews: list[dict[str, Any]] = []
    try:
        total = int(doc.Tables.Count)
    except Exception:
        return previews
    for t_idx in range(1, min(total, max_tables) + 1):
        try:
            tbl = doc.Tables(t_idx)
            r_cnt = int(tbl.Rows.Count)
            c_cnt = int(tbl.Columns.Count)
            uniform = bool(getattr(tbl, "Uniform", True))
            allow_break: Optional[bool] = None
            try:
                raw_ab = tbl.Rows.AllowBreakAcrossPages
                if raw_ab in (0, 1, -1, True, False):
                    allow_break = bool(int(raw_ab))
            except Exception:
                try:
                    raw_ab = tbl.Rows(1).AllowBreakAcrossPages
                    if raw_ab in (0, 1, -1, True, False):
                        allow_break = bool(int(raw_ab))
                except Exception:
                    allow_break = None
            repeat_header: Optional[bool] = None
            if r_cnt >= 1:
                try:
                    raw_hf = int(tbl.Rows(1).HeadingFormat)
                    if raw_hf in (-1, 1):
                        repeat_header = True
                    elif raw_hf == 0:
                        repeat_header = False
                except Exception:
                    repeat_header = None
            rows_data: list[list[str]] = []
            for r in range(1, min(r_cnt, max_rows) + 1):
                row_vals: list[str] = []
                for c in range(1, min(c_cnt, max_cols) + 1):
                    try:
                        val = clean_cell_text(str(tbl.Cell(r, c).Range.Text or ""))
                        row_vals.append(val.replace("\n", "↵")[:80])
                    except Exception:
                        row_vals.append("[合并]")
                rows_data.append(row_vals)
            previews.append({
                "tableIndex": t_idx,
                "rowCount": r_cnt,
                "colCount": c_cnt,
                "uniform": uniform,
                "allowBreakAcrossPages": allow_break,
                "repeatHeaderRow": repeat_header,
                "previewRows": rows_data,
            })
        except Exception:
            continue
    return previews


def _collect_page_layout(doc: Any) -> Optional[dict[str, Any]]:
    try:
        ps = doc.PageSetup
        w_cm = round(float(ps.PageWidth) / CM_TO_PT, 2)
        h_cm = round(float(ps.PageHeight) / CM_TO_PT, 2)
        orient = "landscape" if int(getattr(ps, "Orientation", 0)) == WD_ORIENT_LANDSCAPE else "portrait"
        columns = 1
        try:
            columns = max(1, int(ps.TextColumns.Count))
        except Exception:
            columns = 1
        margins = {
            "top": round(float(ps.TopMargin) / CM_TO_PT, 2),
            "bottom": round(float(ps.BottomMargin) / CM_TO_PT, 2),
            "left": round(float(ps.LeftMargin) / CM_TO_PT, 2),
            "right": round(float(ps.RightMargin) / CM_TO_PT, 2),
        }
        return {
            "orientation": orient,
            "paperSize": detect_paper_name(w_cm, h_cm),
            "pageWidthCm": w_cm,
            "pageHeightCm": h_cm,
            "columns": columns,
            "marginsCm": margins,
        }
    except Exception:
        return None


def _set_border_item(borders: Any, border_id: int, line_style: int, line_width: Optional[int] = None, color_bgr: Optional[int] = None) -> None:
    b = borders(border_id)
    b.LineStyle = line_style
    if line_width is not None and line_style != WD_LINE_STYLE_NONE:
        b.LineWidth = line_width
    if color_bgr is not None and line_style != WD_LINE_STYLE_NONE:
        b.Color = color_bgr


def _apply_column_widths(table: Any, widths: list[Any], unit_type: int, is_cm: bool) -> None:
    for c_idx, raw_w in enumerate(widths, start=1):
        try:
            num = float(raw_w)
        except (TypeError, ValueError):
            continue
        if num <= 0:
            continue
        target_val = num * CM_TO_PT if is_cm else num
        applied = False
        try:
            col = table.Columns(c_idx)
            col.PreferredWidthType = unit_type
            col.PreferredWidth = target_val
            if is_cm:
                try:
                    col.Width = target_val
                except Exception:
                    pass
            applied = True
        except Exception:
            applied = False
        if not applied:
            try:
                for cell in table.Range.Cells:
                    if int(getattr(cell, "ColumnIndex", 0)) == c_idx:
                        cell.PreferredWidthType = unit_type
                        cell.PreferredWidth = target_val
            except Exception:
                continue


def _format_single_table(table: Any, params: dict[str, Any]) -> None:
    border_style = str(params.get("borderStyle") or "").lower().strip()
    border_color_bgr = hex_to_bgr_int(str(params["borderColor"])) if params.get("borderColor") else None
    try:
        if border_style == "none":
            table.Borders.Enable = False
        elif border_style == "three_line":
            table.Borders.Enable = False
            for bid in (WD_BORDER_LEFT, WD_BORDER_RIGHT, WD_BORDER_VERTICAL, WD_BORDER_HORIZONTAL):
                try:
                    _set_border_item(table.Borders, bid, WD_LINE_STYLE_NONE)
                except Exception:
                    pass
            _set_border_item(table.Borders, WD_BORDER_TOP, WD_LINE_STYLE_SINGLE, WD_LINE_WIDTH_150PT, border_color_bgr)
            _set_border_item(table.Borders, WD_BORDER_BOTTOM, WD_LINE_STYLE_SINGLE, WD_LINE_WIDTH_150PT, border_color_bgr)
            if int(table.Rows.Count) >= 1:
                try:
                    _set_border_item(table.Rows(1).Borders, WD_BORDER_BOTTOM, WD_LINE_STYLE_SINGLE, WD_LINE_WIDTH_075PT, border_color_bgr)
                except Exception:
                    pass
        elif border_style == "all":
            table.Borders.Enable = True
            if border_color_bgr is not None:
                try:
                    table.Borders.OutsideColor = border_color_bgr
                    table.Borders.InsideColor = border_color_bgr
                except Exception:
                    pass
        elif params.get("borders", True):
            table.Borders.Enable = True
            if border_color_bgr is not None:
                try:
                    table.Borders.OutsideColor = border_color_bgr
                    table.Borders.InsideColor = border_color_bgr
                except Exception:
                    pass
        else:
            table.Borders.Enable = False
    except Exception:
        pass

    widths_cm = params.get("columnWidthsCm")
    widths_pct = params.get("columnWidthsPercent")
    has_explicit_widths = bool(
        (isinstance(widths_cm, list) and widths_cm) or (isinstance(widths_pct, list) and widths_pct)
    )
    try:
        if has_explicit_widths:
            table.AutoFitBehavior(WD_AUTOFIT_FIXED)
            if isinstance(widths_cm, list) and widths_cm:
                _apply_column_widths(table, widths_cm, WD_PREFERRED_WIDTH_POINTS, is_cm=True)
            elif isinstance(widths_pct, list) and widths_pct:
                _apply_column_widths(table, widths_pct, WD_PREFERRED_WIDTH_PERCENT, is_cm=False)
        elif params.get("autoFit", True):
            table.AutoFitBehavior(WD_AUTOFIT_WINDOW)
    except Exception:
        pass

    font_name = params.get("fontName")
    font_size = params.get("fontSize")
    header_fill = params.get("headerFillColor") or params.get("headerFill")
    header_font = params.get("headerFontColor")
    zebra_fill = params.get("zebraFillColor") or params.get("zebraFill")
    if str(params.get("style") or "").lower() == "business":
        font_name = font_name or "微软雅黑"
        if font_size is None:
            font_size = 10
        header_fill = header_fill or "#1E3A8A"
        header_font = header_font or "#FFFFFF"
        zebra_fill = zebra_fill or "#F8FAFC"

    try:
        if font_name:
            table.Range.Font.Name = str(font_name)
            try:
                table.Range.Font.NameFarEast = str(font_name)
            except Exception:
                pass
        if font_size is not None:
            table.Range.Font.Size = float(font_size)
    except Exception:
        pass

    row_count = int(table.Rows.Count)
    target_row_indices: Optional[list[int]] = None
    if isinstance(params.get("rowIndices"), list) and params["rowIndices"]:
        parsed_rows: list[int] = []
        for raw_r in params["rowIndices"]:
            try:
                ri = int(raw_r)
                if 1 <= ri <= row_count:
                    parsed_rows.append(ri)
            except (TypeError, ValueError):
                continue
        if parsed_rows:
            target_row_indices = parsed_rows

    if row_count >= 1:
        try:
            hdr_row = table.Rows(1)
            hdr_row.Range.Font.Bold = 1
            if header_fill:
                hdr_row.Shading.BackgroundPatternColor = hex_to_bgr_int(str(header_fill))
            if header_font:
                hdr_row.Range.Font.Color = hex_to_bgr_int(str(header_font))
        except Exception:
            pass

    if zebra_fill and row_count >= 3:
        zebra_bgr = hex_to_bgr_int(str(zebra_fill))
        for r_idx in range(3, row_count + 1, 2):
            try:
                table.Rows(r_idx).Shading.BackgroundPatternColor = zebra_bgr
            except Exception:
                pass

    # Row height
    height_pt: Optional[float] = None
    if params.get("rowHeightPt") is not None:
        height_pt = float(params["rowHeightPt"])
    elif params.get("rowHeightCm") is not None:
        height_pt = float(params["rowHeightCm"]) * CM_TO_PT
    if height_pt is not None and height_pt >= 0:
        h_rule = ROW_HEIGHT_RULE_MAP.get(str(params.get("rowHeightRule", "at_least")).lower().strip(), WD_ROW_HEIGHT_AT_LEAST)
        rows_to_update = target_row_indices if target_row_indices is not None else list(range(1, row_count + 1))
        for r_idx in rows_to_update:
            try:
                r_obj = table.Rows(r_idx)
                r_obj.HeightRule = h_rule
                r_obj.Height = height_pt
            except Exception:
                continue

    # Cross-page row break
    if params.get("allowBreakAcrossPages") is not None:
        ab_val = 1 if params["allowBreakAcrossPages"] else 0
        if target_row_indices is not None:
            for r_idx in target_row_indices:
                try:
                    table.Rows(r_idx).AllowBreakAcrossPages = ab_val
                except Exception:
                    continue
        else:
            applied = False
            try:
                table.Rows.AllowBreakAcrossPages = ab_val
                applied = True
            except Exception:
                applied = False
            if not applied:
                for r_idx in range(1, row_count + 1):
                    try:
                        table.Rows(r_idx).AllowBreakAcrossPages = ab_val
                    except Exception:
                        continue

    # Repeat header rows across pages
    if params.get("repeatHeaderRow") is not None and row_count >= 1:
        hf_val = -1 if params["repeatHeaderRow"] else 0
        hdr_rows = max(1, min(row_count, int(params.get("headerRows") or 1)))
        for r_idx in range(1, hdr_rows + 1):
            try:
                table.Rows(r_idx).HeadingFormat = hf_val
            except Exception:
                continue

    # Horizontal alignment
    if params.get("align"):
        align_val = WD_ALIGN_MAP.get(str(params["align"]).lower().strip())
        if align_val is not None:
            try:
                table.Range.ParagraphFormat.Alignment = align_val
            except Exception:
                pass
    if params.get("headerAlign") and row_count >= 1:
        h_align_val = WD_ALIGN_MAP.get(str(params["headerAlign"]).lower().strip())
        if h_align_val is not None:
            try:
                table.Rows(1).Range.ParagraphFormat.Alignment = h_align_val
            except Exception:
                pass

    # Vertical cell alignment
    if params.get("verticalAlign"):
        v_val = WD_CELL_ALIGN_VERTICAL_MAP.get(str(params["verticalAlign"]).lower().strip())
        if v_val is not None:
            applied = False
            try:
                for cell in table.Range.Cells:
                    cell.VerticalAlignment = v_val
                applied = True
            except Exception:
                applied = False
            if not applied:
                try:
                    c_cnt = int(table.Columns.Count)
                    for r_idx in range(1, row_count + 1):
                        for c_idx in range(1, c_cnt + 1):
                            try:
                                table.Cell(r_idx, c_idx).VerticalAlignment = v_val
                            except Exception:
                                continue
                except Exception:
                    pass

    # Cell padding (cm)
    padding = params.get("cellPaddingCm")
    if isinstance(padding, (int, float)):
        pt_val = max(0.0, float(padding)) * CM_TO_PT
        for attr in ("TopPadding", "BottomPadding", "LeftPadding", "RightPadding"):
            try:
                setattr(table, attr, pt_val)
            except Exception:
                pass
    elif isinstance(padding, dict):
        for key, attr in (("top", "TopPadding"), ("bottom", "BottomPadding"), ("left", "LeftPadding"), ("right", "RightPadding")):
            if padding.get(key) is not None:
                try:
                    setattr(table, attr, max(0.0, float(padding[key])) * CM_TO_PT)
                except Exception:
                    pass


def _apply_page_setup(doc: Any, params: dict[str, Any], sel: Any = None) -> None:
    ps = doc.PageSetup
    section_idx = params.get("sectionIndex")
    if isinstance(section_idx, str) and section_idx.lower().strip() == "current" and sel is not None:
        try:
            ps = sel.Sections(1).PageSetup
        except Exception:
            ps = doc.PageSetup
    elif section_idx is not None:
        try:
            s_idx = int(section_idx)
            if 1 <= s_idx <= int(doc.Sections.Count):
                ps = doc.Sections(s_idx).PageSetup
        except (TypeError, ValueError):
            ps = doc.PageSetup

    orient = str(params.get("orientation") or "").lower().strip()
    paper_key = str(params.get("paperSize") or "").lower().strip()
    w_cm: Optional[float] = None
    h_cm: Optional[float] = None
    if paper_key in PAPER_SIZES_CM:
        w_cm, h_cm = PAPER_SIZES_CM[paper_key]
    if params.get("pageWidthCm") is not None:
        w_cm = float(params["pageWidthCm"])
    if params.get("pageHeightCm") is not None:
        h_cm = float(params["pageHeightCm"])

    if w_cm is not None and h_cm is not None:
        if orient == "landscape" and w_cm < h_cm:
            w_cm, h_cm = h_cm, w_cm
        elif orient == "portrait" and w_cm > h_cm:
            w_cm, h_cm = h_cm, w_cm
        if orient == "landscape":
            ps.Orientation = WD_ORIENT_LANDSCAPE
        elif orient == "portrait":
            ps.Orientation = WD_ORIENT_PORTRAIT
        ps.PageWidth = w_cm * CM_TO_PT
        ps.PageHeight = h_cm * CM_TO_PT
    elif orient == "landscape":
        ps.Orientation = WD_ORIENT_LANDSCAPE
    elif orient == "portrait":
        ps.Orientation = WD_ORIENT_PORTRAIT

    margins = params.get("margins")
    if isinstance(margins, str) and margins.lower().strip() in MARGIN_PRESETS_CM:
        top_cm, bottom_cm, left_cm, right_cm = MARGIN_PRESETS_CM[margins.lower().strip()]
        ps.TopMargin = top_cm * CM_TO_PT
        ps.BottomMargin = bottom_cm * CM_TO_PT
        ps.LeftMargin = left_cm * CM_TO_PT
        ps.RightMargin = right_cm * CM_TO_PT
    for key, attr in (("topCm", "TopMargin"), ("bottomCm", "BottomMargin"), ("leftCm", "LeftMargin"), ("rightCm", "RightMargin")):
        if params.get(key) is not None:
            setattr(ps, attr, float(params[key]) * CM_TO_PT)

    if params.get("columns") is not None:
        cols = max(1, min(4, int(params["columns"])))
        ps.TextColumns.SetCount(cols)
    if params.get("columnSpacingCm") is not None:
        ps.TextColumns.Spacing = max(0.0, float(params["columnSpacingCm"])) * CM_TO_PT
    if params.get("lineBetweenColumns") is not None:
        ps.TextColumns.LineBetween = -1 if params["lineBetweenColumns"] else 0
    if params.get("differentFirstPage") is not None:
        ps.DifferentFirstPageHeaderFooter = -1 if params["differentFirstPage"] else 0

    if params.get("headerText") is not None:
        for s_idx in range(1, int(doc.Sections.Count) + 1):
            hdr = doc.Sections(s_idx).Headers(WD_HEADER_FOOTER_PRIMARY)
            hdr.Range.Text = str(params["headerText"])
            hdr.Range.ParagraphFormat.Alignment = WD_ALIGN_MAP["center"]
            hdr.Range.Font.Size = 9

    if params.get("footerText") is not None:
        for s_idx in range(1, int(doc.Sections.Count) + 1):
            ftr = doc.Sections(s_idx).Footers(WD_HEADER_FOOTER_PRIMARY)
            ftr.Range.Text = str(params["footerText"])
            ftr.Range.ParagraphFormat.Alignment = WD_ALIGN_MAP["center"]
            ftr.Range.Font.Size = 9

    if params.get("addPageNumbers"):
        for s_idx in range(1, int(doc.Sections.Count) + 1):
            ftr = doc.Sections(s_idx).Footers(WD_HEADER_FOOTER_PRIMARY)
            try:
                ftr.PageNumbers.Add(PageNumberAlignment=WD_ALIGN_PAGE_NUMBER_CENTER, FirstPage=True)
            except Exception:
                pass


def get_word_context(app: Any = None, force_full: bool = False) -> dict[str, Any]:
    try:
        wd = app or get_word_app(allow_create=False)
        if int(wd.Documents.Count) == 0:
            return {"app": "word", "connected": False, "reason": "Word 已打开但当前没有活动文档。"}
        doc = wd.ActiveDocument
        sel = wd.Selection
        sel_start = int(sel.Start)
        sel_end = int(sel.End)
        has_selection = sel_end > sel_start
        sel_text = str(sel.Text or "").replace("\r", "\n") if has_selection else ""

        current_paragraph_text = ""
        paragraph_cursor_text = ""
        try:
            if int(sel.Paragraphs.Count) >= 1:
                p_rng = sel.Paragraphs(1).Range
                raw_p = str(p_rng.Text or "")
                current_paragraph_text = raw_p.replace("\r", "").replace("\x07", "").strip()[:600]
                body_p = strip_cell_marker(raw_p)
                if body_p.endswith("\r"):
                    body_p = body_p[:-1]
                p_start = int(p_rng.Start)
                rel_s = max(0, min(len(body_p), sel_start - p_start))
                rel_e = max(rel_s, min(len(body_p), sel_end - p_start))
                paragraph_cursor_text = format_cursor_marker(body_p, rel_s, rel_e)[:600]
        except Exception:
            pass

        in_table, active_table = _get_active_table_info(doc, sel)

        content_end = int(doc.Content.End)
        ctx_start = max(0, sel_start - 300)
        ctx_end = min(content_end, sel_end + 300)
        cursor_context = ""
        try:
            cursor_context = str(doc.Range(ctx_start, ctx_end).Text or "").replace("\r", "\n")
        except Exception:
            cursor_context = sel_text or current_paragraph_text

        para_count = int(doc.Paragraphs.Count)
        table_count = int(doc.Tables.Count)
        section_count = int(doc.Sections.Count)
        doc_name = str(doc.Name)

        cache_sig = (doc_name, content_end, para_count, table_count)
        now = time.monotonic()
        use_cache = (
            not force_full
            and _word_outline_cache["sig"] == cache_sig
            and (now - float(_word_outline_cache["ts"])) < OUTLINE_CACHE_TTL_SEC
        )

        if use_cache:
            page_count = int(_word_outline_cache["pages"])
            word_count = int(_word_outline_cache["words"])
            outline = list(_word_outline_cache["outline"])
            doc_preview = str(_word_outline_cache["preview"])
            tables_preview = list(_word_outline_cache["tablesPreview"])
            page_layout = _word_outline_cache["pageLayout"]
        else:
            try:
                page_count = int(doc.ComputeStatistics(2))
            except Exception:
                page_count = 1
            try:
                word_count = int(doc.ComputeStatistics(0))
            except Exception:
                word_count = len(str(doc.Content.Text or "").strip())

            outline = []
            preview_chunks: list[str] = []
            preview_len = 0
            max_scan = min(para_count, 160)
            for idx in range(1, max_scan + 1):
                try:
                    p = doc.Paragraphs(idx)
                    raw = str(p.Range.Text or "").replace("\r", "").replace("\x07", "").strip()
                    if not raw:
                        continue
                    style_name = ""
                    try:
                        style_name = str(p.Style.NameLocal or "")
                    except Exception:
                        pass
                    is_heading = any(k in style_name.lower() for k in ("heading", "title", "标题"))
                    if len(outline) < 60:
                        outline.append({"index": idx, "style": style_name, "isHeading": is_heading, "text": raw[:160]})
                    if preview_len < 5000:
                        line = f"[P{idx}{f'·{style_name}' if is_heading else ''}] {raw}"
                        preview_chunks.append(line)
                        preview_len += len(line) + 1
                except Exception:
                    continue
            doc_preview = "\n".join(preview_chunks)[:5200]
            tables_preview = _collect_tables_preview(doc)
            page_layout = _collect_page_layout(doc)
            _word_outline_cache.update({
                "sig": cache_sig,
                "ts": now,
                "outline": outline,
                "preview": doc_preview,
                "pages": page_count,
                "words": word_count,
                "tablesPreview": tables_preview,
                "pageLayout": page_layout,
            })

        return {
            "app": "word",
            "connected": True,
            "documentName": doc_name,
            "selectionText": sel_text,
            "hasSelection": has_selection,
            "selectionStart": sel_start,
            "selectionEnd": sel_end,
            "paragraphCount": para_count,
            "tableCount": table_count,
            "sectionCount": section_count,
            "pageCount": page_count,
            "wordCount": word_count,
            "currentParagraphText": current_paragraph_text,
            "paragraphCursorText": paragraph_cursor_text,
            "cursorContext": cursor_context[:1500],
            "documentOutline": outline,
            "documentPreview": doc_preview,
            "inTable": in_table,
            "activeTable": active_table,
            "tablesPreview": tables_preview,
            "pageLayout": page_layout,
        }
    except Exception as err:
        raise wrap_com_error(err, "Word") from err


def restore_word_snapshot(snap: dict[str, Any]) -> str:
    wd = get_word_app(allow_create=False)
    if int(wd.Documents.Count) == 0:
        raise OfficeBridgeError("Word 当前没有打开的文档，无法撤销。")
    doc = wd.ActiveDocument
    if str(doc.Name) != snap.get("documentName"):
        raise OfficeBridgeError(f"当前活动文档不是「{snap.get('documentName')}」，无法撤销。")

    invalidate_word_cache()
    kind = snap.get("kind")
    if kind == "word_range_text":
        start = int(snap["start"])
        end = int(snap["newEnd"])
        old_text = str(snap["oldText"])
        max_end = int(doc.Content.End)
        doc.Range(min(start, max_end), min(end, max_end)).Text = old_text
        return f"已撤销 Word 文档「{doc.Name}」的文本修改"

    if kind == "word_full_text":
        doc.Content.Text = str(snap.get("oldText") or "")
        return f"已恢复 Word 文档「{doc.Name}」的原有全文内容"

    if kind == "word_delete_table":
        target_start = snap.get("tableStart")
        total_tables = int(doc.Tables.Count)
        if target_start is not None:
            for t_idx in range(1, total_tables + 1):
                tbl = doc.Tables(t_idx)
                try:
                    if int(tbl.Range.Start) == int(target_start):
                        tbl.Delete()
                        return "已删除插入的表格"
                except Exception:
                    continue
        idx = int(snap.get("tableIndex") or 0)
        if 1 <= idx <= total_tables:
            doc.Tables(idx).Delete()
        return "已删除插入的表格"

    if kind == "word_delete_comment":
        idx = int(snap["commentIndex"])
        if 1 <= idx <= int(doc.Comments.Count):
            doc.Comments(idx).Delete()
        return "已删除添加的批注"

    if kind == "word_native_undo":
        steps = int(snap.get("steps", 1))
        try:
            doc.Undo(steps)
        except Exception:
            doc.Undo(1)
        return "已回退 Word 排版与格式修改"

    if kind == "word_track_changes":
        old_state = bool(snap.get("oldState", False))
        doc.TrackRevisions = old_state
        try:
            doc.ShowRevisions = old_state
        except Exception:
            pass
        return "已恢复 Word 修订模式原状态"

    return "未知的 Word 撤销快照。"


def execute_word_action(action_type: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    import actions  # noqa: F401
    from action_registry import get_action

    spec = get_action(action_type)
    if spec is None or spec.domain != "word":
        raise OfficeBridgeError(f"未知的 Word 操作类型: {action_type}")
    invalidate_word_cache()
    return spec.handler(action_type, params)
