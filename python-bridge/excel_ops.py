from __future__ import annotations

import datetime
from decimal import Decimal
import re
from typing import Any, Optional
import pywintypes
import win32com.client

from com_attach import attach_excel_by_hwnd


MAX_CONTEXT_ROWS = 200
MAX_CONTEXT_COLS = 30
MAX_SNAPSHOT_CELLS = 5000

XL_COLOR_INDEX_NONE = -4142
XL_ASCENDING = 1
XL_DESCENDING = 2
XL_YES = 1
XL_NO = 2
XL_TOP_TO_BOTTOM = 1
XL_LEFT = -4131
XL_CENTER = -4108
XL_RIGHT = -4152
XL_CONTINUOUS = 1
XL_THIN = 2
XL_SHIFT_UP = -4162
XL_SHIFT_TO_LEFT = -4159
XL_SHIFT_DOWN = -4121
XL_SHIFT_TO_RIGHT = -4161

CHART_TYPE_MAP: dict[str, int] = {
    "column": 51,  # xlColumnClustered
    "bar": 57,     # xlBarClustered
    "line": 4,     # xlLine
    "pie": 5,      # xlPie
    "area": 1,     # xlArea
}

NAMED_COLORS: dict[str, str] = {
    "red": "#FEE2E2",
    "lightred": "#FEE2E2",
    "green": "#DCFCE7",
    "lightgreen": "#DCFCE7",
    "yellow": "#FEF3C7",
    "lightyellow": "#FEF3C7",
    "blue": "#DBEAFE",
    "lightblue": "#DBEAFE",
    "orange": "#FFEDD5",
    "gray": "#F3F4F6",
    "grey": "#F3F4F6",
    "white": "#FFFFFF",
    "black": "#111827",
}


class OfficeBridgeError(Exception):
    """Structured error surfaced clearly to the desktop workbench UI."""


def _is_busy_com_error(err: pywintypes.com_error) -> bool:
    hr = err.hresult if hasattr(err, "hresult") else (err.args[0] if err.args else None)
    return hr in (-2147418111, -2146777998)


def wrap_com_error(err: Exception, app_name: str = "Excel") -> OfficeBridgeError:
    if isinstance(err, OfficeBridgeError):
        return err
    if isinstance(err, pywintypes.com_error):
        if _is_busy_com_error(err):
            return OfficeBridgeError(
                f"{app_name} 当前处于单元格编辑或弹窗阻塞状态，请先按 Enter 或 Esc 退出编辑后再试。"
            )
        return OfficeBridgeError(f"{app_name} COM 调用失败: {err}")
    return OfficeBridgeError(f"{app_name} 操作失败: {err}")


_preferred_excel_hwnd: Optional[int] = None


def set_preferred_excel_hwnd(hwnd: Optional[int]) -> None:
    global _preferred_excel_hwnd
    _preferred_excel_hwnd = hwnd


def get_excel_app(allow_create: bool = False) -> Any:
    app = attach_excel_by_hwnd(_preferred_excel_hwnd)
    if app is not None:
        return app
    if allow_create:
        app = win32com.client.DispatchEx("Excel.Application")
        app.Visible = True
        try:
            app.UserControl = True
        except Exception:
            pass
        return app
    raise OfficeBridgeError("未检测到正在运行的 Excel 实例，请先打开一个工作簿。")


def hex_to_bgr_int(color: str) -> int:
    text = (color or "").strip().lower()
    if text in NAMED_COLORS:
        text = NAMED_COLORS[text]
    if text.startswith("#"):
        text = text[1:]
    if len(text) == 3:
        text = "".join(ch * 2 for ch in text)
    if not re.fullmatch(r"[0-9a-f]{6}", text):
        raise OfficeBridgeError(f"不支持的颜色格式: {color}，请使用 #RRGGBB 格式。")
    r = int(text[0:2], 16)
    g = int(text[2:4], 16)
    b = int(text[4:6], 16)
    return (b << 16) + (g << 8) + r


def normalize_cell_value(val: Any) -> Any:
    if val is None:
        return None
    if isinstance(val, bool):
        return val
    if isinstance(val, (int, float)):
        return val
    if isinstance(val, Decimal):
        return float(val)
    if isinstance(val, (datetime.datetime, datetime.date)):
        if isinstance(val, datetime.datetime):
            if val.hour == 0 and val.minute == 0 and val.second == 0:
                return val.strftime("%Y-%m-%d")
            return val.strftime("%Y-%m-%d %H:%M:%S")
        return val.strftime("%Y-%m-%d")
    if isinstance(val, str):
        return val
    return str(val)


def normalize_matrix(raw: Any, rows: int, cols: int) -> list[list[Any]]:
    if rows <= 0 or cols <= 0:
        return []
    if rows == 1 and cols == 1 and not isinstance(raw, (tuple, list)):
        return [[normalize_cell_value(raw)]]
    if not isinstance(raw, (tuple, list)):
        return [[normalize_cell_value(raw)]]
    matrix: list[list[Any]] = []
    for row in raw:
        if isinstance(row, (tuple, list)):
            matrix.append([normalize_cell_value(cell) for cell in row])
        else:
            matrix.append([normalize_cell_value(row)])
    return matrix


def col_index_to_letter(col_idx: int) -> str:
    result = ""
    n = col_idx
    while n > 0:
        n, rem = divmod(n - 1, 26)
        result = chr(65 + rem) + result
    return result


def build_address(start_row: int, start_col: int, rows: int, cols: int) -> str:
    end_row = start_row + max(rows, 1) - 1
    end_col = start_col + max(cols, 1) - 1
    c1 = col_index_to_letter(start_col)
    c2 = col_index_to_letter(end_col)
    if start_row == end_row and start_col == end_col:
        return f"{c1}{start_row}"
    return f"{c1}{start_row}:{c2}{end_row}"


def _safe_cells_count(rng: Any) -> int:
    try:
        return int(rng.Cells.CountLarge)
    except Exception:
        try:
            return int(rng.Rows.Count) * int(rng.Columns.Count)
        except Exception:
            return 1


def _get_effective_selection(app: Any, ws: Any) -> tuple[Any, str, str, bool, int, int, Optional[str]]:
    """Return bounded selection range so full-column/row selections never hang."""
    note: Optional[str] = None
    try:
        sel = app.Selection
    except Exception:
        sel = None

    # Validate whether selection is a Range (charts/shapes don't have Rows/Columns).
    is_range = False
    if sel is not None:
        try:
            _ = sel.Row
            _ = sel.Column
            is_range = True
        except Exception:
            is_range = False

    if not is_range:
        used = ws.UsedRange
        addr = str(used.Address).replace("$", "")
        note = "当前焦点不在单元格区域（可能选中了图表或形状），已回退为当前工作表已用区域。"
        sel = used
        sel_addr = addr
    else:
        sel_addr = str(sel.Address).replace("$", "")

    # Only read first area when user holds Ctrl for multi-area selection.
    try:
        if int(sel.Areas.Count) > 1:
            sel = sel.Areas(1)
            note = "检测到多个不连续选区，当前优先处理首个选区。"
    except Exception:
        pass

    orig_rows = int(sel.Rows.Count)
    orig_cols = int(sel.Columns.Count)
    total_cells = _safe_cells_count(sel)
    truncated = False

    effective = sel
    if total_cells > 10000:
        try:
            inter = app.Intersect(sel, ws.UsedRange)
            if inter is not None:
                effective = inter
            else:
                effective = sel.Resize(min(orig_rows, 50), min(orig_cols, 20))
            truncated = True
        except Exception:
            effective = sel.Resize(min(orig_rows, 50), min(orig_cols, 20))
            truncated = True

    eff_rows = int(effective.Rows.Count)
    eff_cols = int(effective.Columns.Count)
    if eff_rows > MAX_CONTEXT_ROWS or eff_cols > MAX_CONTEXT_COLS:
        effective = effective.Resize(
            min(eff_rows, MAX_CONTEXT_ROWS),
            min(eff_cols, MAX_CONTEXT_COLS),
        )
        truncated = True

    eff_addr = str(effective.Address).replace("$", "")
    return effective, sel_addr, eff_addr, truncated, orig_rows, orig_cols, note


def get_excel_context(app: Any = None) -> dict[str, Any]:
    try:
        xl = app or get_excel_app(allow_create=False)
        wb = xl.ActiveWorkbook
        if wb is None:
            return {
                "app": "excel",
                "connected": False,
                "reason": "Excel 已打开但当前没有活动工作簿。",
            }
        ws = xl.ActiveSheet
        if ws is None:
            return {
                "app": "excel",
                "connected": False,
                "reason": "当前工作簿没有活动工作表。",
            }

        eff, sel_addr, eff_addr, truncated, orig_rows, orig_cols, note = _get_effective_selection(xl, ws)
        rows = int(eff.Rows.Count)
        cols = int(eff.Columns.Count)
        start_row = int(eff.Row)
        start_col = int(eff.Column)

        values = normalize_matrix(eff.Value, rows, cols)
        raw_formulas = normalize_matrix(eff.Formula, rows, cols)
        has_formula = any(
            isinstance(cell, str) and cell.startswith("=")
            for row in raw_formulas
            for cell in row
        )
        formulas = raw_formulas if has_formula else None

        # Detect header row right above or at row 1 for AI column comprehension.
        header_row: Optional[list[Any]] = None
        if start_row > 1:
            try:
                top_row_rng = ws.Range(
                    ws.Cells(1, start_col),
                    ws.Cells(1, start_col + cols - 1),
                )
                header_row = normalize_matrix(top_row_rng.Value, 1, cols)[0]
            except Exception:
                header_row = None

        sheet_names: list[str] = []
        try:
            for idx in range(1, int(wb.Worksheets.Count) + 1):
                sheet_names.append(str(wb.Worksheets(idx).Name))
        except Exception:
            sheet_names = [str(ws.Name)]

        used_addr = str(ws.UsedRange.Address).replace("$", "")

        return {
            "app": "excel",
            "connected": True,
            "workbookName": str(wb.Name),
            "sheetName": str(ws.Name),
            "sheetNames": sheet_names,
            "selectionAddress": sel_addr,
            "effectiveAddress": eff_addr,
            "usedRangeAddress": used_addr,
            "startRow": start_row,
            "startCol": start_col,
            "rowCount": rows,
            "colCount": cols,
            "originalRowCount": orig_rows,
            "originalColCount": orig_cols,
            "truncated": truncated,
            "values": values,
            "formulas": formulas,
            "headerRow": header_row,
            "note": note,
        }
    except Exception as err:
        raise wrap_com_error(err, "Excel") from err


def resolve_target_range(
    xl: Any,
    ws: Any,
    range_ref: Optional[str],
    default_rows: Optional[int] = None,
    default_cols: Optional[int] = None,
) -> tuple[Any, Any]:
    """Resolve sheet + range from semantic aliases or A1 references."""
    target_ws = ws
    ref = (range_ref or "SELECTION").strip()

    if "!" in ref and not ref.upper().startswith("SELECTION"):
        sheet_part, addr_part = ref.split("!", 1)
        sheet_clean = sheet_part.strip().strip("'")
        try:
            target_ws = xl.ActiveWorkbook.Worksheets(sheet_clean)
            ref = addr_part.strip()
        except Exception as err:
            raise OfficeBridgeError(f"找不到工作表: {sheet_clean}") from err

    eff_sel, _, _, _, _, _, _ = _get_effective_selection(xl, target_ws)
    upper = ref.upper()

    if upper in ("", "SELECTION"):
        rng = eff_sel
    elif upper == "USED_RANGE":
        rng = target_ws.UsedRange
    elif upper == "RIGHT_OF_SELECTION":
        sr = int(eff_sel.Row)
        sc = int(eff_sel.Column) + int(eff_sel.Columns.Count)
        rc = default_rows or int(eff_sel.Rows.Count)
        cc = default_cols or 1
        rng = target_ws.Range(
            target_ws.Cells(sr, sc),
            target_ws.Cells(sr + rc - 1, sc + cc - 1),
        )
        return target_ws, rng
    elif upper == "BELOW_SELECTION":
        sr = int(eff_sel.Row) + int(eff_sel.Rows.Count)
        sc = int(eff_sel.Column)
        rc = default_rows or 1
        cc = default_cols or int(eff_sel.Columns.Count)
        rng = target_ws.Range(
            target_ws.Cells(sr, sc),
            target_ws.Cells(sr + rc - 1, sc + cc - 1),
        )
        return target_ws, rng
    else:
        try:
            rng = target_ws.Range(ref)
        except Exception as err:
            raise OfficeBridgeError(f"无效的单元格区域地址: {range_ref}") from err

    if default_rows is not None and default_cols is not None:
        # When writing a matrix, anchor at top-left of target range and resize to matrix dimensions
        # unless target already matches or caller specified a single anchor cell.
        cur_rows = int(rng.Rows.Count)
        cur_cols = int(rng.Columns.Count)
        if cur_rows != default_rows or cur_cols != default_cols:
            rng = target_ws.Cells(int(rng.Row), int(rng.Column)).Resize(default_rows, default_cols)

    return target_ws, rng


def capture_range_snapshot(ws: Any, rng: Any) -> dict[str, Any]:
    cell_count = _safe_cells_count(rng)
    sheet_name = str(ws.Name)
    address = str(rng.Address).replace("$", "")
    if cell_count > MAX_SNAPSHOT_CELLS:
        return {
            "kind": "noop",
            "reason": f"区域 {address} 包含 {cell_count} 个单元格，超出精确撤销快照上限（{MAX_SNAPSHOT_CELLS}）。",
        }

    rows = int(rng.Rows.Count)
    cols = int(rng.Columns.Count)
    raw_formulas = rng.Formula
    formulas_matrix = normalize_matrix(raw_formulas, rows, cols)

    styles: list[list[dict[str, Any]]] = []
    for r in range(1, rows + 1):
        row_styles: list[dict[str, Any]] = []
        for c in range(1, cols + 1):
            cell = rng.Cells(r, c)
            try:
                interior_ci = int(cell.Interior.ColorIndex)
            except Exception:
                interior_ci = XL_COLOR_INDEX_NONE
            try:
                interior_color = int(cell.Interior.Color)
            except Exception:
                interior_color = None
            try:
                font_color = int(cell.Font.Color)
            except Exception:
                font_color = None
            try:
                bold = bool(cell.Font.Bold)
            except Exception:
                bold = False
            try:
                italic = bool(cell.Font.Italic)
            except Exception:
                italic = False
            try:
                num_fmt = str(cell.NumberFormat)
            except Exception:
                num_fmt = "General"
            row_styles.append(
                {
                    "interiorColorIndex": interior_ci,
                    "interiorColor": interior_color,
                    "fontColor": font_color,
                    "bold": bold,
                    "italic": italic,
                    "numberFormat": num_fmt,
                }
            )
        styles.append(row_styles)

    return {
        "kind": "excel_range",
        "sheetName": sheet_name,
        "address": address,
        "formulas": formulas_matrix,
        "styles": styles,
    }


def restore_excel_snapshot(snap: dict[str, Any]) -> str:
    kind = snap.get("kind")
    if kind == "noop":
        return snap.get("reason") or "跳过未记录快照的变更。"

    xl = get_excel_app(allow_create=False)
    wb = xl.ActiveWorkbook
    if wb is None:
        raise OfficeBridgeError("当前没有打开的工作簿，无法撤销。")

    prev_updating = xl.ScreenUpdating
    prev_alerts = xl.DisplayAlerts
    try:
        xl.ScreenUpdating = False
        if kind == "excel_range":
            ws = wb.Worksheets(snap["sheetName"])
            rng = ws.Range(snap["address"])
            formulas = snap["formulas"]
            if formulas:
                # Convert None back to empty for COM assignment
                com_matrix = tuple(
                    tuple("" if v is None else v for v in row)
                    for row in formulas
                )
                if len(com_matrix) == 1 and len(com_matrix[0]) == 1:
                    rng.Formula = com_matrix[0][0]
                else:
                    rng.Formula = com_matrix
            styles = snap.get("styles") or []
            for r_idx, row_styles in enumerate(styles, start=1):
                for c_idx, st in enumerate(row_styles, start=1):
                    cell = rng.Cells(r_idx, c_idx)
                    if st.get("interiorColorIndex") == XL_COLOR_INDEX_NONE:
                        cell.Interior.ColorIndex = XL_COLOR_INDEX_NONE
                    elif st.get("interiorColor") is not None:
                        cell.Interior.Color = st["interiorColor"]
                    if st.get("fontColor") is not None:
                        cell.Font.Color = st["fontColor"]
                    cell.Font.Bold = bool(st.get("bold", False))
                    cell.Font.Italic = bool(st.get("italic", False))
                    if st.get("numberFormat"):
                        try:
                            cell.NumberFormat = st["numberFormat"]
                        except Exception:
                            pass
            return f"已恢复 {snap['sheetName']}!{snap['address']} 的数据与样式"

        if kind == "excel_usedrange_replace":
            ws = wb.Worksheets(snap["sheetName"])
            ws.UsedRange.ClearContents()
            if snap.get("address") and snap.get("formulas"):
                rng = ws.Range(snap["address"])
                com_matrix = tuple(
                    tuple("" if v is None else v for v in row)
                    for row in snap["formulas"]
                )
                if len(com_matrix) == 1 and len(com_matrix[0]) == 1:
                    rng.Formula = com_matrix[0][0]
                else:
                    rng.Formula = com_matrix
            return f"已恢复工作表 {snap['sheetName']} 的原有内容"

        if kind == "excel_delete_sheet":
            xl.DisplayAlerts = False
            ws = wb.Worksheets(snap["sheetName"])
            ws.Delete()
            return f"已删除新建工作表 {snap['sheetName']}"

        if kind == "excel_delete_chart":
            ws = wb.Worksheets(snap["sheetName"])
            ws.ChartObjects(snap["chartName"]).Delete()
            return f"已删除图表 {snap['chartName']}"

        return "未知的 Excel 撤销快照类型。"
    finally:
        xl.DisplayAlerts = prev_alerts
        xl.ScreenUpdating = prev_updating


def _parse_number(val: Any) -> Optional[float]:
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        return float(val)
    if isinstance(val, str):
        cleaned = val.strip().replace(",", "").replace("¥", "").replace("$", "").replace("%", "")
        if not cleaned:
            return None
        try:
            num = float(cleaned)
            if "%" in val:
                return num / 100.0
            return num
        except ValueError:
            return None
    return None


def _matches_condition(
    val: Any,
    operator: str,
    threshold: Any,
    avg: Optional[float],
    counts: dict[str, int],
) -> bool:
    op = (operator or "").lower().strip()
    if op == "empty":
        return val is None or (isinstance(val, str) and val.strip() == "")
    if op == "duplicate":
        if val is None or (isinstance(val, str) and val.strip() == ""):
            return False
        return counts.get(str(val), 0) > 1
    if op in ("above_avg", "below_avg"):
        num = _parse_number(val)
        if num is None or avg is None:
            return False
        return num > avg if op == "above_avg" else num < avg
    if op == "contains":
        if val is None or threshold is None:
            return False
        return str(threshold).lower() in str(val).lower()

    num_val = _parse_number(val)
    num_th = _parse_number(threshold)
    if op in ("gt", "lt", "gte", "lte"):
        if num_val is None or num_th is None:
            return False
        if op == "gt":
            return num_val > num_th
        if op == "lt":
            return num_val < num_th
        if op == "gte":
            return num_val >= num_th
        if op == "lte":
            return num_val <= num_th
    if op in ("eq", "neq"):
        if num_val is not None and num_th is not None:
            res = abs(num_val - num_th) < 1e-9
        else:
            res = str(val or "").strip() == str(threshold or "").strip()
        return res if op == "eq" else not res
    return False


def execute_excel_action(action_type: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    try:
        xl = get_excel_app(allow_create=False)
        wb = xl.ActiveWorkbook
        if wb is None:
            raise OfficeBridgeError("Excel 当前没有活动工作簿。")
        ws = xl.ActiveSheet
        prev_updating = xl.ScreenUpdating
        xl.ScreenUpdating = False
        snapshots: list[dict[str, Any]] = []

        try:
            if action_type == "excel.write_values":
                values = params.get("values")
                if not isinstance(values, list) or not values:
                    raise OfficeBridgeError("excel.write_values 需要非空的二维数组 values。")
                # Ensure 2D list
                matrix: list[list[Any]] = [
                    row if isinstance(row, list) else [row] for row in values
                ]
                max_cols = max(len(r) for r in matrix)
                padded = [
                    [("" if cell is None else cell) for cell in (r + [None] * (max_cols - len(r)))]
                    for r in matrix
                ]
                target_ws, rng = resolve_target_range(
                    xl, ws, params.get("range"), len(padded), max_cols
                )
                snapshots.append(capture_range_snapshot(target_ws, rng))
                com_tuple = tuple(tuple(r) for r in padded)
                if len(padded) == 1 and max_cols == 1:
                    rng.Value = padded[0][0]
                else:
                    rng.Value = com_tuple
                addr = str(rng.Address).replace("$", "")
                return f"已向 {target_ws.Name}!{addr} 写入 {len(padded)}×{max_cols} 单元格数据", snapshots

            if action_type == "excel.write_formulas":
                formulas = params.get("formulas")
                single_formula = params.get("formula")
                if formulas is not None:
                    if not isinstance(formulas, list) or not formulas:
                        raise OfficeBridgeError("excel.write_formulas 的 formulas 必须是非空数组。")
                    # Normalize 1D list of strings into single-column 2D matrix by default
                    if all(not isinstance(item, list) for item in formulas):
                        matrix = [[str(item)] for item in formulas]
                    else:
                        matrix = [
                            [str(c) for c in (r if isinstance(r, list) else [r])]
                            for r in formulas
                        ]
                    max_cols = max(len(r) for r in matrix)
                    padded = [
                        [c for c in (r + [""] * (max_cols - len(r)))]
                        for r in matrix
                    ]
                    target_ws, rng = resolve_target_range(
                        xl, ws, params.get("range"), len(padded), max_cols
                    )
                    snapshots.append(capture_range_snapshot(target_ws, rng))
                    if len(padded) == 1 and max_cols == 1:
                        rng.Formula = padded[0][0]
                    else:
                        rng.Formula = tuple(tuple(r) for r in padded)
                elif single_formula:
                    target_ws, rng = resolve_target_range(xl, ws, params.get("range"))
                    snapshots.append(capture_range_snapshot(target_ws, rng))
                    rng.Formula = str(single_formula)
                else:
                    raise OfficeBridgeError("excel.write_formulas 需要提供 formulas 或 formula。")

                if params.get("numberFormat"):
                    rng.NumberFormat = str(params["numberFormat"])
                addr = str(rng.Address).replace("$", "")
                sample_val = normalize_cell_value(rng.Cells(1, 1).Value)
                return (
                    f"已向 {target_ws.Name}!{addr} 写入公式（首格计算结果：{sample_val}）",
                    snapshots,
                )

            if action_type == "excel.format_range":
                target_ws, rng = resolve_target_range(xl, ws, params.get("range"))
                snapshots.append(capture_range_snapshot(target_ws, rng))

                if params.get("fillColor"):
                    rng.Interior.Color = hex_to_bgr_int(str(params["fillColor"]))
                if params.get("clearFill"):
                    rng.Interior.ColorIndex = XL_COLOR_INDEX_NONE
                if params.get("fontColor"):
                    rng.Font.Color = hex_to_bgr_int(str(params["fontColor"]))
                if params.get("bold") is not None:
                    rng.Font.Bold = bool(params["bold"])
                if params.get("italic") is not None:
                    rng.Font.Italic = bool(params["italic"])
                if params.get("fontSize") is not None:
                    rng.Font.Size = float(params["fontSize"])
                if params.get("fontName"):
                    rng.Font.Name = str(params["fontName"])
                if params.get("numberFormat"):
                    rng.NumberFormat = str(params["numberFormat"])
                if params.get("align"):
                    align_map = {"left": XL_LEFT, "center": XL_CENTER, "right": XL_RIGHT}
                    align_val = align_map.get(str(params["align"]).lower())
                    if align_val is not None:
                        rng.HorizontalAlignment = align_val
                if params.get("borders"):
                    rng.Borders.LineStyle = XL_CONTINUOUS
                    rng.Borders.Weight = XL_THIN
                if params.get("autoFit"):
                    rng.EntireColumn.AutoFit()

                addr = str(rng.Address).replace("$", "")
                return f"已设置 {target_ws.Name}!{addr} 的格式样式", snapshots

            if action_type == "excel.conditional_highlight":
                target_ws, rng = resolve_target_range(xl, ws, params.get("range"))
                snapshots.append(capture_range_snapshot(target_ws, rng))
                rows = int(rng.Rows.Count)
                cols = int(rng.Columns.Count)
                matrix = normalize_matrix(rng.Value, rows, cols)

                operator = str(params.get("operator", "gt"))
                threshold = params.get("value")
                fill_color = params.get("fillColor", "#FEE2E2")
                font_color = params.get("fontColor")
                bold = params.get("bold")

                # Precompute average and frequency counts
                nums: list[float] = []
                counts: dict[str, int] = {}
                for r in matrix:
                    for cell in r:
                        n = _parse_number(cell)
                        if n is not None:
                            nums.append(n)
                        if cell is not None and str(cell).strip() != "":
                            key = str(cell)
                            counts[key] = counts.get(key, 0) + 1
                avg = sum(nums) / len(nums) if nums else None

                bgr_fill = hex_to_bgr_int(str(fill_color)) if fill_color else None
                bgr_font = hex_to_bgr_int(str(font_color)) if font_color else None

                matched = 0
                for r_idx in range(rows):
                    for c_idx in range(cols):
                        if _matches_condition(matrix[r_idx][c_idx], operator, threshold, avg, counts):
                            cell_obj = rng.Cells(r_idx + 1, c_idx + 1)
                            if bgr_fill is not None:
                                cell_obj.Interior.Color = bgr_fill
                            if bgr_font is not None:
                                cell_obj.Font.Color = bgr_font
                            if bold is not None:
                                cell_obj.Font.Bold = bool(bold)
                            matched += 1

                addr = str(rng.Address).replace("$", "")
                return f"已在 {target_ws.Name}!{addr} 中高亮标出 {matched} 个符合条件的单元格", snapshots

            if action_type == "excel.clean_data":
                target_ws, rng = resolve_target_range(xl, ws, params.get("range"))
                snapshots.append(capture_range_snapshot(target_ws, rng))
                ops = params.get("operations") or ["trim"]
                if isinstance(ops, str):
                    ops = [ops]

                rows = int(rng.Rows.Count)
                cols = int(rng.Columns.Count)
                matrix = normalize_matrix(rng.Value, rows, cols)

                find_text = params.get("find")
                replace_with = params.get("replaceWith", "")

                changed_cells = 0
                new_matrix: list[list[Any]] = []
                for row in matrix:
                    new_row: list[Any] = []
                    for val in row:
                        cur = val
                        if isinstance(cur, str):
                            if "remove_newlines" in ops:
                                cur = cur.replace("\r\n", " ").replace("\n", " ").replace("\r", " ")
                            if "trim" in ops:
                                cur = re.sub(r"\s+", " ", cur.strip())
                            if "replace" in ops and find_text is not None:
                                cur = cur.replace(str(find_text), str(replace_with))
                            if "to_number" in ops:
                                parsed = _parse_number(cur)
                                if parsed is not None:
                                    cur = int(parsed) if parsed.is_integer() else parsed
                            if "standardize_date" in ops and isinstance(cur, str):
                                m = re.match(r"^(\d{4})[./年-](\d{1,2})[./月-](\d{1,2})日?$", cur.strip())
                                if m:
                                    cur = f"{int(m.group(1)):04d}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"
                        if cur != val:
                            changed_cells += 1
                        new_row.append(cur)
                    new_matrix.append(new_row)

                removed_dups = 0
                if "deduplicate" in ops and len(new_matrix) > 1:
                    seen: set[tuple[str, ...]] = set()
                    deduped: list[list[Any]] = []
                    for row in new_matrix:
                        sig = tuple("" if c is None else str(c).strip() for c in row)
                        if all(s == "" for s in sig):
                            continue
                        if sig in seen:
                            removed_dups += 1
                        else:
                            seen.add(sig)
                            deduped.append(row)
                    while len(deduped) < len(new_matrix):
                        deduped.append([None] * cols)
                    new_matrix = deduped

                com_tuple = tuple(
                    tuple("" if cell is None else cell for cell in row)
                    for row in new_matrix
                )
                if len(new_matrix) == 1 and cols == 1:
                    rng.Value = "" if new_matrix[0][0] is None else new_matrix[0][0]
                else:
                    rng.Value = com_tuple

                addr = str(rng.Address).replace("$", "")
                extra = f"，移除重复行 {removed_dups} 行" if removed_dups else ""
                return f"已清洗 {target_ws.Name}!{addr}（修改 {changed_cells} 个单元格{extra}）", snapshots

            if action_type == "excel.sort_range":
                target_ws, rng = resolve_target_range(xl, ws, params.get("range"))
                used = target_ws.UsedRange
                snapshots.append(
                    {
                        "kind": "excel_usedrange_replace",
                        "sheetName": str(target_ws.Name),
                        "address": str(used.Address).replace("$", ""),
                        "formulas": normalize_matrix(
                            used.Formula, int(used.Rows.Count), int(used.Columns.Count)
                        ),
                    }
                )
                col_idx = max(1, int(params.get("columnIndex", 1)))
                col_idx = min(col_idx, int(rng.Columns.Count))
                order_str = str(params.get("order", "desc")).lower()
                order = XL_ASCENDING if order_str in ("asc", "ascending") else XL_DESCENDING
                has_header = XL_YES if params.get("hasHeader", True) else XL_NO
                key_cell = rng.Cells(1, col_idx)
                rng.Sort(
                    Key1=key_cell,
                    Order1=order,
                    Header=has_header,
                    OrderCustom=1,
                    MatchCase=False,
                    Orientation=XL_TOP_TO_BOTTOM,
                )
                addr = str(rng.Address).replace("$", "")
                return f"已按第 {col_idx} 列对 {target_ws.Name}!{addr} 完成排序", snapshots

            if action_type == "excel.add_sheet":
                base_name = str(params.get("name") or "AI分析表").strip()[:28] or "AI分析表"
                existing = {str(wb.Worksheets(i).Name) for i in range(1, int(wb.Worksheets.Count) + 1)}
                sheet_name = base_name
                idx = 2
                while sheet_name in existing:
                    sheet_name = f"{base_name}_{idx}"
                    idx += 1
                new_ws = wb.Worksheets.Add(After=wb.Worksheets(wb.Worksheets.Count))
                new_ws.Name = sheet_name
                snapshots.append({"kind": "excel_delete_sheet", "sheetName": sheet_name})

                headers = params.get("headers") or []
                rows_data = params.get("rows") or []
                full_rows: list[list[Any]] = []
                if headers:
                    full_rows.append(list(headers))
                for r in rows_data:
                    full_rows.append(list(r) if isinstance(r, list) else [r])
                if full_rows:
                    max_c = max(len(r) for r in full_rows)
                    padded = [
                        [("" if c is None else c) for c in (r + [None] * (max_c - len(r)))]
                        for r in full_rows
                    ]
                    write_rng = new_ws.Range(new_ws.Cells(1, 1), new_ws.Cells(len(padded), max_c))
                    write_rng.Value = tuple(tuple(r) for r in padded)
                    if headers:
                        hdr_rng = new_ws.Range(new_ws.Cells(1, 1), new_ws.Cells(1, max_c))
                        hdr_rng.Font.Bold = True
                        hdr_rng.Interior.Color = hex_to_bgr_int("#E8F5EE")
                    write_rng.EntireColumn.AutoFit()

                return f"已新建工作表「{sheet_name}」", snapshots

            if action_type == "excel.create_chart":
                target_ws, data_rng = resolve_target_range(xl, ws, params.get("dataRange") or params.get("range"))
                chart_type_key = str(params.get("chartType", "column")).lower()
                chart_type_id = CHART_TYPE_MAP.get(chart_type_key, 51)
                title = str(params.get("title") or "数据分析图表")

                left = float(data_rng.Left) + float(data_rng.Width) + 28.0
                top = float(data_rng.Top)
                width = float(params.get("width", 420))
                height = float(params.get("height", 270))

                chart_obj = target_ws.ChartObjects().Add(left, top, width, height)
                chart = chart_obj.Chart
                chart.ChartType = chart_type_id
                chart.SetSourceData(Source=data_rng)
                chart.HasTitle = True
                chart.ChartTitle.Text = title
                chart_name = str(chart_obj.Name)
                snapshots.append(
                    {
                        "kind": "excel_delete_chart",
                        "sheetName": str(target_ws.Name),
                        "chartName": chart_name,
                    }
                )
                return f"已在 {target_ws.Name} 创建{chart_type_key}图表「{title}」", snapshots

            if action_type == "excel.clear_formatting":
                target_ws, rng = resolve_target_range(xl, ws, params.get("range"))
                snapshots.append(capture_range_snapshot(target_ws, rng))
                rng.Interior.ColorIndex = XL_COLOR_INDEX_NONE
                rng.Font.ColorIndex = -4105  # xlColorIndexAutomatic
                rng.Font.Bold = False
                rng.Font.Italic = False
                try:
                    rng.Borders.LineStyle = XL_COLOR_INDEX_NONE  # xlLineStyleNone
                except Exception:
                    pass
                addr = str(rng.Address).replace("$", "")
                return f"已清除 {target_ws.Name}!{addr} 的填充、字体颜色及边框样式", snapshots

            if action_type == "excel.auto_sum":
                target_ws, rng = resolve_target_range(xl, ws, params.get("range"))
                rows = int(rng.Rows.Count)
                cols = int(rng.Columns.Count)
                start_row = int(rng.Row)
                start_col = int(rng.Column)
                matrix = normalize_matrix(rng.Value, rows, cols)

                has_header = False
                if rows > 1 and matrix:
                    first_row_nums = sum(1 for cell in matrix[0] if _parse_number(cell) is not None)
                    has_header = first_row_nums == 0

                data_start_offset = 1 if has_header else 0
                data_start_row = start_row + data_start_offset
                data_end_row = start_row + rows - 1
                if data_end_row < data_start_row:
                    raise OfficeBridgeError("选区行数不足，无法生成自动合计公式。")

                numeric_col_offsets: list[int] = []
                for c_off in range(cols):
                    if any(_parse_number(matrix[r_off][c_off]) is not None for r_off in range(data_start_offset, rows)):
                        numeric_col_offsets.append(c_off)
                if not numeric_col_offsets:
                    raise OfficeBridgeError("选定区域内未检测到可求和的数值列。")

                add_row_total = bool(params.get("addRowTotal", True))
                add_col_total = bool(params.get("addColTotal", False))
                summary_parts: list[str] = []

                if add_row_total:
                    total_row = start_row + rows
                    row_rng = target_ws.Range(
                        target_ws.Cells(total_row, start_col),
                        target_ws.Cells(total_row, start_col + cols - 1),
                    )
                    snapshots.append(capture_range_snapshot(target_ws, row_rng))
                    row_formulas: list[Any] = []
                    for c_off in range(cols):
                        if c_off in numeric_col_offsets:
                            col_let = col_index_to_letter(start_col + c_off)
                            row_formulas.append(f"=SUM({col_let}{data_start_row}:{col_let}{data_end_row})")
                        elif c_off == 0:
                            row_formulas.append("合计")
                        else:
                            row_formulas.append("")
                    if cols == 1:
                        row_rng.Formula = row_formulas[0]
                    else:
                        row_rng.Formula = (tuple(row_formulas),)
                    row_rng.Font.Bold = True
                    row_rng.Interior.Color = hex_to_bgr_int("#EAF6EF")
                    summary_parts.append(f"下方合计行 {str(row_rng.Address).replace('$', '')}")

                if add_col_total:
                    total_col = start_col + cols
                    col_rng = target_ws.Range(
                        target_ws.Cells(start_row, total_col),
                        target_ws.Cells(start_row + rows - 1, total_col),
                    )
                    snapshots.append(capture_range_snapshot(target_ws, col_rng))
                    first_num_let = col_index_to_letter(start_col + numeric_col_offsets[0])
                    last_num_let = col_index_to_letter(start_col + numeric_col_offsets[-1])
                    col_formulas: list[list[Any]] = []
                    for r_off in range(rows):
                        if has_header and r_off == 0:
                            col_formulas.append(["行合计"])
                        else:
                            r_num = start_row + r_off
                            col_formulas.append([f"=SUM({first_num_let}{r_num}:{last_num_let}{r_num})"])
                    if rows == 1:
                        col_rng.Formula = col_formulas[0][0]
                    else:
                        col_rng.Formula = tuple(tuple(r) for r in col_formulas)
                    col_rng.Font.Bold = True
                    summary_parts.append(f"右侧合计列 {str(col_rng.Address).replace('$', '')}")

                return f"已生成{'与'.join(summary_parts) or '自动合计'}", snapshots

            if action_type in ("excel.insert_rows_cols", "excel.delete_rows_cols"):
                target_ws, rng = resolve_target_range(xl, ws, params.get("range"))
                used = target_ws.UsedRange
                snapshots.append(
                    {
                        "kind": "excel_usedrange_replace",
                        "sheetName": str(target_ws.Name),
                        "address": str(used.Address).replace("$", ""),
                        "formulas": normalize_matrix(
                            used.Formula, int(used.Rows.Count), int(used.Columns.Count)
                        ),
                    }
                )
                target = str(params.get("target", "row")).lower()
                if action_type == "excel.insert_rows_cols":
                    if target == "column":
                        rng.EntireColumn.Insert(Shift=XL_SHIFT_TO_RIGHT)
                        return "已在选区位置插入列", snapshots
                    rng.EntireRow.Insert(Shift=XL_SHIFT_DOWN)
                    return "已在选区位置插入行", snapshots
                else:
                    if target == "column":
                        rng.EntireColumn.Delete(Shift=XL_SHIFT_TO_LEFT)
                        return "已删除选区所在列", snapshots
                    rng.EntireRow.Delete(Shift=XL_SHIFT_UP)
                    return "已删除选区所在行", snapshots

            raise OfficeBridgeError(f"未知的 Excel 操作类型: {action_type}")
        finally:
            xl.ScreenUpdating = prev_updating
    except Exception as err:
        raise wrap_com_error(err, "Excel") from err


def open_demo_excel_workbook() -> dict[str, Any]:
    """Create a rich sample sales workbook in a visible Excel instance for quick trial."""
    try:
        try:
            xl = get_excel_app(allow_create=False)
        except OfficeBridgeError:
            xl = get_excel_app(allow_create=True)

        xl.Visible = True
        try:
            xl.UserControl = True
        except Exception:
            pass
        wb = xl.Workbooks.Add()
        ws = wb.ActiveSheet
        ws.Name = "季度销售明细"

        rows = [
            ["区域", "负责人", "Q1销售额", "Q2销售额", "Q3销售额", "Q4销售额"],
            ["华东", "林晓", 128000, 145000, 139000, 168000],
            ["华北", "周远", 96000, 88000, 102000, 115000],
            ["华南", "陈静", 154000, 162000, 171000, 195000],
            ["西南", "赵明", 64000, 71000, 68000, 79000],
            ["华中", "孙蕾", 82000, 79000, 91000, 98000],
            ["西北", "王磊", 43000, 48000, 52000, 61000],
        ]
        rng = ws.Range("A1:F7")
        rng.Value = tuple(tuple(r) for r in rows)
        hdr = ws.Range("A1:F1")
        hdr.Font.Bold = True
        hdr.Interior.Color = hex_to_bgr_int("#DCFCE7")
        ws.Range("C2:F7").NumberFormat = "#,##0"
        ws.UsedRange.EntireColumn.AutoFit()
        ws.Range("A1:F7").Select()

        return {
            "ok": True,
            "workbookName": str(wb.Name),
            "sheetName": str(ws.Name),
            "selectionAddress": "A1:F7",
        }
    except Exception as err:
        raise wrap_com_error(err, "Excel") from err
