from __future__ import annotations

from typing import Any, Optional

try:
    import win32com.client  # type: ignore
except ImportError:  # pragma: no cover - non-Windows offline tests
    win32com = None  # type: ignore

try:
    from com_attach import attach_excel_by_hwnd
except ImportError:  # pragma: no cover - non-Windows offline tests
    def attach_excel_by_hwnd(_hwnd: Optional[int] = None) -> Any:
        return None

from com_utils import (
    CHART_TYPE_MAP,
    CM_TO_PT,
    MAX_CONTEXT_COLS,
    MAX_CONTEXT_ROWS,
    MAX_SNAPSHOT_CELLS,
    MAX_STYLE_SNAPSHOT_CELLS,
    NAMED_COLORS,
    OfficeBridgeError,
    XL_ASCENDING,
    XL_BOTTOM,
    XL_CENTER,
    XL_COLOR_INDEX_NONE,
    XL_CONTINUOUS,
    XL_DESCENDING,
    XL_DOUBLE,
    XL_LANDSCAPE,
    XL_LEFT,
    XL_MEDIUM,
    XL_NO,
    XL_PART,
    XL_PORTRAIT,
    XL_RIGHT,
    XL_SHIFT_DOWN,
    XL_SHIFT_TO_LEFT,
    XL_SHIFT_TO_RIGHT,
    XL_SHIFT_UP,
    XL_THIN,
    XL_TOP,
    XL_TOP_TO_BOTTOM,
    XL_YES,
    _is_busy_com_error,
    _matches_condition,
    _parse_number,
    build_address,
    col_index_to_letter,
    hex_to_bgr_int,
    normalize_cell_value,
    normalize_matrix,
    wrap_com_error,
)

__all__ = [
    "CHART_TYPE_MAP",
    "CM_TO_PT",
    "MAX_CONTEXT_COLS",
    "MAX_CONTEXT_ROWS",
    "MAX_SNAPSHOT_CELLS",
    "MAX_STYLE_SNAPSHOT_CELLS",
    "NAMED_COLORS",
    "OfficeBridgeError",
    "XL_ASCENDING",
    "XL_BOTTOM",
    "XL_CENTER",
    "XL_COLOR_INDEX_NONE",
    "XL_CONTINUOUS",
    "XL_DESCENDING",
    "XL_DOUBLE",
    "XL_LANDSCAPE",
    "XL_LEFT",
    "XL_MEDIUM",
    "XL_NO",
    "XL_PART",
    "XL_PORTRAIT",
    "XL_RIGHT",
    "XL_SHIFT_DOWN",
    "XL_SHIFT_TO_LEFT",
    "XL_SHIFT_TO_RIGHT",
    "XL_SHIFT_UP",
    "XL_THIN",
    "XL_TOP",
    "XL_TOP_TO_BOTTOM",
    "XL_YES",
    "_is_busy_com_error",
    "_matches_condition",
    "_parse_number",
    "build_address",
    "col_index_to_letter",
    "hex_to_bgr_int",
    "normalize_cell_value",
    "normalize_matrix",
    "wrap_com_error",
    "set_preferred_excel_hwnd",
    "get_excel_app",
    "get_excel_context",
    "resolve_target_range",
    "capture_range_snapshot",
    "restore_excel_snapshot",
    "execute_excel_action",
    "open_demo_excel_workbook",
]

_preferred_excel_hwnd: Optional[int] = None


def set_preferred_excel_hwnd(hwnd: Optional[int]) -> None:
    global _preferred_excel_hwnd
    _preferred_excel_hwnd = hwnd


def get_excel_app(allow_create: bool = False) -> Any:
    app = attach_excel_by_hwnd(_preferred_excel_hwnd)
    if app is not None:
        return app
    if allow_create and win32com is not None:
        app = win32com.client.DispatchEx("Excel.Application")
        app.Visible = True
        try:
            app.UserControl = True
        except Exception:
            pass
        return app
    raise OfficeBridgeError("未检测到正在运行的 Excel 实例，请先打开一个工作簿。")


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
            effective = inter if inter is not None else sel.Resize(min(orig_rows, 50), min(orig_cols, 20))
            truncated = True
        except Exception:
            effective = sel.Resize(min(orig_rows, 50), min(orig_cols, 20))
            truncated = True

    eff_rows = int(effective.Rows.Count)
    eff_cols = int(effective.Columns.Count)
    if eff_rows > MAX_CONTEXT_ROWS or eff_cols > MAX_CONTEXT_COLS:
        effective = effective.Resize(min(eff_rows, MAX_CONTEXT_ROWS), min(eff_cols, MAX_CONTEXT_COLS))
        truncated = True

    eff_addr = str(effective.Address).replace("$", "")
    return effective, sel_addr, eff_addr, truncated, orig_rows, orig_cols, note


def get_excel_context(app: Any = None, force_full: bool = False) -> dict[str, Any]:
    _ = force_full
    try:
        xl = app or get_excel_app(allow_create=False)
        wb = xl.ActiveWorkbook
        if wb is None:
            return {"app": "excel", "connected": False, "reason": "Excel 已打开但当前没有活动工作簿。"}
        ws = xl.ActiveSheet
        if ws is None:
            return {"app": "excel", "connected": False, "reason": "当前工作簿没有活动工作表。"}

        eff, sel_addr, eff_addr, truncated, orig_rows, orig_cols, note = _get_effective_selection(xl, ws)
        rows = int(eff.Rows.Count)
        cols = int(eff.Columns.Count)
        start_row = int(eff.Row)
        start_col = int(eff.Column)

        values = normalize_matrix(eff.Value, rows, cols)
        raw_formulas = normalize_matrix(eff.Formula, rows, cols)
        has_formula = any(isinstance(cell, str) and cell.startswith("=") for row in raw_formulas for cell in row)
        formulas = raw_formulas if has_formula else None

        header_row: Optional[list[Any]] = None
        if start_row > 1:
            try:
                top_row_rng = ws.Range(ws.Cells(1, start_col), ws.Cells(1, start_col + cols - 1))
                header_row = normalize_matrix(top_row_rng.Value, 1, cols)[0]
            except Exception:
                header_row = None

        sheet_names: list[str] = []
        try:
            for idx in range(1, int(wb.Worksheets.Count) + 1):
                sheet_names.append(str(wb.Worksheets(idx).Name))
        except Exception:
            sheet_names = [str(ws.Name)]

        used_rng = ws.UsedRange
        used_addr = str(used_rng.Address).replace("$", "")
        used_start_row = int(used_rng.Row)
        used_start_col = int(used_rng.Column)
        used_rows = int(used_rng.Rows.Count)
        used_cols = int(used_rng.Columns.Count)

        sheet_preview_values: Optional[list[list[Any]]] = None
        if eff_addr != used_addr and used_rows > 0 and used_cols > 0:
            try:
                pr = min(used_rows, 25)
                pc = min(used_cols, 15)
                preview_rng = ws.Range(
                    ws.Cells(used_start_row, used_start_col),
                    ws.Cells(used_start_row + pr - 1, used_start_col + pc - 1),
                )
                sheet_preview_values = normalize_matrix(preview_rng.Value, pr, pc)
            except Exception:
                sheet_preview_values = None

        freeze_panes = False
        try:
            freeze_panes = bool(xl.ActiveWindow.FreezePanes)
        except Exception:
            pass

        page_orientation = "portrait"
        try:
            page_orientation = "landscape" if int(ws.PageSetup.Orientation) == XL_LANDSCAPE else "portrait"
        except Exception:
            pass

        chart_count = 0
        try:
            chart_count = int(ws.ChartObjects().Count)
        except Exception:
            pass

        return {
            "app": "excel",
            "connected": True,
            "workbookName": str(wb.Name),
            "sheetName": str(ws.Name),
            "sheetNames": sheet_names,
            "selectionAddress": sel_addr,
            "effectiveAddress": eff_addr,
            "usedRangeAddress": used_addr,
            "usedStartRow": used_start_row,
            "usedStartCol": used_start_col,
            "usedRowCount": used_rows,
            "usedColCount": used_cols,
            "sheetPreviewValues": sheet_preview_values,
            "freezePanes": freeze_panes,
            "pageOrientation": page_orientation,
            "chartCount": chart_count,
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
    elif upper in ("USED_RANGE", "SHEET", "ALL", "WHOLE_SHEET"):
        rng = target_ws.UsedRange
    elif upper == "RIGHT_OF_SELECTION":
        sr = int(eff_sel.Row)
        sc = int(eff_sel.Column) + int(eff_sel.Columns.Count)
        rc = default_rows or int(eff_sel.Rows.Count)
        cc = default_cols or 1
        return target_ws, target_ws.Range(target_ws.Cells(sr, sc), target_ws.Cells(sr + rc - 1, sc + cc - 1))
    elif upper == "BELOW_SELECTION":
        sr = int(eff_sel.Row) + int(eff_sel.Rows.Count)
        sc = int(eff_sel.Column)
        rc = default_rows or 1
        cc = default_cols or int(eff_sel.Columns.Count)
        return target_ws, target_ws.Range(target_ws.Cells(sr, sc), target_ws.Cells(sr + rc - 1, sc + cc - 1))
    else:
        try:
            rng = target_ws.Range(ref)
        except Exception as err:
            raise OfficeBridgeError(f"无效的单元格区域地址: {range_ref}") from err

    if default_rows is not None and default_cols is not None:
        if int(rng.Rows.Count) != default_rows or int(rng.Columns.Count) != default_cols:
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
    formulas_matrix = normalize_matrix(rng.Formula, rows, cols)

    styles: list[list[dict[str, Any]]] = []
    style_truncated = cell_count > MAX_STYLE_SNAPSHOT_CELLS
    if not style_truncated:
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
                    font_name = str(cell.Font.Name) if cell.Font.Name else None
                except Exception:
                    font_name = None
                try:
                    font_size = float(cell.Font.Size) if cell.Font.Size is not None else None
                except Exception:
                    font_size = None
                try:
                    bold = bool(cell.Font.Bold)
                except Exception:
                    bold = False
                try:
                    italic = bool(cell.Font.Italic)
                except Exception:
                    italic = False
                try:
                    h_align = int(cell.HorizontalAlignment)
                except Exception:
                    h_align = None
                try:
                    v_align = int(cell.VerticalAlignment)
                except Exception:
                    v_align = None
                try:
                    border_style = int(cell.Borders.LineStyle)
                except Exception:
                    border_style = None
                try:
                    num_fmt = str(cell.NumberFormat)
                except Exception:
                    num_fmt = "General"
                row_styles.append({
                    "interiorColorIndex": interior_ci,
                    "interiorColor": interior_color,
                    "fontColor": font_color,
                    "fontName": font_name,
                    "fontSize": font_size,
                    "bold": bold,
                    "italic": italic,
                    "hAlign": h_align,
                    "vAlign": v_align,
                    "borderLineStyle": border_style,
                    "numberFormat": num_fmt,
                })
            styles.append(row_styles)

    return {
        "kind": "excel_range",
        "sheetName": sheet_name,
        "address": address,
        "formulas": formulas_matrix,
        "styles": styles,
        "styleTruncated": style_truncated,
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
                com_matrix = tuple(tuple("" if v is None else v for v in row) for row in formulas)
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
                    if st.get("fontName"):
                        try:
                            cell.Font.Name = st["fontName"]
                        except Exception:
                            pass
                    if st.get("fontSize") is not None:
                        try:
                            cell.Font.Size = st["fontSize"]
                        except Exception:
                            pass
                    cell.Font.Bold = bool(st.get("bold", False))
                    cell.Font.Italic = bool(st.get("italic", False))
                    if st.get("hAlign") is not None:
                        try:
                            cell.HorizontalAlignment = st["hAlign"]
                        except Exception:
                            pass
                    if st.get("vAlign") is not None:
                        try:
                            cell.VerticalAlignment = st["vAlign"]
                        except Exception:
                            pass
                    if st.get("borderLineStyle") is not None:
                        try:
                            cell.Borders.LineStyle = st["borderLineStyle"]
                        except Exception:
                            pass
                    if st.get("numberFormat"):
                        try:
                            cell.NumberFormat = st["numberFormat"]
                        except Exception:
                            pass
            suffix = "（区域较大，仅还原数值与公式）" if snap.get("styleTruncated") else ""
            return f"已恢复 {snap['sheetName']}!{snap['address']} 的数据与样式{suffix}"

        if kind == "excel_usedrange_replace":
            ws = wb.Worksheets(snap["sheetName"])
            ws.UsedRange.ClearContents()
            if snap.get("address") and snap.get("formulas"):
                rng = ws.Range(snap["address"])
                com_matrix = tuple(tuple("" if v is None else v for v in row) for row in snap["formulas"])
                if len(com_matrix) == 1 and len(com_matrix[0]) == 1:
                    rng.Formula = com_matrix[0][0]
                else:
                    rng.Formula = com_matrix
            return f"已恢复工作表 {snap['sheetName']} 的原有内容"

        if kind == "excel_delete_sheet":
            xl.DisplayAlerts = False
            wb.Worksheets(snap["sheetName"]).Delete()
            return f"已删除新建工作表 {snap['sheetName']}"

        if kind == "excel_delete_chart":
            wb.Worksheets(snap["sheetName"]).ChartObjects(snap["chartName"]).Delete()
            return f"已删除图表 {snap['chartName']}"

        if kind == "excel_rename_sheet":
            wb.Worksheets(snap["newName"]).Name = snap["oldName"]
            return f"已将工作表恢复命名为「{snap['oldName']}」"

        return "未知的 Excel 撤销快照类型。"
    finally:
        xl.DisplayAlerts = prev_alerts
        xl.ScreenUpdating = prev_updating


def execute_excel_action(action_type: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    import actions  # noqa: F401 - ensure all actions are registered
    from action_registry import get_action

    spec = get_action(action_type)
    if spec is None or spec.domain != "excel":
        raise OfficeBridgeError(f"未知的 Excel 操作类型: {action_type}")
    return spec.handler(action_type, params)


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
