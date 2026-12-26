from __future__ import annotations

import re
from typing import Any

from action_registry import register_action
from com_utils import (
    CHART_TYPE_MAP,
    CM_TO_PT,
    EXCEL_CVERR_MAP,
    EXCEL_ERROR_CODES,
    MAX_SNAPSHOT_CELLS,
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
    _matches_condition,
    _parse_number,
    col_index_to_letter,
    hex_to_bgr_int,
    normalize_cell_value,
    normalize_matrix,
    sanitize_sheet_name,
)
import excel_ops


SHEET_STYLE_PRESETS: dict[str, dict[str, Any]] = {
    "business": {
        "fontName": "微软雅黑",
        "fontSize": 10.5,
        "headerFill": "#1E3A8A",
        "headerFontColor": "#FFFFFF",
        "zebraColor": "#F8FAFC",
        "borderColor": "#CBD5E1",
        "headerRowHeight": 26,
        "bodyRowHeight": 21,
    },
    "minimal": {
        "fontName": "微软雅黑",
        "fontSize": 10,
        "headerFill": "#F1F5F9",
        "headerFontColor": "#0F172A",
        "zebraColor": "#FFFFFF",
        "borderColor": "#E2E8F0",
        "headerRowHeight": 25,
        "bodyRowHeight": 21,
    },
    "financial": {
        "fontName": "微软雅黑",
        "fontSize": 10,
        "headerFill": "#14532D",
        "headerFontColor": "#FFFFFF",
        "zebraColor": "#F0FDF4",
        "borderColor": "#BBF7D0",
        "headerRowHeight": 26,
        "bodyRowHeight": 21,
    },
    "dark_exec": {
        "fontName": "微软雅黑",
        "fontSize": 10.5,
        "headerFill": "#0F172A",
        "headerFontColor": "#F8FAFC",
        "zebraColor": "#F1F5F9",
        "borderColor": "#94A3B8",
        "headerRowHeight": 28,
        "bodyRowHeight": 22,
    },
}


def _safe_usedrange_snapshot(target_ws: Any) -> dict[str, Any]:
    used = target_ws.UsedRange
    cell_count = excel_ops._safe_cells_count(used)
    address = str(used.Address).replace("$", "")
    if cell_count > MAX_SNAPSHOT_CELLS:
        return {
            "kind": "noop",
            "reason": f"整表区域 {address} 包含 {cell_count} 个单元格，超出精确撤销快照上限（{MAX_SNAPSHOT_CELLS}）。",
        }
    return {
        "kind": "excel_usedrange_replace",
        "sheetName": str(target_ws.Name),
        "address": address,
        "formulas": normalize_matrix(
            used.Formula, int(used.Rows.Count), int(used.Columns.Count)
        ),
    }


def _unique_sheet_name(wb: Any, raw_base: str, fallback: str = "AI分析表") -> str:
    base = sanitize_sheet_name(raw_base, fallback)[:27]
    existing = {str(wb.Worksheets(i).Name) for i in range(1, int(wb.Worksheets.Count) + 1)}
    candidate = base
    idx = 2
    while candidate in existing:
        suffix = f"_{idx}"
        candidate = f"{base[:31 - len(suffix)]}{suffix}"
        idx += 1
    return candidate


def _get_xl_wb_ws() -> tuple[Any, Any, Any]:
    xl = excel_ops.get_excel_app(allow_create=False)
    wb = xl.ActiveWorkbook
    if wb is None:
        raise OfficeBridgeError("Excel 当前没有活动工作簿。")
    ws = xl.ActiveSheet
    return xl, wb, ws


def _with_screen_updating(fn: Any, action_type: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    try:
        xl, wb, ws = _get_xl_wb_ws()
        prev_updating = xl.ScreenUpdating
        xl.ScreenUpdating = False
        try:
            return fn(xl, wb, ws, params)
        finally:
            xl.ScreenUpdating = prev_updating
    except Exception as err:
        raise excel_ops.wrap_com_error(err, "Excel") from err


def _desc_write_values(params: dict[str, Any], rng: str) -> tuple[str, str]:
    vals = params.get("values") or []
    r = len(vals)
    c = max((len(x) if isinstance(x, list) else 1 for x in vals), default=0)
    return f"向 {rng} 写入 {r}×{c} 数据矩阵", "low"


@register_action("excel.write_values", "excel", risk="low", describe=_desc_write_values)
def _act_write_values(_atype: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    def run(xl: Any, _wb: Any, ws: Any, p: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
        values = p.get("values")
        if not isinstance(values, list) or not values:
            raise OfficeBridgeError("excel.write_values 需要非空的二维数组 values。")
        matrix: list[list[Any]] = [row if isinstance(row, list) else [row] for row in values]
        max_cols = max(len(r) for r in matrix)
        padded = [
            [("" if cell is None else cell) for cell in (r + [None] * (max_cols - len(r)))]
            for r in matrix
        ]
        target_ws, rng = excel_ops.resolve_target_range(xl, ws, p.get("range"), len(padded), max_cols)
        snapshots = [excel_ops.capture_range_snapshot(target_ws, rng)]
        if len(padded) == 1 and max_cols == 1:
            rng.Value = padded[0][0]
        else:
            rng.Value = tuple(tuple(r) for r in padded)
        addr = str(rng.Address).replace("$", "")
        return f"已向 {target_ws.Name}!{addr} 写入 {len(padded)}×{max_cols} 单元格数据", snapshots

    return _with_screen_updating(run, _atype, params)


def _desc_write_formulas(params: dict[str, Any], rng: str) -> tuple[str, str]:
    formulas = params.get("formulas")
    single = params.get("formula")
    sample = single or (
        formulas[0][0]
        if isinstance(formulas, list) and formulas and isinstance(formulas[0], list)
        else (formulas[0] if isinstance(formulas, list) and formulas else "")
    )
    return f"向 {rng} 写入公式（示例：{sample}）", "low"


@register_action("excel.write_formulas", "excel", risk="low", describe=_desc_write_formulas)
def _act_write_formulas(_atype: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    def run(xl: Any, _wb: Any, ws: Any, p: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
        formulas = p.get("formulas")
        single_formula = p.get("formula")
        snapshots: list[dict[str, Any]] = []
        if formulas is not None:
            if not isinstance(formulas, list) or not formulas:
                raise OfficeBridgeError("excel.write_formulas 的 formulas 必须是非空数组。")
            if all(not isinstance(item, list) for item in formulas):
                matrix = [[str(item)] for item in formulas]
            else:
                matrix = [[str(c) for c in (r if isinstance(r, list) else [r])] for r in formulas]
            max_cols = max(len(r) for r in matrix)
            padded = [[c for c in (r + [""] * (max_cols - len(r)))] for r in matrix]
            target_ws, rng = excel_ops.resolve_target_range(xl, ws, p.get("range"), len(padded), max_cols)
            snapshots.append(excel_ops.capture_range_snapshot(target_ws, rng))
            if len(padded) == 1 and max_cols == 1:
                rng.Formula = padded[0][0]
            else:
                rng.Formula = tuple(tuple(r) for r in padded)
        elif single_formula:
            target_ws, rng = excel_ops.resolve_target_range(xl, ws, p.get("range"))
            snapshots.append(excel_ops.capture_range_snapshot(target_ws, rng))
            rng.Formula = str(single_formula)
        else:
            raise OfficeBridgeError("excel.write_formulas 需要提供 formulas 或 formula。")
        if p.get("numberFormat"):
            rng.NumberFormat = str(p["numberFormat"])
        addr = str(rng.Address).replace("$", "")
        sample_val = normalize_cell_value(rng.Cells(1, 1).Value)
        return f"已向 {target_ws.Name}!{addr} 写入公式（首格计算结果：{sample_val}）", snapshots

    return _with_screen_updating(run, _atype, params)


def _desc_format_range(params: dict[str, Any], rng: str) -> tuple[str, str]:
    attrs = [
        k
        for k in ("fillColor", "fontColor", "fontName", "fontSize", "bold", "numberFormat", "align", "wrapText", "borders", "autoFit")
        if params.get(k) is not None
    ]
    return f"设置 {rng} 排版样式（{', '.join(attrs) or '格式调整'}）", "low"


@register_action("excel.format_range", "excel", risk="low", describe=_desc_format_range)
def _act_format_range(_atype: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    def run(xl: Any, _wb: Any, ws: Any, p: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
        target_ws, rng = excel_ops.resolve_target_range(xl, ws, p.get("range"))
        snapshots = [excel_ops.capture_range_snapshot(target_ws, rng)]
        if p.get("fillColor"):
            rng.Interior.Color = hex_to_bgr_int(str(p["fillColor"]))
        if p.get("clearFill"):
            rng.Interior.ColorIndex = XL_COLOR_INDEX_NONE
        if p.get("fontColor"):
            rng.Font.Color = hex_to_bgr_int(str(p["fontColor"]))
        if p.get("bold") is not None:
            rng.Font.Bold = bool(p["bold"])
        if p.get("italic") is not None:
            rng.Font.Italic = bool(p["italic"])
        if p.get("fontSize") is not None:
            rng.Font.Size = float(p["fontSize"])
        if p.get("fontName"):
            rng.Font.Name = str(p["fontName"])
        if p.get("numberFormat"):
            rng.NumberFormat = str(p["numberFormat"])
        if p.get("align"):
            align_val = {"left": XL_LEFT, "center": XL_CENTER, "right": XL_RIGHT}.get(str(p["align"]).lower())
            if align_val is not None:
                rng.HorizontalAlignment = align_val
        if p.get("verticalAlign"):
            v_val = {"top": XL_TOP, "center": XL_CENTER, "middle": XL_CENTER, "bottom": XL_BOTTOM}.get(str(p["verticalAlign"]).lower())
            if v_val is not None:
                rng.VerticalAlignment = v_val
        if p.get("wrapText") is not None:
            rng.WrapText = bool(p["wrapText"])
        if p.get("indentLevel") is not None:
            rng.IndentLevel = max(0, int(p["indentLevel"]))
        if p.get("underline") is not None:
            rng.Font.Underline = 2 if p["underline"] else XL_COLOR_INDEX_NONE
        if p.get("strikethrough") is not None:
            rng.Font.Strikethrough = bool(p["strikethrough"])
        if p.get("borders"):
            b_style = str(p.get("borderStyle", "thin")).lower()
            if b_style == "none":
                rng.Borders.LineStyle = XL_COLOR_INDEX_NONE
            else:
                rng.Borders.LineStyle = XL_DOUBLE if b_style == "double" else XL_CONTINUOUS
                rng.Borders.Weight = XL_MEDIUM if b_style == "medium" else XL_THIN
                if p.get("borderColor"):
                    rng.Borders.Color = hex_to_bgr_int(str(p["borderColor"]))
        if p.get("rowHeight") is not None:
            rng.RowHeight = float(p["rowHeight"])
        if p.get("colWidth") is not None:
            rng.ColumnWidth = float(p["colWidth"])
        if p.get("merge") is True:
            rng.Merge()
        elif p.get("merge") is False:
            rng.UnMerge()
        if p.get("autoFit"):
            rng.EntireColumn.AutoFit()
        if p.get("autoFitRows"):
            rng.EntireRow.AutoFit()
        addr = str(rng.Address).replace("$", "")
        return f"已设置 {target_ws.Name}!{addr} 的排版与格式样式", snapshots

    return _with_screen_updating(run, _atype, params)


@register_action(
    "excel.conditional_highlight",
    "excel",
    risk="low",
    describe=lambda p, r: (f"在 {r} 中按条件（{p.get('operator', 'gt')} {p.get('value', '')}）高亮标色", "low"),
)
def _act_conditional_highlight(_atype: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    def run(xl: Any, _wb: Any, ws: Any, p: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
        target_ws, rng = excel_ops.resolve_target_range(xl, ws, p.get("range"))
        snapshots = [excel_ops.capture_range_snapshot(target_ws, rng)]
        rows = int(rng.Rows.Count)
        cols = int(rng.Columns.Count)
        matrix = normalize_matrix(rng.Value, rows, cols)
        operator = str(p.get("operator", "gt"))
        threshold = p.get("value")
        fill_color = p.get("fillColor", "#FEE2E2")
        font_color = p.get("fontColor")
        bold = p.get("bold")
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

    return _with_screen_updating(run, _atype, params)


@register_action(
    "excel.clean_data",
    "excel",
    risk="medium",
    aliases=("excel.remove_duplicates",),
    describe=lambda p, r: (f"对 {r} 执行数据清洗（{', '.join(p.get('operations') or ['trim'])}）", "medium"),
)
def _act_clean_data(atype: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    def run(xl: Any, _wb: Any, ws: Any, p: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
        is_dedup_alias = atype == "excel.remove_duplicates"
        range_arg = p.get("range") or p.get("target") or ("USED_RANGE" if is_dedup_alias else None)
        target_ws, rng = excel_ops.resolve_target_range(xl, ws, range_arg)
        snapshots = [excel_ops.capture_range_snapshot(target_ws, rng)]
        ops = ["deduplicate"] if is_dedup_alias else (p.get("operations") or ["trim"])
        if isinstance(ops, str):
            ops = [ops]
        rows = int(rng.Rows.Count)
        cols = int(rng.Columns.Count)
        matrix = normalize_matrix(rng.Value, rows, cols)
        find_text = p.get("find")
        replace_with = p.get("replaceWith", "")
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
        com_tuple = tuple(tuple("" if cell is None else cell for cell in row) for row in new_matrix)
        if len(new_matrix) == 1 and cols == 1:
            rng.Value = "" if new_matrix[0][0] is None else new_matrix[0][0]
        else:
            rng.Value = com_tuple
        addr = str(rng.Address).replace("$", "")
        extra = f"，移除重复行 {removed_dups} 行" if removed_dups else ""
        return f"已清洗 {target_ws.Name}!{addr}（修改 {changed_cells} 个单元格{extra}）", snapshots

    return _with_screen_updating(run, atype, params)


@register_action(
    "excel.sort_range",
    "excel",
    risk="medium",
    describe=lambda p, r: (f"按第 {p.get('columnIndex', 1)} 列对 {r} 排序（{p.get('order', 'desc')}）", "medium"),
)
def _act_sort_range(_atype: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    def run(xl: Any, _wb: Any, ws: Any, p: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
        target_ws, rng = excel_ops.resolve_target_range(xl, ws, p.get("range"))
        snapshots = [_safe_usedrange_snapshot(target_ws)]
        col_idx = min(max(1, int(p.get("columnIndex", 1))), int(rng.Columns.Count))
        order_str = str(p.get("order", "desc")).lower()
        order = XL_ASCENDING if order_str in ("asc", "ascending") else XL_DESCENDING
        has_header = XL_YES if p.get("hasHeader", True) else XL_NO
        rng.Sort(
            Key1=rng.Cells(1, col_idx),
            Order1=order,
            Header=has_header,
            OrderCustom=1,
            MatchCase=False,
            Orientation=XL_TOP_TO_BOTTOM,
        )
        addr = str(rng.Address).replace("$", "")
        return f"已按第 {col_idx} 列对 {target_ws.Name}!{addr} 完成排序", snapshots

    return _with_screen_updating(run, _atype, params)


@register_action(
    "excel.add_sheet",
    "excel",
    risk="low",
    describe=lambda p, _r: (f"新建工作表「{p.get('name', 'AI分析表')}」", "low"),
)
def _act_add_sheet(_atype: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    def run(_xl: Any, wb: Any, _ws: Any, p: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
        sheet_name = _unique_sheet_name(wb, str(p.get("name") or "AI分析表"))
        new_ws = wb.Worksheets.Add(After=wb.Worksheets(wb.Worksheets.Count))
        new_ws.Name = sheet_name
        snapshots = [{"kind": "excel_delete_sheet", "sheetName": sheet_name}]
        headers = p.get("headers") or []
        rows_data = p.get("rows") or []
        full_rows: list[list[Any]] = []
        if headers:
            full_rows.append(list(headers))
        for r in rows_data:
            full_rows.append(list(r) if isinstance(r, list) else [r])
        if full_rows:
            max_c = max(len(r) for r in full_rows)
            padded = [[("" if c is None else c) for c in (r + [None] * (max_c - len(r)))] for r in full_rows]
            write_rng = new_ws.Range(new_ws.Cells(1, 1), new_ws.Cells(len(padded), max_c))
            write_rng.Value = tuple(tuple(r) for r in padded)
            if headers:
                hdr_rng = new_ws.Range(new_ws.Cells(1, 1), new_ws.Cells(1, max_c))
                hdr_rng.Font.Bold = True
                hdr_rng.Interior.Color = hex_to_bgr_int("#E8F5EE")
            write_rng.EntireColumn.AutoFit()
        return f"已新建工作表「{sheet_name}」", snapshots

    return _with_screen_updating(run, _atype, params)


@register_action(
    "excel.create_chart",
    "excel",
    risk="low",
    describe=lambda p, r: (f"基于 {r} 生成图表「{p.get('title', '数据分析')}」", "low"),
)
def _act_create_chart(_atype: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    def run(xl: Any, _wb: Any, ws: Any, p: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
        target_ws, data_rng = excel_ops.resolve_target_range(xl, ws, p.get("dataRange") or p.get("range"))
        chart_type_key = str(p.get("chartType", "column")).lower()
        chart_type_id = CHART_TYPE_MAP.get(chart_type_key, 51)
        title = str(p.get("title") or "数据分析图表")
        chart_obj = target_ws.ChartObjects().Add(
            float(data_rng.Left) + float(data_rng.Width) + 28.0,
            float(data_rng.Top),
            float(p.get("width", 420)),
            float(p.get("height", 270)),
        )
        chart = chart_obj.Chart
        chart.ChartType = chart_type_id
        chart.SetSourceData(Source=data_rng)
        chart.HasTitle = True
        chart.ChartTitle.Text = title
        snapshots = [{"kind": "excel_delete_chart", "sheetName": str(target_ws.Name), "chartName": str(chart_obj.Name)}]
        return f"已在 {target_ws.Name} 创建{chart_type_key}图表「{title}」", snapshots

    return _with_screen_updating(run, _atype, params)


@register_action(
    "excel.clear_formatting",
    "excel",
    risk="low",
    describe=lambda _p, r: (f"清除 {r} 的背景色、字体颜色与边框格式", "low"),
)
def _act_clear_formatting(_atype: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    def run(xl: Any, _wb: Any, ws: Any, p: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
        target_ws, rng = excel_ops.resolve_target_range(xl, ws, p.get("range"))
        snapshots = [excel_ops.capture_range_snapshot(target_ws, rng)]
        rng.Interior.ColorIndex = XL_COLOR_INDEX_NONE
        rng.Font.ColorIndex = -4105
        rng.Font.Bold = False
        rng.Font.Italic = False
        try:
            rng.Borders.LineStyle = XL_COLOR_INDEX_NONE
        except Exception:
            pass
        addr = str(rng.Address).replace("$", "")
        return f"已清除 {target_ws.Name}!{addr} 的填充、字体颜色及边框样式", snapshots

    return _with_screen_updating(run, _atype, params)


@register_action(
    "excel.auto_sum",
    "excel",
    risk="low",
    describe=lambda _p, r: (f"为 {r} 自动生成动态 SUM 合计公式", "low"),
)
def _act_auto_sum(_atype: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    def run(xl: Any, _wb: Any, ws: Any, p: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
        target_ws, rng = excel_ops.resolve_target_range(xl, ws, p.get("range"))
        rows = int(rng.Rows.Count)
        cols = int(rng.Columns.Count)
        start_row = int(rng.Row)
        start_col = int(rng.Column)
        matrix = normalize_matrix(rng.Value, rows, cols)
        has_header = False
        if rows > 1 and matrix:
            has_header = sum(1 for cell in matrix[0] if _parse_number(cell) is not None) == 0
        data_start_offset = 1 if has_header else 0
        data_start_row = start_row + data_start_offset
        data_end_row = start_row + rows - 1
        if data_end_row < data_start_row:
            raise OfficeBridgeError("选区行数不足，无法生成自动合计公式。")
        numeric_col_offsets = [
            c_off
            for c_off in range(cols)
            if any(_parse_number(matrix[r_off][c_off]) is not None for r_off in range(data_start_offset, rows))
        ]
        if not numeric_col_offsets:
            raise OfficeBridgeError("选定区域内未检测到可求和的数值列。")
        snapshots: list[dict[str, Any]] = []
        summary_parts: list[str] = []
        if bool(p.get("addRowTotal", True)):
            total_row = start_row + rows
            row_rng = target_ws.Range(target_ws.Cells(total_row, start_col), target_ws.Cells(total_row, start_col + cols - 1))
            snapshots.append(excel_ops.capture_range_snapshot(target_ws, row_rng))
            row_formulas: list[Any] = []
            for c_off in range(cols):
                if c_off in numeric_col_offsets:
                    col_let = col_index_to_letter(start_col + c_off)
                    row_formulas.append(f"=SUM({col_let}{data_start_row}:{col_let}{data_end_row})")
                elif c_off == 0:
                    row_formulas.append("合计")
                else:
                    row_formulas.append("")
            row_rng.Formula = row_formulas[0] if cols == 1 else (tuple(row_formulas),)
            row_rng.Font.Bold = True
            row_rng.Interior.Color = hex_to_bgr_int("#EAF6EF")
            summary_parts.append(f"下方合计行 {str(row_rng.Address).replace('$', '')}")
        if bool(p.get("addColTotal", False)):
            total_col = start_col + cols
            col_rng = target_ws.Range(target_ws.Cells(start_row, total_col), target_ws.Cells(start_row + rows - 1, total_col))
            snapshots.append(excel_ops.capture_range_snapshot(target_ws, col_rng))
            first_num_let = col_index_to_letter(start_col + numeric_col_offsets[0])
            last_num_let = col_index_to_letter(start_col + numeric_col_offsets[-1])
            col_formulas = [
                ["行合计"] if has_header and r_off == 0 else [f"=SUM({first_num_let}{start_row + r_off}:{last_num_let}{start_row + r_off})"]
                for r_off in range(rows)
            ]
            col_rng.Formula = col_formulas[0][0] if rows == 1 else tuple(tuple(r) for r in col_formulas)
            col_rng.Font.Bold = True
            summary_parts.append(f"右侧合计列 {str(col_rng.Address).replace('$', '')}")
        return f"已生成{'与'.join(summary_parts) or '自动合计'}", snapshots

    return _with_screen_updating(run, _atype, params)


def _desc_row_col_mod(is_delete: bool):
    def _d(p: dict[str, Any], r: str) -> tuple[str, str]:
        op_word = "删除" if is_delete else "插入"
        target_word = "列" if p.get("target") == "column" else "行"
        return f"在 {r} {op_word}{target_word}", "high" if is_delete else "medium"
    return _d


@register_action("excel.insert_rows_cols", "excel", risk="medium", describe=_desc_row_col_mod(False))
@register_action("excel.delete_rows_cols", "excel", risk="high", describe=_desc_row_col_mod(True))
def _act_insert_delete_rows_cols(atype: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    def run(xl: Any, _wb: Any, ws: Any, p: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
        target_ws, rng = excel_ops.resolve_target_range(xl, ws, p.get("range"))
        snapshots = [_safe_usedrange_snapshot(target_ws)]
        target = str(p.get("target", "row")).lower()
        if atype == "excel.insert_rows_cols":
            if target == "column":
                rng.EntireColumn.Insert(Shift=XL_SHIFT_TO_RIGHT)
                return "已在选区位置插入列", snapshots
            rng.EntireRow.Insert(Shift=XL_SHIFT_DOWN)
            return "已在选区位置插入行", snapshots
        if target == "column":
            rng.EntireColumn.Delete(Shift=XL_SHIFT_TO_LEFT)
            return "已删除选区所在列", snapshots
        rng.EntireRow.Delete(Shift=XL_SHIFT_UP)
        return "已删除选区所在行", snapshots

    return _with_screen_updating(run, atype, params)


@register_action(
    "excel.format_sheet",
    "excel",
    risk="low",
    describe=lambda p, r: (f"对整张工作表（{r}）执行一键排版美化（{p.get('style', 'business')}）", "low"),
)
def _act_format_sheet(_atype: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    def run(xl: Any, _wb: Any, ws: Any, p: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
        target_ws, rng = excel_ops.resolve_target_range(xl, ws, p.get("range") or p.get("target") or "USED_RANGE")
        snapshots = [excel_ops.capture_range_snapshot(target_ws, rng)]
        style_key = str(p.get("style") or "business").lower().strip()
        preset = dict(SHEET_STYLE_PRESETS.get(style_key, SHEET_STYLE_PRESETS["business"]))
        for k in ("fontName", "fontSize", "headerFill", "headerFontColor", "zebraColor", "borderColor", "headerRowHeight", "bodyRowHeight"):
            if p.get(k) is not None:
                preset[k] = p[k]

        rng.Font.Name = str(preset["fontName"])
        rng.Font.Size = float(preset["fontSize"])
        rng.VerticalAlignment = XL_CENTER
        rng.Borders.LineStyle = XL_CONTINUOUS
        rng.Borders.Weight = XL_THIN
        try:
            rng.Borders.Color = hex_to_bgr_int(str(preset["borderColor"]))
        except Exception:
            pass

        rows_n = int(rng.Rows.Count)
        cols_n = int(rng.Columns.Count)
        if rows_n >= 1:
            hdr_rng = rng.Rows(1)
            hdr_rng.Font.Bold = True
            hdr_rng.Font.Color = hex_to_bgr_int(str(preset["headerFontColor"]))
            hdr_rng.Interior.Color = hex_to_bgr_int(str(preset["headerFill"]))
            hdr_rng.HorizontalAlignment = XL_CENTER
            try:
                hdr_rng.RowHeight = float(preset["headerRowHeight"])
            except Exception:
                pass
        if rows_n >= 2:
            body_rng = target_ws.Range(rng.Cells(2, 1), rng.Cells(rows_n, cols_n))
            try:
                body_rng.RowHeight = float(preset["bodyRowHeight"])
            except Exception:
                pass
            zebra_color = preset.get("zebraColor")
            if zebra_color:
                z_bgr = hex_to_bgr_int(str(zebra_color))
                for r_i in range(3, rows_n + 1, 2):
                    try:
                        rng.Rows(r_i).Interior.Color = z_bgr
                    except Exception:
                        pass
        if p.get("numberFormat") and rows_n >= 2:
            matrix = normalize_matrix(rng.Value, rows_n, cols_n)
            for c_i in range(cols_n):
                if any(_parse_number(matrix[r_i][c_i]) is not None for r_i in range(1, rows_n)):
                    try:
                        col_body = target_ws.Range(rng.Cells(2, c_i + 1), rng.Cells(rows_n, c_i + 1))
                        col_body.NumberFormat = str(p["numberFormat"])
                        col_body.HorizontalAlignment = XL_RIGHT
                    except Exception:
                        pass
        if p.get("autoFit", True):
            rng.EntireColumn.AutoFit()
        if p.get("freezeHeader", True):
            try:
                target_ws.Activate()
                xl.ActiveWindow.FreezePanes = False
                target_ws.Cells(int(rng.Row) + 1, int(rng.Column)).Select()
                xl.ActiveWindow.FreezePanes = True
            except Exception:
                pass
        if p.get("autoFilter"):
            try:
                if not target_ws.AutoFilterMode:
                    rng.AutoFilter()
            except Exception:
                pass
        addr = str(rng.Address).replace("$", "")
        return f"已完成整表 {target_ws.Name}!{addr} 一键排版美化（风格：{style_key}）", snapshots

    return _with_screen_updating(run, _atype, params)


@register_action(
    "excel.page_setup",
    "excel",
    risk="low",
    describe=lambda p, _r: (f"配置工作表打印页面排版（方向：{p.get('orientation', '默认')}）", "low"),
)
def _act_page_setup(_atype: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    def run(_xl: Any, wb: Any, ws: Any, p: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
        target_ws = wb.Worksheets(str(p["sheetName"])) if p.get("sheetName") else ws
        ps = target_ws.PageSetup
        orient = str(p.get("orientation") or "").lower().strip()
        if orient == "landscape":
            ps.Orientation = XL_LANDSCAPE
        elif orient == "portrait":
            ps.Orientation = XL_PORTRAIT
        fit_w = p.get("fitToPagesWide")
        fit_h = p.get("fitToPagesTall")
        if fit_w is None and p.get("fitToPageWide"):
            fit_w = 1
            if fit_h is None:
                fit_h = 0
        if fit_w is not None or fit_h is not None:
            ps.Zoom = False
            if fit_w is not None:
                ps.FitToPagesWide = int(fit_w)
            if fit_h is not None:
                ps.FitToPagesTall = False if int(fit_h) == 0 else int(fit_h)
        margins = str(p.get("margins") or "").lower().strip()
        margin_presets = {"normal": (1.9, 1.9, 1.8, 1.8), "narrow": (0.8, 0.8, 0.7, 0.7), "wide": (2.5, 2.5, 2.5, 2.5)}
        if margins in margin_presets:
            t_cm, b_cm, l_cm, r_cm = margin_presets[margins]
            ps.TopMargin = t_cm * CM_TO_PT
            ps.BottomMargin = b_cm * CM_TO_PT
            ps.LeftMargin = l_cm * CM_TO_PT
            ps.RightMargin = r_cm * CM_TO_PT
        gridlines_val = p.get("printGridlines") if p.get("printGridlines") is not None else p.get("gridlines")
        if gridlines_val is not None:
            ps.PrintGridlines = bool(gridlines_val)
        if p.get("centerHorizontally") is not None:
            ps.CenterHorizontally = bool(p["centerHorizontally"])
        if p.get("printTitleRows"):
            ps.PrintTitleRows = str(p["printTitleRows"])
        elif p.get("repeatHeaderRows"):
            ps.PrintTitleRows = "$1:$1"
        if p.get("headerText") is not None:
            ps.CenterHeader = str(p["headerText"])
        if p.get("footerText") is not None:
            ps.CenterFooter = str(p["footerText"])
        return f"已更新工作表「{target_ws.Name}」的打印与页面排版设置", [
            {"kind": "noop", "reason": "页面打印设置已更新（可在 Excel 页面布局中调整）。"}
        ]

    return _with_screen_updating(run, _atype, params)


@register_action(
    "excel.freeze_panes",
    "excel",
    risk="low",
    describe=lambda p, _r: ("取消冻结窗格" if p.get("unfreeze") else "冻结工作表首行/指定窗格", "low"),
)
def _act_freeze_panes(_atype: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    def run(xl: Any, wb: Any, ws: Any, p: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
        target_ws = wb.Worksheets(str(p["sheetName"])) if p.get("sheetName") else ws
        target_ws.Activate()
        if p.get("unfreeze"):
            xl.ActiveWindow.FreezePanes = False
            return f"已取消工作表「{target_ws.Name}」的冻结窗格", []
        row = max(1, int(p.get("row", 2)))
        col = max(1, int(p.get("col", 1)))
        xl.ActiveWindow.FreezePanes = False
        target_ws.Cells(row, col).Select()
        xl.ActiveWindow.FreezePanes = True
        return f"已冻结工作表「{target_ws.Name}」第 {row - 1} 行以上 / 第 {col - 1} 列以左窗格", []

    return _with_screen_updating(run, _atype, params)


@register_action(
    "excel.merge_cells",
    "excel",
    risk="medium",
    describe=lambda p, r: (f"取消合并 {r}" if p.get("unmerge") else f"合并单元格 {r}", "medium"),
)
def _act_merge_cells(_atype: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    def run(xl: Any, _wb: Any, ws: Any, p: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
        target_ws, rng = excel_ops.resolve_target_range(xl, ws, p.get("range"))
        snapshots = [excel_ops.capture_range_snapshot(target_ws, rng)]
        prev_alerts = xl.DisplayAlerts
        try:
            xl.DisplayAlerts = False
            if p.get("unmerge"):
                rng.UnMerge()
                msg = f"已取消合并 {target_ws.Name}!{str(rng.Address).replace('$', '')}"
            else:
                rng.Merge()
                if p.get("center", True):
                    rng.HorizontalAlignment = XL_CENTER
                    rng.VerticalAlignment = XL_CENTER
                msg = f"已合并单元格 {target_ws.Name}!{str(rng.Address).replace('$', '')}"
        finally:
            xl.DisplayAlerts = prev_alerts
        return msg, snapshots

    return _with_screen_updating(run, _atype, params)


@register_action("excel.set_dimensions", "excel", risk="low", summary="调整 {range} 的行高与列宽")
def _act_set_dimensions(_atype: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    def run(xl: Any, _wb: Any, ws: Any, p: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
        target_ws, rng = excel_ops.resolve_target_range(xl, ws, p.get("range") or "USED_RANGE")
        if p.get("rowHeight") is not None:
            rng.EntireRow.RowHeight = float(p["rowHeight"])
        if p.get("colWidth") is not None:
            rng.EntireColumn.ColumnWidth = float(p["colWidth"])
        if p.get("autoFitCols"):
            rng.EntireColumn.AutoFit()
        if p.get("autoFitRows"):
            rng.EntireRow.AutoFit()
        addr = str(rng.Address).replace("$", "")
        return f"已调整 {target_ws.Name}!{addr} 的行高与列宽", []

    return _with_screen_updating(run, _atype, params)


@register_action(
    "excel.auto_filter",
    "excel",
    risk="low",
    describe=lambda p, r: ("关闭自动筛选" if p.get("enable") is False else f"为 {r} 开启自动筛选", "low"),
)
def _act_auto_filter(_atype: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    def run(xl: Any, _wb: Any, ws: Any, p: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
        target_ws, rng = excel_ops.resolve_target_range(xl, ws, p.get("range") or "USED_RANGE")
        if p.get("enable", True) is False:
            if target_ws.AutoFilterMode:
                target_ws.AutoFilterMode = False
            return f"已关闭工作表「{target_ws.Name}」的自动筛选", []
        if not target_ws.AutoFilterMode:
            rng.AutoFilter()
        return f"已为 {target_ws.Name}!{str(rng.Address).replace('$', '')} 开启自动筛选", []

    return _with_screen_updating(run, _atype, params)


@register_action(
    "excel.manage_sheet",
    "excel",
    risk="medium",
    describe=lambda p, _r: (
        f"工作表主体管理（{p.get('operation', 'rename')}：{p.get('sheetName') or p.get('newName') or '当前表'}）",
        "high" if str(p.get("operation", "")).lower() == "delete" else "medium",
    ),
)
def _act_manage_sheet(_atype: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    def run(xl: Any, wb: Any, ws: Any, p: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
        op = str(p.get("operation", "rename")).lower().strip()
        target_name = p.get("sheetName")
        target_ws = wb.Worksheets(str(target_name)) if target_name else ws
        if op == "rename":
            new_name = sanitize_sheet_name(str(p.get("newName") or ""))
            if not str(p.get("newName") or "").strip():
                raise OfficeBridgeError("重命名工作表需要提供 newName。")
            old_name = str(target_ws.Name)
            target_ws.Name = new_name
            return f"已将工作表「{old_name}」重命名为「{new_name}」", [
                {"kind": "excel_rename_sheet", "oldName": old_name, "newName": new_name}
            ]
        if op == "activate":
            target_ws.Activate()
            return f"已切换到工作表「{target_ws.Name}」", []
        if op == "copy":
            target_ws.Copy(After=target_ws)
            copied = wb.ActiveSheet
            if p.get("newName"):
                copied.Name = _unique_sheet_name(wb, str(p["newName"]))
            return f"已复制工作表并命名为「{copied.Name}」", [{"kind": "excel_delete_sheet", "sheetName": str(copied.Name)}]
        if op == "delete":
            if int(wb.Worksheets.Count) <= 1:
                raise OfficeBridgeError("工作簿至少需要保留一个工作表，无法删除。")
            del_name = str(target_ws.Name)
            prev_alerts = xl.DisplayAlerts
            try:
                xl.DisplayAlerts = False
                target_ws.Delete()
            finally:
                xl.DisplayAlerts = prev_alerts
            return f"已删除工作表「{del_name}」", [{"kind": "noop", "reason": f"已删除工作表「{del_name}」（不可自动恢复）。"}]
        raise OfficeBridgeError(f"不支持的工作表管理操作: {op}")

    return _with_screen_updating(run, _atype, params)


@register_action(
    "excel.find_replace",
    "excel",
    risk="medium",
    describe=lambda p, r: (f"在 {r} 查找替换「{p.get('find', '')}」→「{p.get('replaceWith', '')}」", "medium"),
)
def _act_find_replace(_atype: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    def run(xl: Any, _wb: Any, ws: Any, p: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
        find_text = str(p.get("find") or "")
        replace_with = str(p.get("replaceWith") or "")
        if not find_text:
            raise OfficeBridgeError("excel.find_replace 需要提供查找内容 find。")
        target_ws, rng = excel_ops.resolve_target_range(xl, ws, p.get("range") or "USED_RANGE")
        snapshots = [excel_ops.capture_range_snapshot(target_ws, rng)]
        rng.Replace(What=find_text, Replacement=replace_with, LookAt=XL_PART, MatchCase=bool(p.get("matchCase", False)))
        addr = str(rng.Address).replace("$", "")
        return f"已在 {target_ws.Name}!{addr} 完成查找替换「{find_text}」→「{replace_with}」", snapshots

    return _with_screen_updating(run, _atype, params)


@register_action("excel.diagnose_formulas", "excel", risk="low", summary="扫描并诊断工作表中的公式错误")
def _act_diagnose_formulas(_atype: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    def run(_xl: Any, wb: Any, ws: Any, p: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
        target_ws = wb.Worksheets(str(p["sheetName"])) if p.get("sheetName") else ws
        used = target_ws.UsedRange
        vals = used.Value
        forms = used.Formula
        if not isinstance(vals, tuple):
            vals = ((vals,),)
            forms = ((forms,),)
        r0 = int(used.Row)
        c0 = int(used.Column)
        hits: list[str] = []
        for ri, row in enumerate(vals):
            row_t = row if isinstance(row, tuple) else (row,)
            frow_t = forms[ri] if ri < len(forms) and isinstance(forms[ri], tuple) else ((forms[ri],) if ri < len(forms) else ())
            for ci, cell_val in enumerate(row_t):
                err = (
                    EXCEL_CVERR_MAP.get(cell_val)
                    if isinstance(cell_val, int) and not isinstance(cell_val, bool)
                    else (str(cell_val).strip() if str(cell_val).strip() in EXCEL_ERROR_CODES else None)
                )
                if err:
                    addr = f"{col_index_to_letter(c0 + ci)}{r0 + ri}"
                    fml = str(frow_t[ci]) if ci < len(frow_t) else ""
                    hits.append(f"{addr} ({err}): {fml}")
                    if len(hits) >= 40:
                        break
            if len(hits) >= 40:
                break
        if not hits:
            return f"诊断完成：{target_ws.Name} 已用区域未发现公式错误。", []
        return f"在 {target_ws.Name} 发现 {len(hits)} 处公式错误：\n" + "\n".join(hits), []

    return _with_screen_updating(run, _atype, params)


@register_action("excel.create_pivot_table", "excel", risk="low", summary="基于当前数据区域新建数据透视表")
def _act_create_pivot_table(_atype: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    def run(_xl: Any, wb: Any, ws: Any, p: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
        src_sheet_name = p.get("sourceSheet") or p.get("sheetName")
        target_ws = wb.Worksheets(str(src_sheet_name)) if src_sheet_name else ws
        src_addr = str(p.get("sourceRange") or "USED_RANGE").strip()
        src_rng = target_ws.UsedRange if src_addr.upper() == "USED_RANGE" else target_ws.Range(src_addr)
        row_field = str(p.get("rowField") or "").strip()
        val_field = str(p.get("valueField") or "").strip()
        col_field = str(p.get("columnField") or "").strip()
        desired_pivot_name = str(p.get("targetSheetName") or p.get("pivotSheetName") or f"{str(target_ws.Name)[:18]}_透视分析")
        pt_name = _unique_sheet_name(wb, desired_pivot_name, "透视分析")
        pt_sheet = wb.Sheets.Add(After=target_ws)
        pt_sheet.Name = pt_name
        snapshots = [{"kind": "excel_delete_sheet", "sheetName": pt_name}]
        cache = wb.PivotCaches().Create(SourceType=1, SourceData=src_rng)
        pt = cache.CreatePivotTable(TableDestination=pt_sheet.Range("A3"), TableName=f"PT_{int(wb.Sheets.Count)}")
        if row_field:
            pt.PivotFields(row_field).Orientation = 1
        if col_field:
            pt.PivotFields(col_field).Orientation = 2
        if val_field:
            vf = pt.PivotFields(val_field)
            vf.Orientation = 4
            vf.Function = -4157
        pt_sheet.UsedRange.EntireColumn.AutoFit()
        return f"已在新建工作表「{pt_name}」生成数据透视表（源表：{target_ws.Name}）", snapshots

    return _with_screen_updating(run, _atype, params)


def _is_name_error_value(val: Any) -> bool:
    if isinstance(val, int) and not isinstance(val, bool):
        return val == -2146826259
    if isinstance(val, str):
        return val.strip().upper() == "#NAME?"
    return False


@register_action(
    "excel.cross_sheet_lookup",
    "excel",
    risk="medium",
    describe=lambda p, _r: (f"跨表匹配「{p.get('lookupSheet', '')}」并写入公式", "medium"),
)
def _act_cross_sheet_lookup(_atype: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    def run(_xl: Any, wb: Any, ws: Any, p: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
        target_ws = wb.Worksheets(str(p["sheetName"])) if p.get("sheetName") else ws
        lookup_sheet = str(p.get("lookupSheet") or "").strip()
        key_col = str(p.get("keyColumn") or "A").strip().upper()
        lookup_key_col = str(p.get("lookupKeyColumn") or "A").strip().upper()
        return_col = str(p.get("returnColumn") or "B").strip().upper()
        target_col = str(p.get("targetColumn") or "").strip().upper()
        header_title = str(p.get("header") or "跨表匹配结果").strip()
        if not lookup_sheet:
            raise OfficeBridgeError("excel.cross_sheet_lookup 需要提供源工作表名 lookupSheet。")
        used = target_ws.UsedRange
        r_first = int(used.Row)
        r_last = r_first + int(used.Rows.Count) - 1
        if not target_col:
            next_col_idx = int(used.Column) + int(used.Columns.Count)
            target_col = col_index_to_letter(next_col_idx)
        dest_rng = target_ws.Range(f"{target_col}{r_first}:{target_col}{r_last}")
        snapshots = [excel_ops.capture_range_snapshot(target_ws, dest_rng)]
        target_ws.Range(f"{target_col}{r_first}").Value = header_title
        safe_sheet = lookup_sheet.replace("'", "''")

        data_rows = r_last - r_first
        if data_rows > 0:
            use_xlookup = True
            probe_row = r_first + 1
            probe_cell = target_ws.Range(f"{target_col}{probe_row}")
            probe_xlookup = (
                f"=IFERROR(XLOOKUP({key_col}{probe_row},'{safe_sheet}'!${lookup_key_col}:${lookup_key_col},"
                f"'{safe_sheet}'!${return_col}:${return_col}),\"\")"
            )
            try:
                probe_cell.Formula = probe_xlookup
                if _is_name_error_value(probe_cell.Value):
                    use_xlookup = False
            except Exception:
                use_xlookup = False

            formulas: list[tuple[str]] = []
            for row_i in range(r_first + 1, r_last + 1):
                if use_xlookup:
                    fml = (
                        f"=IFERROR(XLOOKUP({key_col}{row_i},'{safe_sheet}'!${lookup_key_col}:${lookup_key_col},"
                        f"'{safe_sheet}'!${return_col}:${return_col}),\"\")"
                    )
                else:
                    fml = (
                        f"=IFERROR(INDEX('{safe_sheet}'!${return_col}:${return_col},"
                        f"MATCH({key_col}{row_i},'{safe_sheet}'!${lookup_key_col}:${lookup_key_col},0)),\"\")"
                    )
                formulas.append((fml,))

            data_rng = target_ws.Range(f"{target_col}{r_first + 1}:{target_col}{r_last}")
            if len(formulas) == 1:
                data_rng.Formula = formulas[0][0]
            else:
                data_rng.Formula = tuple(formulas)
            engine_label = "XLOOKUP" if use_xlookup else "INDEX/MATCH"
        else:
            engine_label = "XLOOKUP"

        target_ws.Columns(target_col).AutoFit()
        return f"已在 {target_ws.Name}!{target_col}{r_first}:{target_col}{r_last} 批量写入跨表匹配公式（{engine_label}）", snapshots

    return _with_screen_updating(run, _atype, params)
