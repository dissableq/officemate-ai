from __future__ import annotations

from typing import Any

from excel_ops import OfficeBridgeError, execute_excel_action, restore_excel_snapshot
from ppt_ops import execute_ppt_action, restore_ppt_snapshot
from word_ops import execute_word_action, restore_word_snapshot


MAX_UNDO_BATCHES = 10
_undo_stack: list[dict[str, Any]] = []


def get_undo_count() -> int:
    return len(_undo_stack)


def clear_undo_stack() -> None:
    _undo_stack.clear()


def _describe_single_action(action: dict[str, Any]) -> dict[str, Any]:
    atype = str(action.get("type", "")).strip()
    params = action.get("params") or {}
    title = str(action.get("title") or "").strip()
    range_label = str(params.get("range") or params.get("dataRange") or "当前选区")

    risk = "low"
    detail = title

    if atype == "excel.write_values":
        vals = params.get("values") or []
        r = len(vals)
        c = max((len(x) if isinstance(x, list) else 1 for x in vals), default=0)
        detail = title or f"向 {range_label} 写入 {r}×{c} 数据矩阵"
    elif atype == "excel.write_formulas":
        formulas = params.get("formulas")
        single = params.get("formula")
        sample = single or (formulas[0][0] if isinstance(formulas, list) and formulas and isinstance(formulas[0], list) else (formulas[0] if isinstance(formulas, list) and formulas else ""))
        detail = title or f"向 {range_label} 写入公式（示例：{sample}）"
    elif atype == "excel.format_range":
        attrs = [k for k in ("fillColor", "fontColor", "bold", "numberFormat", "borders", "autoFit") if params.get(k) is not None]
        detail = title or f"设置 {range_label} 样式（{', '.join(attrs) or '格式调整'}）"
    elif atype == "excel.conditional_highlight":
        detail = title or f"在 {range_label} 中按条件（{params.get('operator', 'gt')} {params.get('value', '')}）高亮标色"
    elif atype == "excel.clean_data":
        ops = params.get("operations") or ["trim"]
        detail = title or f"对 {range_label} 执行数据清洗（{', '.join(ops)}）"
        risk = "medium"
    elif atype == "excel.sort_range":
        detail = title or f"按第 {params.get('columnIndex', 1)} 列对 {range_label} 排序（{params.get('order', 'desc')}）"
        risk = "medium"
    elif atype == "excel.add_sheet":
        detail = title or f"新建工作表「{params.get('name', 'AI分析表')}」"
    elif atype == "excel.create_chart":
        detail = title or f"基于 {range_label} 生成图表「{params.get('title', '数据分析')}」"
    elif atype == "excel.clear_formatting":
        detail = title or f"清除 {range_label} 的背景色、字体颜色与边框格式"
    elif atype == "excel.auto_sum":
        detail = title or f"为 {range_label} 自动生成动态 SUM 合计公式"
    elif atype in ("excel.insert_rows_cols", "excel.delete_rows_cols"):
        op_word = "插入" if "insert" in atype else "删除"
        target_word = "列" if params.get("target") == "column" else "行"
        detail = title or f"在 {range_label} {op_word}{target_word}"
        risk = "high" if "delete" in atype else "medium"
    elif atype == "word.replace_selection":
        preview = str(params.get("text", ""))[:40]
        detail = title or f"替换 Word 选中文本为：{preview}..."
        risk = "medium"
    elif atype == "word.insert_text":
        preview = str(params.get("text", ""))[:40]
        detail = title or f"在 Word 中插入文本：{preview}..."
    elif atype == "word.insert_table":
        rows = params.get("rows") or []
        detail = title or f"在 Word 中插入 {len(rows) + (1 if params.get('headers') else 0)} 行表格"
    elif atype == "word.format_selection":
        detail = title or "调整 Word 选中文本格式"
    elif atype == "word.add_comment":
        detail = title or f"添加 Word 批注：{str(params.get('text', ''))[:30]}"
    elif atype == "ppt.update_slide_text":
        detail = title or f"修改当前幻灯片文本：{str(params.get('text', ''))[:35]}"
        risk = "medium"
    elif atype == "ppt.add_slide":
        detail = title or f"新建幻灯片「{params.get('title', '新页面')}」"
    elif atype == "ppt.set_notes":
        detail = title or "写入当前幻灯片演讲者备注"
    else:
        detail = title or f"未知操作：{atype}"
        risk = "high"

    return {
        "id": action.get("id"),
        "type": atype,
        "title": detail,
        "target": range_label,
        "risk": risk,
        "supported": atype.startswith(("excel.", "word.", "ppt.")),
    }


def preview_actions(actions: list[dict[str, Any]]) -> dict[str, Any]:
    items = [_describe_single_action(a) for a in actions]
    return {
        "ok": True,
        "count": len(items),
        "items": items,
        "undoAvailable": len(_undo_stack),
    }


def execute_actions(actions: list[dict[str, Any]]) -> dict[str, Any]:
    if not actions:
        return {"ok": False, "error": "没有可执行的操作。", "results": [], "undoAvailable": len(_undo_stack)}

    batch_snapshots: list[tuple[str, dict[str, Any]]] = []
    results: list[dict[str, Any]] = []
    all_ok = True

    for idx, action in enumerate(actions):
        atype = str(action.get("type", "")).strip()
        params = action.get("params") or {}
        action_id = action.get("id") or f"act_{idx}"
        try:
            if atype.startswith("excel."):
                msg, snaps = execute_excel_action(atype, params)
                domain = "excel"
            elif atype.startswith("word."):
                msg, snaps = execute_word_action(atype, params)
                domain = "word"
            elif atype.startswith("ppt."):
                msg, snaps = execute_ppt_action(atype, params)
                domain = "ppt"
            else:
                raise OfficeBridgeError(f"不支持的操作类型: {atype}")

            for s in snaps:
                batch_snapshots.append((domain, s))
            results.append({"id": action_id, "type": atype, "ok": True, "message": msg})
        except Exception as err:
            all_ok = False
            results.append({"id": action_id, "type": atype, "ok": False, "error": str(err)})

    if batch_snapshots:
        _undo_stack.append({"snapshots": batch_snapshots})
        if len(_undo_stack) > MAX_UNDO_BATCHES:
            _undo_stack.pop(0)

    return {
        "ok": all_ok,
        "results": results,
        "undoAvailable": len(_undo_stack),
    }


def undo_last_batch() -> dict[str, Any]:
    if not _undo_stack:
        return {
            "ok": False,
            "error": "当前没有可撤销的变更记录。",
            "undoAvailable": 0,
        }

    batch = _undo_stack.pop()
    snapshots: list[tuple[str, dict[str, Any]]] = batch.get("snapshots") or []
    messages: list[str] = []
    errors: list[str] = []

    for domain, snap in reversed(snapshots):
        try:
            if domain == "excel":
                messages.append(restore_excel_snapshot(snap))
            elif domain == "word":
                messages.append(restore_word_snapshot(snap))
            elif domain == "ppt":
                messages.append(restore_ppt_snapshot(snap))
        except Exception as err:
            errors.append(str(err))

    return {
        "ok": len(errors) == 0,
        "messages": messages,
        "errors": errors,
        "undoAvailable": len(_undo_stack),
    }
