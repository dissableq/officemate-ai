from __future__ import annotations

import time
from typing import Any
import pywintypes

from excel_ops import OfficeBridgeError, _is_busy_com_error, execute_excel_action, restore_excel_snapshot
from ppt_ops import execute_ppt_action, restore_ppt_snapshot
from word_ops import execute_word_action, restore_word_snapshot


def _call_with_busy_retry(fn: Any, *args: Any, max_retries: int = 3, base_delay: float = 0.18) -> Any:
    """Retry transient Office COM 'call rejected by callee' busy errors with linear backoff."""
    for attempt in range(max_retries + 1):
        try:
            return fn(*args)
        except pywintypes.com_error as err:
            if attempt < max_retries and _is_busy_com_error(err):
                time.sleep(base_delay * (attempt + 1))
                continue
            raise
        except OfficeBridgeError as err:
            cause = err.__cause__
            if attempt < max_retries and isinstance(cause, pywintypes.com_error) and _is_busy_com_error(cause):
                time.sleep(base_delay * (attempt + 1))
                continue
            raise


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
    range_label = str(
        params.get("range")
        or params.get("dataRange")
        or params.get("scope")
        or (f"第 {params['slideIndex']} 页" if params.get("slideIndex") else "")
        or (f"第 {params['paragraphIndex']} 段" if params.get("paragraphIndex") else "")
        or "当前文档"
    )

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
        sample = single or (
            formulas[0][0]
            if isinstance(formulas, list) and formulas and isinstance(formulas[0], list)
            else (formulas[0] if isinstance(formulas, list) and formulas else "")
        )
        detail = title or f"向 {range_label} 写入公式（示例：{sample}）"
    elif atype == "excel.format_range":
        attrs = [
            k
            for k in (
                "fillColor",
                "fontColor",
                "fontName",
                "fontSize",
                "bold",
                "numberFormat",
                "align",
                "wrapText",
                "borders",
                "autoFit",
            )
            if params.get(k) is not None
        ]
        detail = title or f"设置 {range_label} 排版样式（{', '.join(attrs) or '格式调整'}）"
    elif atype == "excel.format_sheet":
        detail = title or f"对整张工作表（{range_label}）执行一键排版美化"
    elif atype == "excel.page_setup":
        detail = title or f"配置工作表打印页面排版（方向：{params.get('orientation', '默认')}）"
    elif atype == "excel.freeze_panes":
        detail = title or ("取消冻结窗格" if params.get("unfreeze") else "冻结工作表首行/指定窗格")
    elif atype == "excel.merge_cells":
        detail = title or (f"取消合并 {range_label}" if params.get("unmerge") else f"合并单元格 {range_label}")
        risk = "medium"
    elif atype == "excel.set_dimensions":
        detail = title or f"调整 {range_label} 的行高与列宽"
    elif atype == "excel.auto_filter":
        detail = title or ("关闭自动筛选" if params.get("enable") is False else f"为 {range_label} 开启自动筛选")
    elif atype == "excel.manage_sheet":
        op = str(params.get("operation", "rename"))
        detail = title or f"工作表主体管理（{op}：{params.get('sheetName') or params.get('newName') or '当前表'}）"
        risk = "high" if op == "delete" else "medium"
    elif atype == "excel.find_replace":
        detail = title or f"在 {range_label} 查找替换「{params.get('find', '')}」→「{params.get('replaceWith', '')}」"
        risk = "medium"
    elif atype == "excel.conditional_highlight":
        detail = title or f"在 {range_label} 中按条件（{params.get('operator', 'gt')} {params.get('value', '')}）高亮标色"
    elif atype == "excel.clean_data":
        ops = params.get("operations") or ["trim"]
        detail = title or f"对 {range_label} 执行数据清洗（{', '.join(ops)}）"
        risk = "medium"
    elif atype == "excel.remove_duplicates":
        detail = title or "清除数据区域中的完全重复行"
        risk = "medium"
    elif atype == "excel.diagnose_formulas":
        detail = title or "扫描并诊断工作表中的公式错误"
        risk = "low"
    elif atype == "excel.create_pivot_table":
        detail = title or "基于当前数据区域新建数据透视表"
        risk = "low"
    elif atype == "excel.cross_sheet_lookup":
        detail = title or f"跨表匹配「{params.get('lookupSheet', '')}」并写入公式"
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
    elif atype == "word.replace_document":
        detail = title or "按结构重写整篇 Word 文档主体内容"
        risk = "high"
    elif atype == "word.update_paragraph":
        mode = str(params.get("mode", "replace"))
        detail = title or f"对 Word 第 {params.get('paragraphIndex', 1)} 段执行 {mode} 操作"
        risk = "medium" if mode != "delete" else "high"
    elif atype == "word.insert_text":
        preview = str(params.get("text", ""))[:40]
        detail = title or f"在 Word 中插入文本：{preview}..."
    elif atype == "word.insert_table":
        rows = params.get("rows") or []
        detail = title or f"在 Word 中插入 {len(rows) + (1 if params.get('headers') else 0)} 行表格"
    elif atype == "word.format_selection":
        detail = title or "调整 Word 选中文本格式"
    elif atype == "word.format_paragraphs":
        detail = title or f"对 Word（{params.get('scope', 'document')}）应用字体与段落排版"
    elif atype == "word.auto_typeset":
        detail = title or f"对整篇 Word 文档执行一键智能排版（{params.get('preset', 'business')}）"
    elif atype == "word.page_setup":
        detail = title or "设置 Word 页面边距、纸张方向与页眉页脚页码"
    elif atype == "word.find_replace":
        detail = title or f"Word 全文查找替换「{params.get('find', '')}」→「{params.get('replaceWith', '')}」"
        risk = "medium"
    elif atype == "word.insert_page_break":
        detail = title or "在 Word 中插入分页符"
    elif atype == "word.format_tables":
        detail = title or "统一美化 Word 文档中的表格样式与列宽"
    elif atype == "word.add_comment":
        detail = title or f"添加 Word 批注：{str(params.get('text', ''))[:30]}"
    elif atype == "word.set_track_changes":
        detail = title or ("开启 Word 修订留痕模式" if params.get("enabled", True) else "关闭 Word 修订留痕模式")
        risk = "low"
    elif atype == "word.export_comments":
        detail = title or "提取并汇总 Word 全文审阅批注"
        risk = "low"
    elif atype == "ppt.update_slide_text":
        detail = title or f"修改幻灯片文本：{str(params.get('text', ''))[:35]}"
        risk = "medium"
    elif atype == "ppt.add_slide":
        detail = title or f"新建幻灯片「{params.get('title', '新页面')}」"
    elif atype == "ppt.delete_slide":
        detail = title or f"删除第 {params.get('slideIndex', '当前')} 页幻灯片"
        risk = "high"
    elif atype == "ppt.duplicate_slide":
        detail = title or f"复制第 {params.get('slideIndex', '当前')} 页幻灯片"
    elif atype == "ppt.reorder_slide":
        detail = title or f"将第 {params.get('fromIndex', '当前')} 页移动到第 {params.get('toIndex', 1)} 页"
        risk = "medium"
    elif atype == "ppt.format_slide":
        scope_txt = "全部幻灯片" if params.get("scope") == "all" else f"第 {params.get('slideIndex', '当前')} 页"
        detail = title or f"排版美化 {scope_txt} 的字体、配色与背景"
    elif atype == "ppt.auto_typeset":
        detail = title or f"全套 PPT 一键统一排版（主题：{params.get('theme', 'corporate_blue')}）"
    elif atype == "ppt.add_textbox":
        detail = title or "在幻灯片中新增文本框"
    elif atype == "ppt.add_table":
        detail = title or "在幻灯片中插入并美化表格"
    elif atype == "ppt.find_replace":
        detail = title or f"全套 PPT 查找替换「{params.get('find', '')}」→「{params.get('replaceWith', '')}」"
        risk = "medium"
    elif atype == "ppt.set_notes":
        detail = title or "写入幻灯片演讲者备注"
    elif atype == "ppt.audit_consistency":
        detail = title or "体检全套 PPT 字体、字号与空白页一致性"
        risk = "low"
    elif atype == "ppt.export_notes":
        detail = title or "提取并汇总全套 PPT 演讲者备注"
        risk = "low"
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
                msg, snaps = _call_with_busy_retry(execute_excel_action, atype, params)
                domain = "excel"
            elif atype.startswith("word."):
                msg, snaps = _call_with_busy_retry(execute_word_action, atype, params)
                domain = "word"
            elif atype.startswith("ppt."):
                msg, snaps = _call_with_busy_retry(execute_ppt_action, atype, params)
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
