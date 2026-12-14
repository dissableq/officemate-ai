from __future__ import annotations

from typing import Any, Optional
import pywintypes
import win32com.client

from com_attach import attach_word_by_hwnd
from excel_ops import OfficeBridgeError, hex_to_bgr_int, wrap_com_error


_preferred_word_hwnd: Optional[int] = None


def set_preferred_word_hwnd(hwnd: Optional[int]) -> None:
    global _preferred_word_hwnd
    _preferred_word_hwnd = hwnd


WD_ALIGN_MAP = {
    "left": 0,    # wdAlignParagraphLeft
    "center": 1,  # wdAlignParagraphCenter
    "right": 2,   # wdAlignParagraphRight
}

WD_STYLE_MAP = {
    "heading1": -2,  # wdStyleHeading1
    "heading2": -3,  # wdStyleHeading2
    "heading3": -4,  # wdStyleHeading3
    "normal": -1,    # wdStyleNormal
}


def get_word_app(allow_create: bool = False) -> Any:
    app = attach_word_by_hwnd(_preferred_word_hwnd)
    if app is not None:
        return app
    if allow_create:
        app = win32com.client.DispatchEx("Word.Application")
        app.Visible = True
        return app
    raise OfficeBridgeError("未检测到正在运行的 Word 实例，请先打开一个文档。")


def get_word_context(app: Any = None) -> dict[str, Any]:
    try:
        wd = app or get_word_app(allow_create=False)
        if int(wd.Documents.Count) == 0:
            return {
                "app": "word",
                "connected": False,
                "reason": "Word 已打开但当前没有活动文档。",
            }
        doc = wd.ActiveDocument
        sel = wd.Selection
        sel_start = int(sel.Start)
        sel_end = int(sel.End)
        has_selection = sel_end > sel_start
        sel_text = str(sel.Text or "").replace("\r", "\n") if has_selection else ""

        current_paragraph_text = ""
        try:
            if int(sel.Paragraphs.Count) >= 1:
                current_paragraph_text = (
                    str(sel.Paragraphs(1).Range.Text or "").replace("\r", "").replace("\x07", "").strip()[:600]
                )
        except Exception:
            current_paragraph_text = ""

        # Grab nearby context around cursor
        ctx_start = max(0, sel_start - 300)
        ctx_end = min(int(doc.Content.End), sel_end + 300)
        cursor_context = ""
        try:
            cursor_context = str(doc.Range(ctx_start, ctx_end).Text or "").replace("\r", "\n")
        except Exception:
            cursor_context = sel_text or current_paragraph_text

        return {
            "app": "word",
            "connected": True,
            "documentName": str(doc.Name),
            "selectionText": sel_text,
            "hasSelection": has_selection,
            "selectionStart": sel_start,
            "selectionEnd": sel_end,
            "paragraphCount": int(doc.Paragraphs.Count),
            "currentParagraphText": current_paragraph_text,
            "cursorContext": cursor_context[:1500],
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

    kind = snap.get("kind")
    if kind == "word_range_text":
        start = int(snap["start"])
        end = int(snap["newEnd"])
        old_text = str(snap["oldText"])
        max_end = int(doc.Content.End)
        rng = doc.Range(min(start, max_end), min(end, max_end))
        rng.Text = old_text
        return f"已撤销 Word 文档「{doc.Name}」的文本修改"

    if kind == "word_delete_table":
        idx = int(snap["tableIndex"])
        if 1 <= idx <= int(doc.Tables.Count):
            doc.Tables(idx).Delete()
        return f"已删除插入的表格"

    if kind == "word_delete_comment":
        idx = int(snap["commentIndex"])
        if 1 <= idx <= int(doc.Comments.Count):
            doc.Comments(idx).Delete()
        return f"已删除添加的批注"

    if kind == "word_native_undo":
        steps = int(snap.get("steps", 1))
        doc.Undo(steps)
        return "已回退 Word 格式修改"

    return "未知的 Word 撤销快照。"


def execute_word_action(action_type: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    try:
        wd = get_word_app(allow_create=False)
        if int(wd.Documents.Count) == 0:
            raise OfficeBridgeError("Word 当前没有活动文档。")
        doc = wd.ActiveDocument
        sel = wd.Selection
        snapshots: list[dict[str, Any]] = []

        if action_type == "word.replace_selection":
            text = str(params.get("text", ""))
            start = int(sel.Start)
            old_text = str(sel.Text or "")
            rng = sel.Range
            rng.Text = text
            new_end = int(rng.End)
            snapshots.append(
                {
                    "kind": "word_range_text",
                    "documentName": str(doc.Name),
                    "start": start,
                    "newEnd": new_end,
                    "oldText": old_text,
                }
            )
            return f"已替换选区文本（{len(text)} 字）", snapshots

        if action_type == "word.insert_text":
            text = str(params.get("text", ""))
            position = str(params.get("position", "cursor")).lower()
            style_key = str(params.get("style", "")).lower()
            if position == "end":
                rng = doc.Range(int(doc.Content.End) - 1, int(doc.Content.End) - 1)
            else:
                rng = doc.Range(int(sel.End), int(sel.End))
            start = int(rng.Start)
            insert_str = ("\n" + text) if position == "end" and start > 0 else text
            rng.Text = insert_str
            new_end = int(rng.End)
            if style_key in WD_STYLE_MAP:
                try:
                    rng.Style = WD_STYLE_MAP[style_key]
                except Exception:
                    pass
            snapshots.append(
                {
                    "kind": "word_range_text",
                    "documentName": str(doc.Name),
                    "start": start,
                    "newEnd": new_end,
                    "oldText": "",
                }
            )
            return f"已在 Word 中插入文本（{len(text)} 字）", snapshots

        if action_type == "word.insert_table":
            headers = params.get("headers") or []
            rows_data = params.get("rows") or []
            total_rows = (1 if headers else 0) + len(rows_data)
            if total_rows == 0:
                raise OfficeBridgeError("word.insert_table 需要至少提供 headers 或 rows。")
            total_cols = max(
                len(headers),
                max((len(r) if isinstance(r, list) else 1 for r in rows_data), default=0),
            )
            if total_cols == 0:
                raise OfficeBridgeError("表格列数不能为 0。")

            rng = doc.Range(int(sel.End), int(sel.End))
            table = doc.Tables.Add(rng, total_rows, total_cols)
            try:
                table.Borders.Enable = True
            except Exception:
                pass

            all_rows: list[list[Any]] = []
            if headers:
                all_rows.append(list(headers))
            for r in rows_data:
                all_rows.append(list(r) if isinstance(r, list) else [r])

            for r_idx, row_vals in enumerate(all_rows, start=1):
                for c_idx in range(1, total_cols + 1):
                    val = row_vals[c_idx - 1] if c_idx - 1 < len(row_vals) else ""
                    cell_rng = table.Cell(r_idx, c_idx).Range
                    cell_rng.Text = "" if val is None else str(val)
                    if headers and r_idx == 1:
                        cell_rng.Bold = True

            snapshots.append(
                {
                    "kind": "word_delete_table",
                    "documentName": str(doc.Name),
                    "tableIndex": int(doc.Tables.Count),
                }
            )
            return f"已插入 {total_rows}×{total_cols} Word 表格", snapshots

        if action_type == "word.format_selection":
            rng = sel.Range
            if params.get("bold") is not None:
                rng.Font.Bold = 1 if params["bold"] else 0
            if params.get("italic") is not None:
                rng.Font.Italic = 1 if params["italic"] else 0
            if params.get("fontSize") is not None:
                rng.Font.Size = float(params["fontSize"])
            if params.get("fontName"):
                rng.Font.Name = str(params["fontName"])
            if params.get("fontColor"):
                rng.Font.Color = hex_to_bgr_int(str(params["fontColor"]))
            if params.get("align"):
                align_val = WD_ALIGN_MAP.get(str(params["align"]).lower())
                if align_val is not None:
                    rng.ParagraphFormat.Alignment = align_val
            snapshots.append(
                {
                    "kind": "word_native_undo",
                    "documentName": str(doc.Name),
                    "steps": 1,
                }
            )
            return "已应用 Word 选中内容格式", snapshots

        if action_type == "word.add_comment":
            comment_text = str(params.get("text") or "").strip()
            if not comment_text:
                raise OfficeBridgeError("word.add_comment 需要提供批注内容 text。")
            rng = sel.Range
            doc.Comments.Add(Range=rng, Text=comment_text)
            snapshots.append(
                {
                    "kind": "word_delete_comment",
                    "documentName": str(doc.Name),
                    "commentIndex": int(doc.Comments.Count),
                }
            )
            return f"已添加审阅批注：{comment_text[:30]}", snapshots

        raise OfficeBridgeError(f"未知的 Word 操作类型: {action_type}")
    except Exception as err:
        raise wrap_com_error(err, "Word") from err
