from __future__ import annotations

from contextlib import contextmanager
import re
from typing import Any, Iterator

from action_registry import register_action
from com_utils import OfficeBridgeError, hex_to_bgr_int
import word_ops


WD_FIND_STOP = 0
WD_REPLACE_ALL = 2
WD_PAGE_BREAK = 7
WD_BREAK_MAP = {
    "page": 7,               # wdPageBreak
    "column": 8,             # wdColumnBreak
    "section_next": 2,       # wdSectionBreakNextPage
    "section_continuous": 3, # wdSectionBreakContinuous
}
SOFT_LINE_BREAK = "\x0b"
PARA_BREAK = "\r"


@contextmanager
def _word_undo_transaction(wd: Any, label: str) -> Iterator[None]:
    """Group multi-step Word edits into one native undo record while suppressing screen flicker."""
    prev_updating = None
    undo_record = None
    started = False
    try:
        prev_updating = wd.ScreenUpdating
        wd.ScreenUpdating = False
    except Exception:
        prev_updating = None
    try:
        undo_record = getattr(wd, "UndoRecord", None)
        if undo_record is not None:
            undo_record.StartCustomRecord(f"OfficeMate: {label}")
            started = True
    except Exception:
        started = False
    try:
        yield
    finally:
        if started and undo_record is not None:
            try:
                undo_record.EndCustomRecord()
            except Exception:
                pass
        if prev_updating is not None:
            try:
                wd.ScreenUpdating = prev_updating
            except Exception:
                pass
        try:
            wd.ScreenRefresh()
        except Exception:
            pass


def _get_wd_doc_sel() -> tuple[Any, Any, Any]:
    wd = word_ops.get_word_app(allow_create=False)
    if int(wd.Documents.Count) == 0:
        raise OfficeBridgeError("Word 当前没有活动文档。")
    return wd, wd.ActiveDocument, wd.Selection


def _run_word_action(fn: Any, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    try:
        wd, doc, sel = _get_wd_doc_sel()
        return fn(wd, doc, sel, params)
    except Exception as err:
        raise word_ops.wrap_com_error(err, "Word") from err


@register_action(
    "word.replace_selection",
    "word",
    risk="medium",
    describe=lambda p, _r: (f"替换 Word 选中文本为：{str(p.get('text', ''))[:40]}...", "medium"),
)
def _act_replace_selection(_atype: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    def run(wd: Any, doc: Any, sel: Any, p: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
        text = str(p.get("text", ""))
        start = int(sel.Start)
        end = int(sel.End)
        old_text = str(sel.Text or "")
        # Preserve Word table cell-end marker (\r\x07) when a full cell is selected
        if old_text.endswith("\r\x07"):
            end = max(start, end - 2)
            old_text = old_text[:-2]
        elif old_text.endswith("\x07"):
            end = max(start, end - 1)
            old_text = old_text[:-1]
        with _word_undo_transaction(wd, "替换选区文本"):
            rng = doc.Range(start, end)
            rng.Text = text
            new_end = int(rng.End)
        return f"已替换选区文本（{len(text)} 字）", [
            {"kind": "word_range_text", "documentName": str(doc.Name), "start": start, "newEnd": new_end, "oldText": old_text}
        ]

    return _run_word_action(run, params)


@register_action("word.replace_document", "word", risk="high", summary="按结构重写整篇 Word 文档主体内容")
def _act_replace_document(_atype: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    def run(wd: Any, doc: Any, _sel: Any, p: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
        blocks = p.get("blocks")
        raw_text = p.get("text")
        snapshots = [{"kind": "word_native_undo", "documentName": str(doc.Name), "steps": 1}]
        with _word_undo_transaction(wd, "重写文档主体"):
            doc.Content.Text = ""
            if isinstance(blocks, list) and blocks:
                for b_idx, blk in enumerate(blocks):
                    if not isinstance(blk, dict):
                        continue
                    b_text = str(blk.get("text") or "")
                    b_type = str(blk.get("type") or "normal").lower().strip()
                    end_pos = max(0, int(doc.Content.End) - 1)
                    rng = doc.Range(end_pos, end_pos)
                    rng.Text = ("\n" if b_idx > 0 else "") + b_text
                    target_rng = doc.Paragraphs(int(doc.Paragraphs.Count)).Range
                    if b_type in word_ops.WD_STYLE_MAP:
                        try:
                            target_rng.Style = word_ops.WD_STYLE_MAP[b_type]
                        except Exception:
                            pass
                    elif b_type == "bullet":
                        try:
                            target_rng.ListFormat.ApplyBulletDefault()
                        except Exception:
                            pass
                    elif b_type == "number":
                        try:
                            target_rng.ListFormat.ApplyNumberDefault()
                        except Exception:
                            pass
                return f"已按结构重写整篇文档（共 {len(blocks)} 个内容块）", snapshots

            text_str = str(raw_text or "")
            lines = text_str.splitlines()
            if any(re.match(r"^#{1,3}\s+", ln.strip()) for ln in lines):
                for l_idx, ln in enumerate(lines):
                    stripped = ln.strip()
                    style_key = "normal"
                    is_bullet = False
                    content_line = ln
                    if stripped.startswith("### "):
                        style_key = "heading3"
                        content_line = stripped[4:].strip()
                    elif stripped.startswith("## "):
                        style_key = "heading2"
                        content_line = stripped[3:].strip()
                    elif stripped.startswith("# "):
                        style_key = "heading1"
                        content_line = stripped[2:].strip()
                    elif stripped.startswith("- ") or stripped.startswith("* "):
                        is_bullet = True
                        content_line = stripped[2:].strip()
                    end_pos = max(0, int(doc.Content.End) - 1)
                    rng = doc.Range(end_pos, end_pos)
                    rng.Text = ("\n" if l_idx > 0 else "") + content_line
                    p_rng = doc.Paragraphs(int(doc.Paragraphs.Count)).Range
                    if style_key in word_ops.WD_STYLE_MAP:
                        try:
                            p_rng.Style = word_ops.WD_STYLE_MAP[style_key]
                        except Exception:
                            pass
                    if is_bullet:
                        try:
                            p_rng.ListFormat.ApplyBulletDefault()
                        except Exception:
                            pass
            else:
                doc.Content.Text = text_str
        return f"已更新整篇 Word 文档主体（{len(str(raw_text or ''))} 字）", snapshots

    return _run_word_action(run, params)


@register_action(
    "word.update_paragraph",
    "word",
    risk="medium",
    describe=lambda p, _r: (
        f"对 Word 第 {p.get('paragraphIndex', 1)} 段执行 {p.get('mode', 'replace')} 操作",
        "high" if str(p.get("mode", "")).lower() == "delete" else "medium",
    ),
)
def _act_update_paragraph(_atype: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    def run(wd: Any, doc: Any, _sel: Any, p: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
        p_idx = int(p.get("paragraphIndex", 1))
        total_p = int(doc.Paragraphs.Count)
        if p_idx < 1 or p_idx > total_p:
            raise OfficeBridgeError(f"段落号 {p_idx} 超出范围（文档共 {total_p} 段）。")
        mode = str(p.get("mode", "replace")).lower().strip()
        text = str(p.get("text", ""))
        style_key = str(p.get("style", "")).lower().strip()
        p_rng = doc.Paragraphs(p_idx).Range
        old_text = str(p_rng.Text or "")
        start = int(p_rng.Start)

        with _word_undo_transaction(wd, f"更新第{p_idx}段"):
            if mode == "delete":
                p_rng.Delete()
                return f"已删除第 {p_idx} 段", [
                    {"kind": "word_range_text", "documentName": str(doc.Name), "start": start, "newEnd": start, "oldText": old_text}
                ]
            if mode == "insert_before":
                ins_rng = doc.Range(start, start)
                ins_rng.Text = text + "\n"
                if style_key in word_ops.WD_STYLE_MAP:
                    try:
                        ins_rng.Style = word_ops.WD_STYLE_MAP[style_key]
                    except Exception:
                        pass
                return f"已在第 {p_idx} 段前插入新段落", [
                    {"kind": "word_range_text", "documentName": str(doc.Name), "start": start, "newEnd": int(ins_rng.End), "oldText": ""}
                ]
            if mode == "insert_after":
                end_pos = int(p_rng.End)
                ins_rng = doc.Range(end_pos, end_pos)
                ins_rng.Text = text + "\n"
                if style_key in word_ops.WD_STYLE_MAP:
                    try:
                        ins_rng.Style = word_ops.WD_STYLE_MAP[style_key]
                    except Exception:
                        pass
                return f"已在第 {p_idx} 段后插入新段落", [
                    {"kind": "word_range_text", "documentName": str(doc.Name), "start": end_pos, "newEnd": int(ins_rng.End), "oldText": ""}
                ]
            replace_end = max(start, int(p_rng.End) - 1) if old_text.endswith("\r") else int(p_rng.End)
            edit_rng = doc.Range(start, replace_end)
            old_body = str(edit_rng.Text or "")
            edit_rng.Text = text
            if style_key in word_ops.WD_STYLE_MAP:
                try:
                    edit_rng.Style = word_ops.WD_STYLE_MAP[style_key]
                except Exception:
                    pass
            return f"已更新第 {p_idx} 段内容", [
                {"kind": "word_range_text", "documentName": str(doc.Name), "start": start, "newEnd": int(edit_rng.End), "oldText": old_body}
            ]

    return _run_word_action(run, params)


@register_action(
    "word.insert_text",
    "word",
    risk="low",
    describe=lambda p, _r: (f"在 Word 中插入文本：{str(p.get('text', ''))[:40]}...", "low"),
)
def _act_insert_text(_atype: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    def run(wd: Any, doc: Any, sel: Any, p: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
        text = str(p.get("text", ""))
        position = str(p.get("position", "cursor")).lower()
        style_key = str(p.get("style", "")).lower()
        if position == "start":
            rng = doc.Range(0, 0)
        elif position == "end":
            end_pos = max(0, int(doc.Content.End) - 1)
            rng = doc.Range(end_pos, end_pos)
        else:
            rng = doc.Range(int(sel.End), int(sel.End))
        start = int(rng.Start)
        insert_str = ("\n" + text) if position == "end" and start > 0 else (text + "\n" if position == "start" else text)
        with _word_undo_transaction(wd, "插入文本"):
            rng.Text = insert_str
            new_end = int(rng.End)
            if style_key in word_ops.WD_STYLE_MAP:
                try:
                    rng.Style = word_ops.WD_STYLE_MAP[style_key]
                except Exception:
                    pass
        return f"已在 Word 中插入文本（{len(text)} 字）", [
            {"kind": "word_range_text", "documentName": str(doc.Name), "start": start, "newEnd": new_end, "oldText": ""}
        ]

    return _run_word_action(run, params)


@register_action(
    "word.insert_table",
    "word",
    risk="low",
    describe=lambda p, _r: (f"在 Word 中插入 {len(p.get('rows') or []) + (1 if p.get('headers') else 0)} 行表格", "low"),
)
def _act_insert_table(_atype: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    def run(wd: Any, doc: Any, sel: Any, p: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
        headers = p.get("headers") or []
        rows_data = p.get("rows") or []
        total_rows = (1 if headers else 0) + len(rows_data)
        if total_rows == 0:
            raise OfficeBridgeError("word.insert_table 需要至少提供 headers 或 rows。")
        total_cols = max(len(headers), max((len(r) if isinstance(r, list) else 1 for r in rows_data), default=0))
        if total_cols == 0:
            raise OfficeBridgeError("表格列数不能为 0。")
        position = str(p.get("position", "cursor")).lower()
        if position == "end":
            end_pos = max(0, int(doc.Content.End) - 1)
            rng = doc.Range(end_pos, end_pos)
        else:
            rng = doc.Range(int(sel.End), int(sel.End))
        insert_start = int(rng.Start)
        with _word_undo_transaction(wd, "插入表格"):
            table = doc.Tables.Add(rng, total_rows, total_cols)
            table_start = int(table.Range.Start) if hasattr(table, "Range") else insert_start
            all_rows: list[list[Any]] = []
            if headers:
                all_rows.append(list(headers))
            for r in rows_data:
                all_rows.append(list(r) if isinstance(r, list) else [r])
            for r_idx, row_vals in enumerate(all_rows, start=1):
                for c_idx in range(1, total_cols + 1):
                    val = row_vals[c_idx - 1] if c_idx - 1 < len(row_vals) else ""
                    table.Cell(r_idx, c_idx).Range.Text = "" if val is None else str(val)
            word_ops._format_single_table(
                table,
                {
                    "borders": True,
                    "autoFit": True,
                    "headerFillColor": p.get("headerFillColor", "#EFF6FF"),
                    "headerFontColor": p.get("headerFontColor", "#1E3A8A"),
                    "zebraFillColor": p.get("zebraFillColor", "#F8FAFC"),
                },
            )
        return f"已插入并美化 {total_rows}×{total_cols} Word 表格", [
            {
                "kind": "word_delete_table",
                "documentName": str(doc.Name),
                "tableStart": table_start,
                "tableIndex": int(doc.Tables.Count),
            }
        ]

    return _run_word_action(run, params)


@register_action("word.format_selection", "word", risk="low", summary="调整 Word 选中文本格式")
def _act_format_selection(_atype: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    def run(wd: Any, doc: Any, sel: Any, p: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
        with _word_undo_transaction(wd, "调整选区格式"):
            word_ops._apply_font_and_paragraph_format(sel.Range, p)
        return "已应用 Word 选中内容格式", [{"kind": "word_native_undo", "documentName": str(doc.Name), "steps": 1}]

    return _run_word_action(run, params)


@register_action(
    "word.format_paragraphs",
    "word",
    risk="low",
    describe=lambda p, _r: (f"对 Word（{p.get('scope', 'document')}）应用字体与段落排版", "low"),
)
def _act_format_paragraphs(_atype: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    def run(wd: Any, doc: Any, sel: Any, p: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
        scope = str(p.get("scope", "document")).lower().strip()
        indices = p.get("paragraphIndices")
        with _word_undo_transaction(wd, "段落排版"):
            if scope == "selection":
                word_ops._apply_font_and_paragraph_format(sel.Range, p)
                label = "当前选区"
            elif scope == "paragraphs" and isinstance(indices, list) and indices:
                total_p = int(doc.Paragraphs.Count)
                applied = 0
                for raw_i in indices:
                    idx = int(raw_i)
                    if 1 <= idx <= total_p:
                        word_ops._apply_font_and_paragraph_format(doc.Paragraphs(idx).Range, p)
                        applied += 1
                label = f"指定 {applied} 个段落"
            else:
                word_ops._apply_font_and_paragraph_format(doc.Content, p)
                label = "整篇文档主体"
        return f"已对{label}应用排版格式", [{"kind": "word_native_undo", "documentName": str(doc.Name), "steps": 1}]

    return _run_word_action(run, params)


@register_action(
    "word.auto_typeset",
    "word",
    risk="low",
    describe=lambda p, _r: (f"对整篇 Word 文档执行一键智能排版（{p.get('preset', 'business')}）", "low"),
)
def _act_auto_typeset(_atype: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    def run(wd: Any, doc: Any, _sel: Any, p: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
        preset_key = str(p.get("preset", "business")).lower().strip()
        cfg = dict(word_ops.TYPESET_PRESETS.get(preset_key, word_ops.TYPESET_PRESETS["business"]))
        for key in (
            "titleFont", "titleSize", "titleColor", "headingFont", "bodyFont", "bodySize",
            "bodyColor", "lineSpacing", "spaceAfter", "firstLineIndentChars", "align", "margins",
        ):
            if p.get(key) is not None:
                cfg[key] = p[key]

        with _word_undo_transaction(wd, f"一键排版({preset_key})"):
            word_ops._apply_page_setup(
                doc,
                {
                    "margins": cfg.get("margins", "normal"),
                    "orientation": p.get("orientation"),
                    "headerText": p.get("headerText"),
                    "footerText": p.get("footerText"),
                    "addPageNumbers": p.get("addPageNumbers", True),
                },
            )
            word_ops._apply_font_and_paragraph_format(
                doc.Content,
                {
                    "fontName": cfg["bodyFont"],
                    "fontSize": cfg["bodySize"],
                    "fontColor": cfg["bodyColor"],
                    "lineSpacing": cfg["lineSpacing"],
                    "spaceAfter": cfg["spaceAfter"],
                    "firstLineIndentChars": cfg["firstLineIndentChars"],
                    "align": cfg["align"],
                },
            )
            para_count = int(doc.Paragraphs.Count)
            for idx in range(1, para_count + 1):
                try:
                    para = doc.Paragraphs(idx)
                    txt = str(para.Range.Text or "").replace("\r", "").replace("\x07", "").strip()
                    if not txt:
                        continue
                    style_name = ""
                    try:
                        style_name = str(para.Style.NameLocal or "").lower()
                    except Exception:
                        pass
                    is_title = "title" in style_name or (idx == 1 and len(txt) <= 40 and not txt.endswith(("。", ".", "；", ";")))
                    is_h1 = "heading 1" in style_name or "标题 1" in style_name or bool(re.match(r"^[一二三四五六七八九十]+、", txt))
                    is_h2 = "heading 2" in style_name or "标题 2" in style_name or bool(re.match(r"^（[一二三四五六七八九十]+）|^\d+\.\d+\s+", txt))
                    is_h3 = "heading 3" in style_name or "标题 3" in style_name
                    if is_title and not (is_h1 or is_h2 or is_h3):
                        word_ops._apply_font_and_paragraph_format(para.Range, {"fontName": cfg["titleFont"], "fontSize": cfg["titleSize"], "fontColor": cfg["titleColor"], "bold": True, "align": "center", "firstLineIndentChars": 0, "spaceBefore": 6, "spaceAfter": 12})
                    elif is_h1:
                        word_ops._apply_font_and_paragraph_format(para.Range, {"fontName": cfg["headingFont"], "fontSize": cfg["h1Size"], "fontColor": cfg["headingColor"], "bold": True, "align": "left", "firstLineIndentChars": 0, "spaceBefore": 12, "spaceAfter": 6})
                    elif is_h2:
                        word_ops._apply_font_and_paragraph_format(para.Range, {"fontName": cfg["headingFont"], "fontSize": cfg["h2Size"], "fontColor": cfg["headingColor"], "bold": True, "align": "left", "firstLineIndentChars": 0, "spaceBefore": 8, "spaceAfter": 4})
                    elif is_h3:
                        word_ops._apply_font_and_paragraph_format(para.Range, {"fontName": cfg["headingFont"], "fontSize": cfg["h3Size"], "fontColor": cfg["headingColor"], "bold": True, "align": "left", "firstLineIndentChars": 0, "spaceBefore": 6, "spaceAfter": 3})
                except Exception:
                    continue
            if p.get("formatTables", True):
                for t_idx in range(1, int(doc.Tables.Count) + 1):
                    try:
                        word_ops._format_single_table(
                            doc.Tables(t_idx),
                            {
                                "borders": True,
                                "autoFit": True,
                                "fontName": cfg["bodyFont"],
                                "fontSize": max(9.5, float(cfg["bodySize"]) - 1),
                                "headerFillColor": cfg.get("headerFill"),
                                "headerFontColor": cfg.get("headerFontColor"),
                                "zebraFillColor": cfg.get("zebraFill"),
                            },
                        )
                    except Exception:
                        continue
        return f"已完成全文智能排版（风格：{preset_key}，涵盖标题层级、正文段落、页边距与表格）", [
            {"kind": "word_native_undo", "documentName": str(doc.Name), "steps": 1}
        ]

    return _run_word_action(run, params)


@register_action("word.page_setup", "word", risk="low", summary="设置 Word 页面纸张、分栏、边距、方向与页眉页脚页码")
def _act_page_setup(_atype: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    def run(wd: Any, doc: Any, sel: Any, p: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
        with _word_undo_transaction(wd, "页面设置"):
            word_ops._apply_page_setup(doc, p, sel=sel)
        return "已更新 Word 页面设置（纸张/分栏/页边距/方向/页眉页脚与页码）", [
            {"kind": "word_native_undo", "documentName": str(doc.Name), "steps": 1}
        ]

    return _run_word_action(run, params)


@register_action(
    "word.find_replace",
    "word",
    risk="medium",
    describe=lambda p, _r: (
        f"Word {'选区' if str(p.get('scope', 'document')).lower() == 'selection' else '全文'}查找替换「{p.get('find', '')}」→「{p.get('replaceWith', '')}」",
        "medium",
    ),
)
def _act_find_replace(_atype: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    def run(wd: Any, doc: Any, sel: Any, p: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
        find_text = str(p.get("find") or "")
        replace_with = str(p.get("replaceWith") or "")
        if not find_text:
            raise OfficeBridgeError("word.find_replace 需要提供查找词 find。")
        match_case = bool(p.get("matchCase", False))
        scope = str(p.get("scope", "document")).lower().strip()
        target_rng = sel.Range if scope == "selection" else doc.Content
        # Fix: selection-scoped find/replace MUST use wdFindStop (0) instead of wdFindContinue (1)
        wrap_mode = WD_FIND_STOP if scope == "selection" else 1
        with _word_undo_transaction(wd, "查找替换"):
            find_obj = target_rng.Find
            find_obj.ClearFormatting()
            find_obj.Replacement.ClearFormatting()
            find_obj.Execute(
                FindText=find_text,
                MatchCase=match_case,
                MatchWholeWord=False,
                MatchWildcards=False,
                MatchSoundsLike=False,
                MatchAllWordForms=False,
                Forward=True,
                Wrap=wrap_mode,
                Format=False,
                ReplaceWith=replace_with,
                Replace=WD_REPLACE_ALL,
            )
        scope_label = "选区" if scope == "selection" else "全文"
        return f"已完成{scope_label}查找替换：「{find_text}」→「{replace_with}」", [
            {"kind": "word_native_undo", "documentName": str(doc.Name), "steps": 1}
        ]

    return _run_word_action(run, params)


@register_action("word.insert_page_break", "word", risk="low", summary="在 Word 中插入分页符")
def _act_insert_page_break(_atype: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    def run(wd: Any, doc: Any, sel: Any, p: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
        position = str(p.get("position", "cursor")).lower().strip()
        if position == "end":
            end_pos = max(0, int(doc.Content.End) - 1)
            rng = doc.Range(end_pos, end_pos)
        elif position == "before_paragraph" and p.get("paragraphIndex"):
            p_idx = int(p["paragraphIndex"])
            if 1 <= p_idx <= int(doc.Paragraphs.Count):
                start = int(doc.Paragraphs(p_idx).Range.Start)
                rng = doc.Range(start, start)
            else:
                rng = sel.Range
        else:
            rng = doc.Range(int(sel.End), int(sel.End))
        with _word_undo_transaction(wd, "插入分页符"):
            rng.InsertBreak(Type=WD_PAGE_BREAK)
        return "已插入分页符", [{"kind": "word_native_undo", "documentName": str(doc.Name), "steps": 1}]

    return _run_word_action(run, params)


@register_action("word.format_tables", "word", risk="low", summary="统一美化 Word 表格样式、列宽、行高与跨页断行属性")
def _act_format_tables(_atype: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    def run(wd: Any, doc: Any, sel: Any, p: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
        total_tables = int(doc.Tables.Count)
        if total_tables == 0:
            raise OfficeBridgeError("当前文档中没有可格式化的表格。")
        t_index = p.get("tableIndex")
        scope = str(p.get("scope") or "").lower().strip()
        with _word_undo_transaction(wd, "美化表格"):
            if t_index is not None:
                idx = int(t_index)
                if idx < 1 or idx > total_tables:
                    raise OfficeBridgeError(f"表格序号 {idx} 超出范围（文档共 {total_tables} 个表格）。")
                word_ops._format_single_table(doc.Tables(idx), p)
                msg = f"已更新第 {idx} 个 Word 表格样式与版式属性"
            elif scope in ("current", "active"):
                idx, tbl = _resolve_target_table(doc, sel, None)
                word_ops._format_single_table(tbl, p)
                msg = f"已更新当前第 {idx} 个 Word 表格样式与版式属性"
            else:
                for idx in range(1, total_tables + 1):
                    word_ops._format_single_table(doc.Tables(idx), p)
                msg = f"已统一更新全文全部 {total_tables} 个表格样式与版式属性"
        return msg, [{"kind": "word_native_undo", "documentName": str(doc.Name), "steps": 1}]

    return _run_word_action(run, params)


def _resolve_target_table(doc: Any, sel: Any, table_index: Any) -> tuple[int, Any]:
    total_tables = int(doc.Tables.Count)
    if total_tables == 0:
        raise OfficeBridgeError("当前文档中没有可操作的表格。")
    if table_index is not None:
        idx = int(table_index)
        if idx < 1 or idx > total_tables:
            raise OfficeBridgeError(f"表格序号 {idx} 超出范围（文档共 {total_tables} 个表格）。")
        return idx, doc.Tables(idx)
    in_table = word_ops._safe_info_int(sel, word_ops.WD_WITH_IN_TABLE, 0)
    if in_table:
        sel_start = int(getattr(sel, "Start", 0) or 0)
        best_idx = 0
        best_span: int | None = None
        for idx in range(1, total_tables + 1):
            try:
                tbl = doc.Tables(idx)
                t_start = int(tbl.Range.Start)
                t_end = int(tbl.Range.End)
                if t_start <= sel_start <= t_end:
                    span = t_end - t_start
                    if best_span is None or span < best_span:
                        best_span = span
                        best_idx = idx
            except Exception:
                continue
        if best_idx > 0:
            return best_idx, doc.Tables(best_idx)
    if total_tables == 1:
        return 1, doc.Tables(1)
    raise OfficeBridgeError("文档包含多个表格，请先将光标放入目标表格，或在参数中指定 tableIndex。")


def _iter_table_cells(table: Any) -> list[Any]:
    try:
        return list(table.Range.Cells)
    except Exception:
        cells: list[Any] = []
        r_cnt = int(table.Rows.Count)
        c_cnt = int(table.Columns.Count)
        for r in range(1, r_cnt + 1):
            for c in range(1, c_cnt + 1):
                try:
                    cells.append(table.Cell(r, c))
                except Exception:
                    continue
        return cells


def _clamp_pos_before_cell_end(doc: Any, sel: Any, pos: int) -> int:
    in_table = word_ops._safe_info_int(sel, word_ops.WD_WITH_IN_TABLE, 0)
    if in_table:
        try:
            cell = sel.Cells(1)
            c_start = int(cell.Range.Start)
            raw = str(cell.Range.Text or "")
            body_len = len(word_ops.strip_cell_marker(raw))
            return max(c_start, min(c_start + body_len, pos))
        except Exception:
            pass
    max_end = max(0, int(doc.Content.End) - 1)
    return max(0, min(max_end, pos))


def _apply_anchor_break_in_range(
    doc: Any,
    base_start: int,
    raw_text: str,
    anchor: str,
    position: str,
    break_str: str,
    replace_all: bool,
    is_cell: bool = False,
) -> int:
    body = word_ops.strip_cell_marker(raw_text) if is_cell else raw_text
    if not anchor:
        raise OfficeBridgeError("按锚点文本断行需要提供非空的 anchorText。")
    matches: list[tuple[int, int]] = []
    search_pos = 0
    while True:
        found = body.find(anchor, search_pos)
        if found < 0:
            break
        matches.append((found, found + len(anchor)))
        if not replace_all:
            break
        search_pos = found + max(1, len(anchor))
    if not matches:
        return 0
    for m_start, m_end in reversed(matches):
        if position == "before_text":
            rng = doc.Range(base_start + m_start, base_start + m_start)
            rng.Text = break_str
        elif position == "after_text":
            rng = doc.Range(base_start + m_end, base_start + m_end)
            rng.Text = break_str
        else:
            rng = doc.Range(base_start + m_start, base_start + m_end)
            rng.Text = break_str
    return len(matches)


def _resolve_indices(params: dict[str, Any], list_key: str, single_key: str, start_key: str, end_key: str, max_val: int, label: str) -> list[int]:
    indices: list[int] = []
    raw_list = params.get(list_key)
    if isinstance(raw_list, list) and raw_list:
        for item in raw_list:
            idx = int(item)
            if idx < 1 or idx > max_val:
                raise OfficeBridgeError(f"{label}序号 {idx} 超出范围（1–{max_val}）。")
            indices.append(idx)
    elif params.get(start_key) is not None and params.get(end_key) is not None:
        sr = int(params[start_key])
        er = int(params[end_key])
        if sr > er:
            sr, er = er, sr
        if sr < 1 or er > max_val:
            raise OfficeBridgeError(f"{label}范围 {sr}–{er} 超出有效范围（1–{max_val}）。")
        indices = list(range(sr, er + 1))
    elif params.get(single_key) is not None:
        idx = int(params[single_key])
        if idx < 1 or idx > max_val:
            raise OfficeBridgeError(f"{label}序号 {idx} 超出范围（1–{max_val}）。")
        indices = [idx]
    return sorted(set(indices), reverse=True)


def _desc_insert_break(params: dict[str, Any], _raw: str) -> tuple[str, str]:
    btype = str(params.get("breakType", "line")).lower().strip()
    pos = str(params.get("position", "cursor")).lower().strip()
    label_map = {
        "line": "软换行",
        "paragraph": "段落换行",
        "page": "分页符",
        "column": "分栏符",
        "section_next": "分节符（下一页）",
        "section_continuous": "分节符（连续）",
    }
    b_label = label_map.get(btype, btype)
    anchor = str(params.get("anchorText") or "")
    if anchor:
        return f"在「{anchor[:20]}」处执行 {pos} 插入{b_label}", "low"
    return f"在 {pos} 位置插入{b_label}", "low"


@register_action("word.insert_break", "word", risk="low", describe=_desc_insert_break)
def _act_insert_break(_atype: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    def run(wd: Any, doc: Any, sel: Any, p: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
        break_type = str(p.get("breakType", "line")).lower().strip()
        position = str(p.get("position", "cursor")).lower().strip()
        count = max(1, min(5, int(p.get("count") or 1)))
        replace_all = bool(p.get("replaceAll", False))

        with _word_undo_transaction(wd, "插入断行/分隔符"):
            if break_type in WD_BREAK_MAP:
                if position == "end":
                    end_pos = max(0, int(doc.Content.End) - 1)
                    rng = doc.Range(end_pos, end_pos)
                elif position == "before_paragraph" and p.get("paragraphIndex"):
                    p_idx = int(p["paragraphIndex"])
                    if 1 <= p_idx <= int(doc.Paragraphs.Count):
                        s = int(doc.Paragraphs(p_idx).Range.Start)
                        rng = doc.Range(s, s)
                    else:
                        raise OfficeBridgeError(f"段落号 {p_idx} 超出范围。")
                elif position == "after_paragraph" and p.get("paragraphIndex"):
                    p_idx = int(p["paragraphIndex"])
                    if 1 <= p_idx <= int(doc.Paragraphs.Count):
                        p_rng = doc.Paragraphs(p_idx).Range
                        raw_p = str(p_rng.Text or "")
                        e = int(p_rng.End)
                        if raw_p.endswith("\r\x07"):
                            e = max(int(p_rng.Start), e - 2)
                        elif raw_p.endswith("\r"):
                            e = max(int(p_rng.Start), e - 1)
                        rng = doc.Range(e, e)
                    else:
                        raise OfficeBridgeError(f"段落号 {p_idx} 超出范围。")
                elif position == "before_selection":
                    s = int(sel.Start)
                    rng = doc.Range(s, s)
                else:
                    e = _clamp_pos_before_cell_end(doc, sel, int(sel.End))
                    rng = doc.Range(e, e)
                for _ in range(count):
                    rng.InsertBreak(Type=WD_BREAK_MAP[break_type])
                return f"已插入 {count} 个 {break_type} 分隔符", [
                    {"kind": "word_native_undo", "documentName": str(doc.Name), "steps": 1}
                ]

            if break_type not in ("line", "paragraph"):
                raise OfficeBridgeError(f"不支持的 breakType: {break_type}")
            break_unit = SOFT_LINE_BREAK if break_type == "line" else PARA_BREAK
            break_str = break_unit * count
            break_label = "软换行(Shift+Enter)" if break_type == "line" else "段落换行(Enter)"

            if position in ("before_text", "after_text", "replace_text"):
                anchor = str(p.get("anchorText") or "")
                if not anchor:
                    raise OfficeBridgeError("按锚点文本断行需要提供 anchorText 参数。")
                scope = str(p.get("scope") or "").lower().strip()
                if not scope:
                    if p.get("row") is not None and p.get("col") is not None:
                        scope = "cell"
                    elif p.get("tableIndex") is not None:
                        scope = "table"
                    elif word_ops._safe_info_int(sel, word_ops.WD_WITH_IN_TABLE, 0):
                        scope = "cell"
                    elif int(sel.End) > int(sel.Start):
                        scope = "selection"
                    elif p.get("paragraphIndex") is not None:
                        scope = "paragraph"
                    else:
                        scope = "paragraph"

                total_hits = 0
                if scope == "table":
                    t_idx, tbl = _resolve_target_table(doc, sel, p.get("tableIndex"))
                    cells = _iter_table_cells(tbl)
                    cells.sort(key=lambda c: int(c.Range.Start), reverse=True)
                    for cell in cells:
                        total_hits += _apply_anchor_break_in_range(
                            doc,
                            int(cell.Range.Start),
                            str(cell.Range.Text or ""),
                            anchor,
                            position,
                            break_str,
                            replace_all,
                            is_cell=True,
                        )
                    if total_hits == 0:
                        raise OfficeBridgeError(f"在第 {t_idx} 个表格中未找到锚点文本「{anchor}」。")
                    return f"已在第 {t_idx} 个表格的 {total_hits} 处「{anchor}」插入{break_label}", [
                        {"kind": "word_native_undo", "documentName": str(doc.Name), "steps": 1}
                    ]

                if scope == "cell":
                    if p.get("row") is not None and p.get("col") is not None:
                        _t_idx, tbl = _resolve_target_table(doc, sel, p.get("tableIndex"))
                        cell = tbl.Cell(int(p["row"]), int(p["col"]))
                    else:
                        try:
                            cell = sel.Cells(1)
                        except Exception as err:
                            raise OfficeBridgeError("当前光标不在单元格内，请指定 tableIndex/row/col。") from err
                    total_hits = _apply_anchor_break_in_range(
                        doc,
                        int(cell.Range.Start),
                        str(cell.Range.Text or ""),
                        anchor,
                        position,
                        break_str,
                        replace_all,
                        is_cell=True,
                    )
                    if total_hits == 0:
                        raise OfficeBridgeError(f"在目标单元格中未找到锚点文本「{anchor}」。")
                    return f"已在单元格内 {total_hits} 处「{anchor}」插入{break_label}", [
                        {"kind": "word_native_undo", "documentName": str(doc.Name), "steps": 1}
                    ]

                if scope == "selection":
                    raw_sel = str(sel.Text or "")
                    is_cell_sel = raw_sel.endswith("\r\x07") or raw_sel.endswith("\x07")
                    total_hits = _apply_anchor_break_in_range(
                        doc, int(sel.Start), raw_sel, anchor, position, break_str, replace_all, is_cell=is_cell_sel
                    )
                    if total_hits == 0:
                        raise OfficeBridgeError(f"在当前选区中未找到锚点文本「{anchor}」。")
                    return f"已在选区内 {total_hits} 处「{anchor}」插入{break_label}", [
                        {"kind": "word_native_undo", "documentName": str(doc.Name), "steps": 1}
                    ]

                if scope == "document":
                    raw_doc = str(doc.Content.Text or "")
                    total_hits = _apply_anchor_break_in_range(
                        doc, int(doc.Content.Start), raw_doc, anchor, position, break_str, replace_all, is_cell=False
                    )
                    if total_hits == 0:
                        raise OfficeBridgeError(f"在整篇文档中未找到锚点文本「{anchor}」。")
                    return f"已在全文 {total_hits} 处「{anchor}」插入{break_label}", [
                        {"kind": "word_native_undo", "documentName": str(doc.Name), "steps": 1}
                    ]

                if p.get("paragraphIndex") is not None:
                    p_idx = int(p["paragraphIndex"])
                    if p_idx < 1 or p_idx > int(doc.Paragraphs.Count):
                        raise OfficeBridgeError(f"段落号 {p_idx} 超出范围。")
                    p_rng = doc.Paragraphs(p_idx).Range
                else:
                    p_rng = sel.Paragraphs(1).Range
                raw_p = str(p_rng.Text or "")
                is_cell_p = raw_p.endswith("\r\x07") or raw_p.endswith("\x07")
                total_hits = _apply_anchor_break_in_range(
                    doc, int(p_rng.Start), raw_p, anchor, position, break_str, replace_all, is_cell=is_cell_p
                )
                if total_hits == 0:
                    raise OfficeBridgeError(f"在目标段落中未找到锚点文本「{anchor}」。")
                return f"已在段落内 {total_hits} 处「{anchor}」插入{break_label}", [
                    {"kind": "word_native_undo", "documentName": str(doc.Name), "steps": 1}
                ]

            if position in ("before_paragraph", "after_paragraph"):
                if p.get("paragraphIndex") is not None:
                    p_idx = int(p["paragraphIndex"])
                    if p_idx < 1 or p_idx > int(doc.Paragraphs.Count):
                        raise OfficeBridgeError(f"段落号 {p_idx} 超出范围。")
                    p_rng = doc.Paragraphs(p_idx).Range
                else:
                    p_rng = sel.Paragraphs(1).Range
                if position == "before_paragraph":
                    pos = int(p_rng.Start)
                else:
                    raw_p = str(p_rng.Text or "")
                    pos = int(p_rng.End)
                    if raw_p.endswith("\r\x07"):
                        pos = max(int(p_rng.Start), pos - 2)
                    elif raw_p.endswith("\r"):
                        pos = max(int(p_rng.Start), pos - 1)
                doc.Range(pos, pos).Text = break_str
                return f"已在段落边界插入{break_label}", [
                    {"kind": "word_native_undo", "documentName": str(doc.Name), "steps": 1}
                ]

            if position == "end":
                end_pos = max(0, int(doc.Content.End) - 1)
                doc.Range(end_pos, end_pos).Text = break_str
                return f"已在文档末尾插入{break_label}", [
                    {"kind": "word_native_undo", "documentName": str(doc.Name), "steps": 1}
                ]

            sel_start = int(sel.Start)
            sel_end = int(sel.End)
            if position == "replace_selection" or (position == "cursor" and bool(p.get("replaceSelection", False)) and sel_end > sel_start):
                raw_sel = str(sel.Text or "")
                if raw_sel.endswith("\r\x07"):
                    sel_end = max(sel_start, sel_end - 2)
                elif raw_sel.endswith("\x07"):
                    sel_end = max(sel_start, sel_end - 1)
                doc.Range(sel_start, sel_end).Text = break_str
                return f"已将选区替换为{break_label}", [
                    {"kind": "word_native_undo", "documentName": str(doc.Name), "steps": 1}
                ]
            if position == "before_selection":
                pos = _clamp_pos_before_cell_end(doc, sel, sel_start)
            else:
                pos = _clamp_pos_before_cell_end(doc, sel, sel_end)
            doc.Range(pos, pos).Text = break_str
            return f"已在选定位置插入{break_label}", [
                {"kind": "word_native_undo", "documentName": str(doc.Name), "steps": 1}
            ]

    return _run_word_action(run, params)


def _desc_edit_table_structure(params: dict[str, Any], _raw: str) -> tuple[str, str]:
    op = str(params.get("operation") or "").lower().strip()
    t_idx = params.get("tableIndex")
    t_label = f"第 {t_idx} 个表格" if t_idx is not None else "当前表格"
    op_labels = {
        "add_rows": "新增行",
        "delete_rows": "删除行",
        "add_columns": "新增列",
        "delete_columns": "删除列",
        "resize": "调整行列尺寸",
        "merge_cells": "合并单元格",
        "split_cell": "拆分单元格",
        "split_table": "拆分表格",
        "delete_table": "删除表格",
    }
    label = op_labels.get(op, f"结构操作({op})")
    risk = "medium"
    if op in ("delete_table", "delete_rows", "delete_columns"):
        risk = "high"
    elif op == "resize" and (params.get("targetRows") is not None or params.get("targetCols") is not None):
        risk = "high"
    return f"对 Word {t_label}执行{label}", risk


def _add_single_row(wd: Any, table: Any, before_row: int | None = None, after_row: int | None = None) -> None:
    row_count = int(table.Rows.Count)
    if before_row is not None and 1 <= before_row <= row_count:
        try:
            table.Rows.Add(BeforeRow=table.Rows(before_row))
            return
        except Exception:
            table.Cell(before_row, 1).Select()
            wd.Selection.InsertRowsAbove(1)
            return
    if after_row is not None and 1 <= after_row <= row_count:
        if after_row < row_count:
            try:
                table.Rows.Add(BeforeRow=table.Rows(after_row + 1))
                return
            except Exception:
                pass
        table.Cell(after_row, 1).Select()
        wd.Selection.InsertRowsBelow(1)
        return
    try:
        table.Rows.Add()
    except Exception:
        table.Cell(row_count, 1).Select()
        wd.Selection.InsertRowsBelow(1)


def _delete_single_row(wd: Any, table: Any, row_idx: int) -> None:
    try:
        table.Rows(row_idx).Delete()
    except Exception:
        table.Cell(row_idx, 1).Select()
        wd.Selection.Rows.Delete()


def _add_single_col(wd: Any, table: Any, before_col: int | None = None, after_col: int | None = None) -> None:
    col_count = int(table.Columns.Count)
    if before_col is not None and 1 <= before_col <= col_count:
        try:
            table.Columns.Add(BeforeColumn=table.Columns(before_col))
            return
        except Exception:
            table.Cell(1, before_col).Select()
            wd.Selection.InsertColumns()
            return
    if after_col is not None and 1 <= after_col <= col_count:
        if after_col < col_count:
            try:
                table.Columns.Add(BeforeColumn=table.Columns(after_col + 1))
                return
            except Exception:
                pass
        table.Cell(1, after_col).Select()
        wd.Selection.InsertColumnsRight()
        return
    try:
        table.Columns.Add()
    except Exception:
        table.Cell(1, col_count).Select()
        wd.Selection.InsertColumnsRight()


def _delete_single_col(wd: Any, table: Any, col_idx: int) -> None:
    try:
        table.Columns(col_idx).Delete()
    except Exception:
        table.Cell(1, col_idx).Select()
        wd.Selection.Columns.Delete()


@register_action("word.edit_table_structure", "word", risk="medium", describe=_desc_edit_table_structure)
def _act_edit_table_structure(_atype: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    def run(wd: Any, doc: Any, sel: Any, p: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
        op = str(p.get("operation") or "").lower().strip()
        t_idx, table = _resolve_target_table(doc, sel, p.get("tableIndex"))
        snap = [{"kind": "word_native_undo", "documentName": str(doc.Name), "steps": 1}]

        with _word_undo_transaction(wd, f"表格结构({op})"):
            row_count = int(table.Rows.Count)
            col_count = int(table.Columns.Count)

            if op == "add_rows":
                cnt = max(1, min(50, int(p.get("count") or 1)))
                before_row = int(p["beforeRow"]) if p.get("beforeRow") is not None else None
                after_row = int(p["afterRow"]) if p.get("afterRow") is not None else None
                for _ in range(cnt):
                    _add_single_row(wd, table, before_row=before_row, after_row=after_row)
                return f"已在第 {t_idx} 个表格新增 {cnt} 行（当前共 {int(table.Rows.Count)} 行）", snap

            if op == "delete_rows":
                indices = _resolve_indices(p, "rowIndices", "rowIndex", "startRow", "endRow", row_count, "行")
                if not indices:
                    cur_r = word_ops._safe_info_int(sel, word_ops.WD_START_ROW, 0)
                    if 1 <= cur_r <= row_count:
                        indices = [cur_r]
                    else:
                        raise OfficeBridgeError("请指定要删除的行号（rowIndex / rowIndices / startRow+endRow）。")
                if row_count - len(indices) < 1:
                    raise OfficeBridgeError("不能删空全部行；如需删除整个表格请使用 operation: 'delete_table'。")
                for ri in indices:
                    _delete_single_row(wd, table, ri)
                return f"已从第 {t_idx} 个表格删除 {len(indices)} 行（剩余 {int(table.Rows.Count)} 行）", snap

            if op == "add_columns":
                cnt = max(1, min(30, int(p.get("count") or 1)))
                before_col = int(p["beforeCol"]) if p.get("beforeCol") is not None else None
                after_col = int(p["afterCol"]) if p.get("afterCol") is not None else None
                for _ in range(cnt):
                    _add_single_col(wd, table, before_col=before_col, after_col=after_col)
                return f"已在第 {t_idx} 个表格新增 {cnt} 列（当前共 {int(table.Columns.Count)} 列）", snap

            if op == "delete_columns":
                indices = _resolve_indices(p, "colIndices", "colIndex", "startCol", "endCol", col_count, "列")
                if not indices:
                    cur_c = word_ops._safe_info_int(sel, word_ops.WD_START_COL, 0)
                    if 1 <= cur_c <= col_count:
                        indices = [cur_c]
                    else:
                        raise OfficeBridgeError("请指定要删除的列号（colIndex / colIndices / startCol+endCol）。")
                if col_count - len(indices) < 1:
                    raise OfficeBridgeError("不能删空全部列；如需删除整个表格请使用 operation: 'delete_table'。")
                for ci in indices:
                    _delete_single_col(wd, table, ci)
                return f"已从第 {t_idx} 个表格删除 {len(indices)} 列（剩余 {int(table.Columns.Count)} 列）", snap

            if op == "resize":
                t_rows = max(1, min(200, int(p["targetRows"]))) if p.get("targetRows") is not None else row_count
                t_cols = max(1, min(50, int(p["targetCols"]))) if p.get("targetCols") is not None else col_count
                while int(table.Rows.Count) < t_rows:
                    _add_single_row(wd, table)
                while int(table.Rows.Count) > t_rows:
                    _delete_single_row(wd, table, int(table.Rows.Count))
                while int(table.Columns.Count) < t_cols:
                    _add_single_col(wd, table)
                while int(table.Columns.Count) > t_cols:
                    _delete_single_col(wd, table, int(table.Columns.Count))
                return f"已将第 {t_idx} 个表格调整为 {int(table.Rows.Count)}×{int(table.Columns.Count)}（原 {row_count}×{col_count}）", snap

            if op == "merge_cells":
                if all(p.get(k) is not None for k in ("startRow", "startCol", "endRow", "endCol")):
                    sr = int(p["startRow"])
                    sc = int(p["startCol"])
                    er = int(p["endRow"])
                    ec = int(p["endCol"])
                    table.Cell(sr, sc).Merge(MergeTo=table.Cell(er, ec))
                    return f"已合并第 {t_idx} 个表格区域 ({sr},{sc})–({er},{ec})", snap
                try:
                    sel_cells_count = int(sel.Cells.Count)
                except Exception:
                    sel_cells_count = 0
                if sel_cells_count > 1:
                    sel.Cells.Merge()
                    return f"已合并当前选中的 {sel_cells_count} 个单元格", snap
                raise OfficeBridgeError("merge_cells 需要提供 startRow/startCol/endRow/endCol，或在 Word 中选中多个单元格。")

            if op == "split_cell":
                if p.get("row") is not None and p.get("col") is not None:
                    r_idx = int(p["row"])
                    c_idx = int(p["col"])
                    cell = table.Cell(r_idx, c_idx)
                else:
                    r_idx = word_ops._safe_info_int(sel, word_ops.WD_START_ROW, 0)
                    c_idx = word_ops._safe_info_int(sel, word_ops.WD_START_COL, 0)
                    try:
                        cell = sel.Cells(1)
                    except Exception as err:
                        if r_idx >= 1 and c_idx >= 1:
                            cell = table.Cell(r_idx, c_idx)
                        else:
                            raise OfficeBridgeError("请先将光标放入要拆分的单元格，或指定 row 和 col。") from err
                if r_idx < 1 or c_idx < 1:
                    r_idx = 1
                    c_idx = 1
                num_rows = max(1, min(20, int(p.get("numRows") or 1)))
                num_cols = max(1, min(20, int(p.get("numCols") or 2)))
                if num_rows == 1 and num_cols == 1:
                    raise OfficeBridgeError("numRows 和 numCols 不能同时为 1。")
                merge_before = bool(p.get("mergeBeforeSplit", False))

                raw_cell = str(cell.Range.Text or "")
                body_cell = word_ops.strip_cell_marker(raw_cell)
                split_at_cursor = bool(p.get("splitAtCursor", False))
                split_delim = str(p.get("splitContentBy") or "")
                left_text: str | None = None
                right_text: str | None = None
                parts: list[str] | None = None

                if split_at_cursor:
                    cell_start = int(cell.Range.Start)
                    rel_s = max(0, min(len(body_cell), int(sel.Start) - cell_start))
                    rel_e = max(rel_s, min(len(body_cell), int(sel.End) - cell_start))
                    left_text = body_cell[:rel_s]
                    right_text = body_cell[rel_e:]
                elif split_delim:
                    total_slots = num_rows * num_cols
                    raw_parts = body_cell.split(split_delim)
                    if len(raw_parts) > total_slots:
                        parts = raw_parts[: total_slots - 1] + [split_delim.join(raw_parts[total_slots - 1 :])]
                    else:
                        parts = raw_parts

                try:
                    cell.Split(NumRows=num_rows, NumColumns=num_cols, MergeBeforeSplit=merge_before)
                except TypeError:
                    cell.Split(num_rows, num_cols)

                if split_at_cursor and left_text is not None and right_text is not None:
                    table.Cell(r_idx, c_idx).Range.Text = left_text
                    if num_rows >= 2:
                        table.Cell(r_idx + 1, c_idx).Range.Text = right_text
                    else:
                        table.Cell(r_idx, c_idx + 1).Range.Text = right_text
                    return f"已按光标位置将单元格 ({r_idx},{c_idx}) 拆分为 {num_rows}×{num_cols} 并分配前后文本", snap

                if parts is not None:
                    for idx_part, part_txt in enumerate(parts):
                        dr = idx_part // num_cols
                        dc = idx_part % num_cols
                        if dr < num_rows and dc < num_cols:
                            table.Cell(r_idx + dr, c_idx + dc).Range.Text = part_txt
                    return f"已将单元格 ({r_idx},{c_idx}) 拆分为 {num_rows}×{num_cols} 并按分隔符分配内容", snap

                return f"已将第 {t_idx} 个表格单元格 ({r_idx},{c_idx}) 拆分为 {num_rows}×{num_cols}", snap

            if op == "split_table":
                before_row = int(p["beforeRow"]) if p.get("beforeRow") is not None else word_ops._safe_info_int(sel, word_ops.WD_START_ROW, 0)
                if before_row < 2 or before_row > row_count:
                    raise OfficeBridgeError(f"split_table 的 beforeRow 必须在 2 到 {row_count} 之间（当前：{before_row}）。")
                table.Split(BeforeRow=before_row)
                return f"已在第 {before_row} 行前将第 {t_idx} 个表格拆分为两个独立表格", snap

            if op == "delete_table":
                table.Delete()
                return f"已删除第 {t_idx} 个 Word 表格", snap

            raise OfficeBridgeError(f"不支持的表格结构操作: {op}")

    return _run_word_action(run, params)


@register_action("word.update_table_cells", "word", risk="medium", summary="精确批量更新 Word 表格单元格内容与局部格式")
def _act_update_table_cells(_atype: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    def run(wd: Any, doc: Any, sel: Any, p: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
        t_idx, table = _resolve_target_table(doc, sel, p.get("tableIndex"))
        line_break_mode = str(p.get("lineBreakMode", "paragraph")).lower().strip()
        cells_list = p.get("cells")
        values = p.get("values")
        if not (isinstance(cells_list, list) and cells_list) and not (isinstance(values, list) and values):
            raise OfficeBridgeError("word.update_table_cells 需要提供 cells 或 values。")

        def _encode_text(val: Any) -> str:
            txt = "" if val is None else str(val)
            if line_break_mode == "soft":
                return txt.replace("\r\n", SOFT_LINE_BREAK).replace("\n", SOFT_LINE_BREAK)
            return txt

        updated = 0
        with _word_undo_transaction(wd, "更新表格单元格"):
            if isinstance(cells_list, list):
                for item in cells_list:
                    if not isinstance(item, dict):
                        continue
                    r = int(item.get("row", 0))
                    c = int(item.get("col", 0))
                    if r < 1 or c < 1:
                        continue
                    cell = table.Cell(r, c)
                    if "text" in item:
                        cell.Range.Text = _encode_text(item["text"])
                    word_ops._apply_font_and_paragraph_format(cell.Range, item)
                    if item.get("fillColor"):
                        try:
                            cell.Shading.BackgroundPatternColor = hex_to_bgr_int(str(item["fillColor"]))
                        except Exception:
                            pass
                    if item.get("verticalAlign"):
                        v_val = word_ops.WD_CELL_ALIGN_VERTICAL_MAP.get(str(item["verticalAlign"]).lower().strip())
                        if v_val is not None:
                            try:
                                cell.VerticalAlignment = v_val
                            except Exception:
                                pass
                    updated += 1

            if isinstance(values, list) and values:
                start_r = max(1, int(p.get("startRow") or 1))
                start_c = max(1, int(p.get("startCol") or 1))
                for dr, row_vals in enumerate(values):
                    row_seq = row_vals if isinstance(row_vals, list) else [row_vals]
                    for dc, val in enumerate(row_seq):
                        table.Cell(start_r + dr, start_c + dc).Range.Text = _encode_text(val)
                        updated += 1

        return f"已更新第 {t_idx} 个表格的 {updated} 个单元格", [
            {"kind": "word_native_undo", "documentName": str(doc.Name), "steps": 1}
        ]

    return _run_word_action(run, params)


@register_action(
    "word.add_comment",
    "word",
    risk="low",
    describe=lambda p, _r: (f"添加 Word 批注：{str(p.get('text', ''))[:30]}", "low"),
)
def _act_add_comment(_atype: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    def run(_wd: Any, doc: Any, sel: Any, p: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
        comment_text = str(p.get("text") or "").strip()
        if not comment_text:
            raise OfficeBridgeError("word.add_comment 需要提供批注内容 text。")
        doc.Comments.Add(Range=sel.Range, Text=comment_text)
        return f"已添加审阅批注：{comment_text[:30]}", [
            {"kind": "word_delete_comment", "documentName": str(doc.Name), "commentIndex": int(doc.Comments.Count)}
        ]

    return _run_word_action(run, params)


@register_action(
    "word.set_track_changes",
    "word",
    risk="low",
    describe=lambda p, _r: ("开启 Word 修订留痕模式" if p.get("enabled", True) else "关闭 Word 修订留痕模式", "low"),
)
def _act_set_track_changes(_atype: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    def run(_wd: Any, doc: Any, _sel: Any, p: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
        enabled = bool(p.get("enabled", True))
        old_state = bool(getattr(doc, "TrackRevisions", False))
        doc.TrackRevisions = enabled
        if bool(p.get("showRevisions", enabled)):
            try:
                doc.ShowRevisions = enabled
            except Exception:
                pass
        state_label = "开启" if enabled else "关闭"
        prev_label = "已开启" if old_state else "已关闭"
        return f"已{state_label} Word 修订模式（原状态：{prev_label}）", [
            {"kind": "word_track_changes", "documentName": str(doc.Name), "oldState": old_state}
        ]

    return _run_word_action(run, params)


@register_action("word.export_comments", "word", risk="low", summary="提取并汇总 Word 全文审阅批注")
def _act_export_comments(_atype: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    def run(_wd: Any, doc: Any, _sel: Any, _p: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
        total_comments = int(doc.Comments.Count)
        if total_comments == 0:
            return f"当前文档「{doc.Name}」暂无审阅批注。", []
        items = []
        for idx in range(1, min(total_comments, 50) + 1):
            cm = doc.Comments(idx)
            author = str(getattr(cm, "Author", "") or "审阅人").strip()
            scope_txt = str(getattr(cm.Scope, "Text", "") or "").replace("\r", " ").strip()[:80]
            body_txt = str(getattr(cm.Range, "Text", "") or "").replace("\r", " ").strip()
            items.append(f"{idx}. [{author}] 「{scope_txt}」→ {body_txt}")
        summary = f"已提取 {total_comments} 条批注：\n" + "\n".join(items)
        if total_comments > 50:
            summary += f"\n…（其余 {total_comments - 50} 条已省略）"
        return summary, []

    return _run_word_action(run, params)
