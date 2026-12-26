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
        old_text = str(sel.Text or "")
        with _word_undo_transaction(wd, "替换选区文本"):
            rng = sel.Range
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


@register_action("word.page_setup", "word", risk="low", summary="设置 Word 页面边距、纸张方向与页眉页脚页码")
def _act_page_setup(_atype: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    def run(wd: Any, doc: Any, _sel: Any, p: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
        with _word_undo_transaction(wd, "页面设置"):
            word_ops._apply_page_setup(doc, p)
        return "已更新 Word 页面设置（页边距/方向/页眉页脚与页码）", [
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


@register_action("word.format_tables", "word", risk="low", summary="统一美化 Word 文档中的表格样式与列宽")
def _act_format_tables(_atype: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    def run(wd: Any, doc: Any, _sel: Any, p: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
        total_tables = int(doc.Tables.Count)
        if total_tables == 0:
            raise OfficeBridgeError("当前文档中没有可格式化的表格。")
        t_index = p.get("tableIndex")
        with _word_undo_transaction(wd, "美化表格"):
            if t_index is not None:
                idx = int(t_index)
                if idx < 1 or idx > total_tables:
                    raise OfficeBridgeError(f"表格序号 {idx} 超出范围（文档共 {total_tables} 个表格）。")
                word_ops._format_single_table(doc.Tables(idx), p)
                msg = f"已美化第 {idx} 个 Word 表格"
            else:
                for idx in range(1, total_tables + 1):
                    word_ops._format_single_table(doc.Tables(idx), p)
                msg = f"已统一美化全文全部 {total_tables} 个表格"
        return msg, [{"kind": "word_native_undo", "documentName": str(doc.Name), "steps": 1}]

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
