from __future__ import annotations

import re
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
WD_AUTOFIT_WINDOW = 2
WD_HEADER_FOOTER_PRIMARY = 1
WD_ALIGN_PAGE_NUMBER_CENTER = 1

CM_TO_PT = 28.3465

MARGIN_PRESETS_CM: dict[str, tuple[float, float, float, float]] = {
    "normal": (2.54, 2.54, 3.18, 3.18),
    "narrow": (1.27, 1.27, 1.27, 1.27),
    "moderate": (2.54, 2.54, 1.91, 1.91),
    "wide": (2.54, 2.54, 5.08, 5.08),
    "official": (3.7, 3.5, 2.8, 2.6),  # GB/T 9704 公文版心页边距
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
    if allow_create:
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


def _format_single_table(table: Any, params: dict[str, Any]) -> None:
    try:
        if params.get("borders", True):
            table.Borders.Enable = True
    except Exception:
        pass
    try:
        if params.get("autoFit", True):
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


def _apply_page_setup(doc: Any, params: dict[str, Any]) -> None:
    ps = doc.PageSetup
    orient = str(params.get("orientation") or "").lower().strip()
    if orient == "landscape":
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
    if params.get("topCm") is not None:
        ps.TopMargin = float(params["topCm"]) * CM_TO_PT
    if params.get("bottomCm") is not None:
        ps.BottomMargin = float(params["bottomCm"]) * CM_TO_PT
    if params.get("leftCm") is not None:
        ps.LeftMargin = float(params["leftCm"]) * CM_TO_PT
    if params.get("rightCm") is not None:
        ps.RightMargin = float(params["rightCm"]) * CM_TO_PT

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
                ftr.PageNumbers.Add(
                    PageNumberAlignment=WD_ALIGN_PAGE_NUMBER_CENTER,
                    FirstPage=True,
                )
            except Exception:
                pass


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

        ctx_start = max(0, sel_start - 300)
        ctx_end = min(int(doc.Content.End), sel_end + 300)
        cursor_context = ""
        try:
            cursor_context = str(doc.Range(ctx_start, ctx_end).Text or "").replace("\r", "\n")
        except Exception:
            cursor_context = sel_text or current_paragraph_text

        para_count = int(doc.Paragraphs.Count)
        table_count = int(doc.Tables.Count)
        section_count = int(doc.Sections.Count)
        try:
            page_count = int(doc.ComputeStatistics(2))
        except Exception:
            page_count = 1
        try:
            word_count = int(doc.ComputeStatistics(0))
        except Exception:
            word_count = len(str(doc.Content.Text or "").strip())

        # Collect document body outline (up to 80 non-empty paragraphs) so AI can see & edit whole document
        outline: list[dict[str, Any]] = []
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
                    style_name = ""
                is_heading = any(
                    k in style_name.lower()
                    for k in ("heading", "title", "标题")
                )
                if len(outline) < 60:
                    outline.append(
                        {
                            "index": idx,
                            "style": style_name,
                            "isHeading": is_heading,
                            "text": raw[:160],
                        }
                    )
                if preview_len < 5000:
                    line = f"[P{idx}{f'·{style_name}' if is_heading else ''}] {raw}"
                    preview_chunks.append(line)
                    preview_len += len(line) + 1
            except Exception:
                continue

        return {
            "app": "word",
            "connected": True,
            "documentName": str(doc.Name),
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
            "cursorContext": cursor_context[:1500],
            "documentOutline": outline,
            "documentPreview": "\n".join(preview_chunks)[:5200],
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

    if kind == "word_full_text":
        doc.Content.Text = str(snap.get("oldText") or "")
        return f"已恢复 Word 文档「{doc.Name}」的原有全文内容"

    if kind == "word_delete_table":
        idx = int(snap["tableIndex"])
        if 1 <= idx <= int(doc.Tables.Count):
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

        if action_type == "word.replace_document":
            old_text = str(doc.Content.Text or "")
            blocks = params.get("blocks")
            raw_text = params.get("text")

            snapshots.append(
                {
                    "kind": "word_full_text",
                    "documentName": str(doc.Name),
                    "oldText": old_text,
                }
            )

            doc.Content.Text = ""
            if isinstance(blocks, list) and blocks:
                for b_idx, blk in enumerate(blocks):
                    if not isinstance(blk, dict):
                        continue
                    b_text = str(blk.get("text") or "")
                    b_type = str(blk.get("type") or "normal").lower().strip()
                    end_pos = max(0, int(doc.Content.End) - 1)
                    rng = doc.Range(end_pos, end_pos)
                    rng.Text = (("\n" if b_idx > 0 else "") + b_text)
                    target_rng = doc.Paragraphs(int(doc.Paragraphs.Count)).Range
                    if b_type in WD_STYLE_MAP:
                        try:
                            target_rng.Style = WD_STYLE_MAP[b_type]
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
                    rng.Text = (("\n" if l_idx > 0 else "") + content_line)
                    p_rng = doc.Paragraphs(int(doc.Paragraphs.Count)).Range
                    if style_key in WD_STYLE_MAP:
                        try:
                            p_rng.Style = WD_STYLE_MAP[style_key]
                        except Exception:
                            pass
                    if is_bullet:
                        try:
                            p_rng.ListFormat.ApplyBulletDefault()
                        except Exception:
                            pass
            else:
                doc.Content.Text = text_str
            return f"已更新整篇 Word 文档主体（{len(text_str)} 字）", snapshots

        if action_type == "word.update_paragraph":
            p_idx = int(params.get("paragraphIndex", 1))
            total_p = int(doc.Paragraphs.Count)
            if p_idx < 1 or p_idx > total_p:
                raise OfficeBridgeError(f"段落号 {p_idx} 超出范围（文档共 {total_p} 段）。")
            mode = str(params.get("mode", "replace")).lower().strip()
            text = str(params.get("text", ""))
            style_key = str(params.get("style", "")).lower().strip()

            target_para = doc.Paragraphs(p_idx)
            p_rng = target_para.Range
            old_text = str(p_rng.Text or "")
            start = int(p_rng.Start)

            if mode == "delete":
                p_rng.Delete()
                snapshots.append(
                    {
                        "kind": "word_range_text",
                        "documentName": str(doc.Name),
                        "start": start,
                        "newEnd": start,
                        "oldText": old_text,
                    }
                )
                return f"已删除第 {p_idx} 段", snapshots

            if mode == "insert_before":
                ins_rng = doc.Range(start, start)
                ins_rng.Text = text + "\n"
                if style_key in WD_STYLE_MAP:
                    try:
                        ins_rng.Style = WD_STYLE_MAP[style_key]
                    except Exception:
                        pass
                snapshots.append(
                    {
                        "kind": "word_range_text",
                        "documentName": str(doc.Name),
                        "start": start,
                        "newEnd": int(ins_rng.End),
                        "oldText": "",
                    }
                )
                return f"已在第 {p_idx} 段前插入新段落", snapshots

            if mode == "insert_after":
                end_pos = int(p_rng.End)
                ins_rng = doc.Range(end_pos, end_pos)
                ins_rng.Text = text + "\n"
                if style_key in WD_STYLE_MAP:
                    try:
                        ins_rng.Style = WD_STYLE_MAP[style_key]
                    except Exception:
                        pass
                snapshots.append(
                    {
                        "kind": "word_range_text",
                        "documentName": str(doc.Name),
                        "start": end_pos,
                        "newEnd": int(ins_rng.End),
                        "oldText": "",
                    }
                )
                return f"已在第 {p_idx} 段后插入新段落", snapshots

            # Default: replace paragraph text while preserving trailing paragraph mark
            replace_end = max(start, int(p_rng.End) - 1) if old_text.endswith("\r") else int(p_rng.End)
            edit_rng = doc.Range(start, replace_end)
            old_body = str(edit_rng.Text or "")
            edit_rng.Text = text
            if style_key in WD_STYLE_MAP:
                try:
                    edit_rng.Style = WD_STYLE_MAP[style_key]
                except Exception:
                    pass
            snapshots.append(
                {
                    "kind": "word_range_text",
                    "documentName": str(doc.Name),
                    "start": start,
                    "newEnd": int(edit_rng.End),
                    "oldText": old_body,
                }
            )
            return f"已更新第 {p_idx} 段内容", snapshots

        if action_type == "word.insert_text":
            text = str(params.get("text", ""))
            position = str(params.get("position", "cursor")).lower()
            style_key = str(params.get("style", "")).lower()
            if position == "start":
                rng = doc.Range(0, 0)
            elif position == "end":
                rng = doc.Range(max(0, int(doc.Content.End) - 1), max(0, int(doc.Content.End) - 1))
            else:
                rng = doc.Range(int(sel.End), int(sel.End))
            start = int(rng.Start)
            insert_str = ("\n" + text) if position == "end" and start > 0 else (text + "\n" if position == "start" else text)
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

            position = str(params.get("position", "cursor")).lower()
            if position == "end":
                rng = doc.Range(max(0, int(doc.Content.End) - 1), max(0, int(doc.Content.End) - 1))
            else:
                rng = doc.Range(int(sel.End), int(sel.End))

            table = doc.Tables.Add(rng, total_rows, total_cols)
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

            _format_single_table(
                table,
                {
                    "borders": True,
                    "autoFit": True,
                    "headerFillColor": params.get("headerFillColor", "#EFF6FF"),
                    "headerFontColor": params.get("headerFontColor", "#1E3A8A"),
                    "zebraFillColor": params.get("zebraFillColor", "#F8FAFC"),
                },
            )

            snapshots.append(
                {
                    "kind": "word_delete_table",
                    "documentName": str(doc.Name),
                    "tableIndex": int(doc.Tables.Count),
                }
            )
            return f"已插入并美化 {total_rows}×{total_cols} Word 表格", snapshots

        if action_type == "word.format_selection":
            rng = sel.Range
            _apply_font_and_paragraph_format(rng, params)
            snapshots.append(
                {
                    "kind": "word_native_undo",
                    "documentName": str(doc.Name),
                    "steps": 1,
                }
            )
            return "已应用 Word 选中内容格式", snapshots

        if action_type == "word.format_paragraphs":
            scope = str(params.get("scope", "document")).lower().strip()
            indices = params.get("paragraphIndices")
            if scope == "selection":
                _apply_font_and_paragraph_format(sel.Range, params)
                label = "当前选区"
            elif scope == "paragraphs" and isinstance(indices, list) and indices:
                total_p = int(doc.Paragraphs.Count)
                applied = 0
                for raw_i in indices:
                    idx = int(raw_i)
                    if 1 <= idx <= total_p:
                        _apply_font_and_paragraph_format(doc.Paragraphs(idx).Range, params)
                        applied += 1
                label = f"指定 {applied} 个段落"
            else:
                _apply_font_and_paragraph_format(doc.Content, params)
                label = "整篇文档主体"

            snapshots.append(
                {
                    "kind": "word_native_undo",
                    "documentName": str(doc.Name),
                    "steps": 1,
                }
            )
            return f"已对{label}应用排版格式", snapshots

        if action_type == "word.auto_typeset":
            preset_key = str(params.get("preset", "business")).lower().strip()
            cfg = dict(TYPESET_PRESETS.get(preset_key, TYPESET_PRESETS["business"]))
            for key in (
                "titleFont",
                "titleSize",
                "titleColor",
                "headingFont",
                "bodyFont",
                "bodySize",
                "bodyColor",
                "lineSpacing",
                "spaceAfter",
                "firstLineIndentChars",
                "align",
                "margins",
            ):
                if params.get(key) is not None:
                    cfg[key] = params[key]

            # 1. Page setup
            _apply_page_setup(
                doc,
                {
                    "margins": cfg.get("margins", "normal"),
                    "orientation": params.get("orientation"),
                    "headerText": params.get("headerText"),
                    "footerText": params.get("footerText"),
                    "addPageNumbers": params.get("addPageNumbers", True),
                },
            )

            # 2. Base body formatting across whole document
            _apply_font_and_paragraph_format(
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

            # 3. Format headings / title paragraphs distinctly
            para_count = int(doc.Paragraphs.Count)
            for idx in range(1, para_count + 1):
                try:
                    p = doc.Paragraphs(idx)
                    txt = str(p.Range.Text or "").replace("\r", "").replace("\x07", "").strip()
                    if not txt:
                        continue
                    style_name = ""
                    try:
                        style_name = str(p.Style.NameLocal or "").lower()
                    except Exception:
                        style_name = ""

                    is_title = "title" in style_name or (idx == 1 and len(txt) <= 40 and not txt.endswith(("。", ".", "；", ";")))
                    is_h1 = "heading 1" in style_name or "标题 1" in style_name or bool(re.match(r"^[一二三四五六七八九十]+、", txt))
                    is_h2 = "heading 2" in style_name or "标题 2" in style_name or bool(re.match(r"^（[一二三四五六七八九十]+）|^\d+\.\d+\s+", txt))
                    is_h3 = "heading 3" in style_name or "标题 3" in style_name

                    if is_title and not (is_h1 or is_h2 or is_h3):
                        _apply_font_and_paragraph_format(
                            p.Range,
                            {
                                "fontName": cfg["titleFont"],
                                "fontSize": cfg["titleSize"],
                                "fontColor": cfg["titleColor"],
                                "bold": True,
                                "align": "center",
                                "firstLineIndentChars": 0,
                                "spaceBefore": 6,
                                "spaceAfter": 12,
                            },
                        )
                    elif is_h1:
                        _apply_font_and_paragraph_format(
                            p.Range,
                            {
                                "fontName": cfg["headingFont"],
                                "fontSize": cfg["h1Size"],
                                "fontColor": cfg["headingColor"],
                                "bold": True,
                                "align": "left",
                                "firstLineIndentChars": 0,
                                "spaceBefore": 12,
                                "spaceAfter": 6,
                            },
                        )
                    elif is_h2:
                        _apply_font_and_paragraph_format(
                            p.Range,
                            {
                                "fontName": cfg["headingFont"],
                                "fontSize": cfg["h2Size"],
                                "fontColor": cfg["headingColor"],
                                "bold": True,
                                "align": "left",
                                "firstLineIndentChars": 0,
                                "spaceBefore": 8,
                                "spaceAfter": 4,
                            },
                        )
                    elif is_h3:
                        _apply_font_and_paragraph_format(
                            p.Range,
                            {
                                "fontName": cfg["headingFont"],
                                "fontSize": cfg["h3Size"],
                                "fontColor": cfg["headingColor"],
                                "bold": True,
                                "align": "left",
                                "firstLineIndentChars": 0,
                                "spaceBefore": 6,
                                "spaceAfter": 3,
                            },
                        )
                except Exception:
                    continue

            # 4. Format all tables in document
            if params.get("formatTables", True):
                for t_idx in range(1, int(doc.Tables.Count) + 1):
                    try:
                        _format_single_table(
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

            snapshots.append(
                {
                    "kind": "word_native_undo",
                    "documentName": str(doc.Name),
                    "steps": 1,
                }
            )
            return f"已完成全文智能排版（风格：{preset_key}，涵盖标题层级、正文段落、页边距与表格）", snapshots

        if action_type == "word.page_setup":
            _apply_page_setup(doc, params)
            snapshots.append(
                {
                    "kind": "word_native_undo",
                    "documentName": str(doc.Name),
                    "steps": 1,
                }
            )
            return "已更新 Word 页面设置（页边距/方向/页眉页脚与页码）", snapshots

        if action_type == "word.find_replace":
            find_text = str(params.get("find") or "")
            replace_with = str(params.get("replaceWith") or "")
            if not find_text:
                raise OfficeBridgeError("word.find_replace 需要提供查找词 find。")
            match_case = bool(params.get("matchCase", False))
            scope = str(params.get("scope", "document")).lower().strip()
            target_rng = sel.Range if scope == "selection" else doc.Content
            old_text = str(doc.Content.Text or "")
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
                Wrap=1,
                Format=False,
                ReplaceWith=replace_with,
                Replace=WD_REPLACE_ALL,
            )
            snapshots.append(
                {
                    "kind": "word_full_text",
                    "documentName": str(doc.Name),
                    "oldText": old_text,
                }
            )
            return f"已完成查找替换：「{find_text}」→「{replace_with}」", snapshots

        if action_type == "word.insert_page_break":
            position = str(params.get("position", "cursor")).lower().strip()
            if position == "end":
                rng = doc.Range(max(0, int(doc.Content.End) - 1), max(0, int(doc.Content.End) - 1))
            elif position == "before_paragraph" and params.get("paragraphIndex"):
                p_idx = int(params["paragraphIndex"])
                if 1 <= p_idx <= int(doc.Paragraphs.Count):
                    start = int(doc.Paragraphs(p_idx).Range.Start)
                    rng = doc.Range(start, start)
                else:
                    rng = sel.Range
            else:
                rng = doc.Range(int(sel.End), int(sel.End))
            rng.InsertBreak(Type=WD_PAGE_BREAK)
            snapshots.append(
                {
                    "kind": "word_native_undo",
                    "documentName": str(doc.Name),
                    "steps": 1,
                }
            )
            return "已插入分页符", snapshots

        if action_type == "word.format_tables":
            total_tables = int(doc.Tables.Count)
            if total_tables == 0:
                raise OfficeBridgeError("当前文档中没有可格式化的表格。")
            t_index = params.get("tableIndex")
            if t_index is not None:
                idx = int(t_index)
                if idx < 1 or idx > total_tables:
                    raise OfficeBridgeError(f"表格序号 {idx} 超出范围（文档共 {total_tables} 个表格）。")
                _format_single_table(doc.Tables(idx), params)
                msg = f"已美化第 {idx} 个 Word 表格"
            else:
                for idx in range(1, total_tables + 1):
                    _format_single_table(doc.Tables(idx), params)
                msg = f"已统一美化全文全部 {total_tables} 个表格"
            snapshots.append(
                {
                    "kind": "word_native_undo",
                    "documentName": str(doc.Name),
                    "steps": 1,
                }
            )
            return msg, snapshots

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

        if action_type == "word.set_track_changes":
            enabled = bool(params.get("enabled", True))
            old_state = bool(getattr(doc, "TrackRevisions", False))
            doc.TrackRevisions = enabled
            if bool(params.get("showRevisions", enabled)):
                try:
                    doc.ShowRevisions = enabled
                except Exception:
                    pass
            snapshots.append(
                {
                    "kind": "word_track_changes",
                    "documentName": str(doc.Name),
                    "oldState": old_state,
                }
            )
            state_label = "开启" if enabled else "关闭"
            prev_label = "已开启" if old_state else "已关闭"
            return f"已{state_label} Word 修订模式（原状态：{prev_label}）", snapshots

        if action_type == "word.export_comments":
            total_comments = int(doc.Comments.Count)
            if total_comments == 0:
                return f"当前文档「{doc.Name}」暂无审阅批注。", snapshots
            items = []
            for idx in range(1, min(total_comments, 30) + 1):
                cm = doc.Comments(idx)
                author = str(getattr(cm, "Author", "") or "审阅人").strip()
                scope_txt = str(getattr(cm.Scope, "Text", "") or "").replace("\r", " ").strip()[:60]
                body_txt = str(getattr(cm.Range, "Text", "") or "").replace("\r", " ").strip()
                items.append(f"{idx}. [{author}] 「{scope_txt}」→ {body_txt}")
            summary = f"已提取 {total_comments} 条批注：\n" + "\n".join(items)
            if len(summary) > 2400:
                summary = summary[:2400] + "\n…（内容较长已截断）"
            elif total_comments > 30:
                summary += f"\n…（其余 {total_comments - 30} 条已省略）"
            return summary, snapshots

        raise OfficeBridgeError(f"未知的 Word 操作类型: {action_type}")
    except Exception as err:
        raise wrap_com_error(err, "Word") from err
