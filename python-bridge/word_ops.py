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
_word_outline_cache: dict[str, Any] = {"sig": None, "ts": 0.0, "outline": [], "preview": "", "pages": 1, "words": 0}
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
WD_AUTOFIT_WINDOW = 2
WD_HEADER_FOOTER_PRIMARY = 1
WD_ALIGN_PAGE_NUMBER_CENTER = 1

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
    for key, attr in (("topCm", "TopMargin"), ("bottomCm", "BottomMargin"), ("leftCm", "LeftMargin"), ("rightCm", "RightMargin")):
        if params.get(key) is not None:
            setattr(ps, attr, float(params[key]) * CM_TO_PT)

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
        try:
            if int(sel.Paragraphs.Count) >= 1:
                current_paragraph_text = (
                    str(sel.Paragraphs(1).Range.Text or "").replace("\r", "").replace("\x07", "").strip()[:600]
                )
        except Exception:
            pass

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
            _word_outline_cache.update({
                "sig": cache_sig,
                "ts": now,
                "outline": outline,
                "preview": doc_preview,
                "pages": page_count,
                "words": word_count,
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
            "cursorContext": cursor_context[:1500],
            "documentOutline": outline,
            "documentPreview": doc_preview,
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
