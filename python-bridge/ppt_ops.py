from __future__ import annotations

from typing import Any, Optional
import pywintypes
import win32com.client

from com_attach import attach_ppt_by_hwnd
from excel_ops import OfficeBridgeError, hex_to_bgr_int, wrap_com_error


PP_LAYOUT_TEXT = 2  # ppLayoutText (Title and Content)
PP_LAYOUT_TITLE = 1  # ppLayoutTitle
PP_LAYOUT_BLANK = 12  # ppLayoutBlank
MSO_TEXT_ORIENTATION_HORIZONTAL = 1

PP_ALIGN_MAP = {
    "left": 1,     # ppAlignLeft
    "center": 2,   # ppAlignCenter
    "right": 3,    # ppAlignRight
    "justify": 4,  # ppAlignJustify
}

PPT_THEME_PRESETS: dict[str, dict[str, Any]] = {
    "corporate_blue": {
        "backgroundColor": "#F8FAFC",
        "titleFontName": "微软雅黑",
        "titleFontSize": 28,
        "titleFontColor": "#0F172A",
        "titleBold": True,
        "bodyFontName": "微软雅黑",
        "bodyFontSize": 16,
        "bodyFontColor": "#334155",
        "lineSpacing": 1.3,
    },
    "minimal_light": {
        "backgroundColor": "#FFFFFF",
        "titleFontName": "微软雅黑",
        "titleFontSize": 26,
        "titleFontColor": "#111827",
        "titleBold": True,
        "bodyFontName": "微软雅黑",
        "bodyFontSize": 15,
        "bodyFontColor": "#374151",
        "lineSpacing": 1.35,
    },
    "dark_exec": {
        "backgroundColor": "#0F172A",
        "titleFontName": "微软雅黑",
        "titleFontSize": 28,
        "titleFontColor": "#F8FAFC",
        "titleBold": True,
        "bodyFontName": "微软雅黑",
        "bodyFontSize": 16,
        "bodyFontColor": "#CBD5E1",
        "lineSpacing": 1.35,
    },
    "warm_editorial": {
        "backgroundColor": "#FFFBF5",
        "titleFontName": "微软雅黑",
        "titleFontSize": 27,
        "titleFontColor": "#7C2D12",
        "titleBold": True,
        "bodyFontName": "微软雅黑",
        "bodyFontSize": 15.5,
        "bodyFontColor": "#44403C",
        "lineSpacing": 1.35,
    },
}

_preferred_ppt_hwnd: Optional[int] = None


def set_preferred_ppt_hwnd(hwnd: Optional[int]) -> None:
    global _preferred_ppt_hwnd
    _preferred_ppt_hwnd = hwnd


def get_ppt_app(allow_create: bool = False) -> Any:
    app = attach_ppt_by_hwnd(_preferred_ppt_hwnd)
    if app is not None:
        return app
    if allow_create:
        app = win32com.client.DispatchEx("PowerPoint.Application")
        app.Visible = 1
        return app
    raise OfficeBridgeError("未检测到正在运行的 PowerPoint 实例，请先打开一个演示文稿。")


def _get_active_presentation(ppt: Any) -> Any:
    if int(ppt.Presentations.Count) == 0:
        raise OfficeBridgeError("PowerPoint 当前没有打开的演示文稿。")
    try:
        return ppt.ActivePresentation
    except Exception:
        return ppt.Presentations(1)


def _get_active_slide(ppt: Any) -> tuple[Any, Any]:
    pres = _get_active_presentation(ppt)
    try:
        win = ppt.ActiveWindow
        slide = win.View.Slide
    except Exception:
        if int(pres.Slides.Count) > 0:
            slide = pres.Slides(1)
        else:
            raise OfficeBridgeError("当前演示文稿没有任何幻灯片。")
    return pres, slide


def _resolve_slide(pres: Any, active_slide: Any, slide_index: Any) -> Any:
    if slide_index is None:
        return active_slide
    idx = int(slide_index)
    total = int(pres.Slides.Count)
    if idx < 1 or idx > total:
        raise OfficeBridgeError(f"幻灯片页码 {idx} 超出范围（共 {total} 页）。")
    return pres.Slides(idx)


def _get_notes_text(slide: Any) -> str:
    try:
        notes_page = slide.NotesPage
        for idx in range(1, int(notes_page.Shapes.Count) + 1):
            shp = notes_page.Shapes(idx)
            if getattr(shp, "HasTextFrame", 0) and int(shp.PlaceholderFormat.Type) == 2:
                return str(shp.TextFrame.TextRange.Text or "")
        for idx in range(1, int(notes_page.Shapes.Count) + 1):
            shp = notes_page.Shapes(idx)
            if getattr(shp, "HasTextFrame", 0):
                txt = str(shp.TextFrame.TextRange.Text or "")
                if txt:
                    return txt
    except Exception:
        pass
    return ""


def _set_notes_text(slide: Any, text: str) -> None:
    notes_page = slide.NotesPage
    for idx in range(1, int(notes_page.Shapes.Count) + 1):
        shp = notes_page.Shapes(idx)
        try:
            if getattr(shp, "HasTextFrame", 0) and int(shp.PlaceholderFormat.Type) == 2:
                shp.TextFrame.TextRange.Text = text
                return
        except Exception:
            continue
    for idx in range(1, int(notes_page.Shapes.Count) + 1):
        shp = notes_page.Shapes(idx)
        if getattr(shp, "HasTextFrame", 0):
            shp.TextFrame.TextRange.Text = text
            return


def _apply_font_to_text_range(tr: Any, font_name: Any = None, font_size: Any = None, font_color: Any = None, bold: Any = None, italic: Any = None) -> None:
    if font_name:
        fname = str(font_name)
        tr.Font.Name = fname
        try:
            tr.Font.NameFarEast = fname
        except Exception:
            pass
    if font_size is not None:
        tr.Font.Size = float(font_size)
    if font_color:
        tr.Font.Color.RGB = hex_to_bgr_int(str(font_color))
    if bold is not None:
        tr.Font.Bold = -1 if bold else 0
    if italic is not None:
        tr.Font.Italic = -1 if italic else 0


def _is_title_shape(slide: Any, shp: Any, idx: int) -> bool:
    try:
        if getattr(slide.Shapes, "HasTitle", 0) and shp.Name == slide.Shapes.Title.Name:
            return True
    except Exception:
        pass
    name_low = str(getattr(shp, "Name", "") or "").lower()
    return "title" in name_low or "标题" in name_low or idx == 1


def _format_single_slide(slide: Any, params: dict[str, Any]) -> None:
    if params.get("backgroundColor"):
        try:
            slide.FollowMasterBackground = 0
            slide.Background.Fill.Solid()
            slide.Background.Fill.ForeColor.RGB = hex_to_bgr_int(str(params["backgroundColor"]))
        except Exception:
            pass

    for idx in range(1, int(slide.Shapes.Count) + 1):
        shp = slide.Shapes(idx)
        if not getattr(shp, "HasTextFrame", 0):
            continue
        try:
            tr = shp.TextFrame.TextRange
            if _is_title_shape(slide, shp, idx):
                _apply_font_to_text_range(
                    tr,
                    font_name=params.get("titleFontName") or params.get("fontName"),
                    font_size=params.get("titleFontSize"),
                    font_color=params.get("titleFontColor") or params.get("fontColor"),
                    bold=params.get("titleBold"),
                )
                if params.get("titleAlign"):
                    av = PP_ALIGN_MAP.get(str(params["titleAlign"]).lower().strip())
                    if av is not None:
                        tr.ParagraphFormat.Alignment = av
            else:
                _apply_font_to_text_range(
                    tr,
                    font_name=params.get("bodyFontName") or params.get("fontName"),
                    font_size=params.get("bodyFontSize") or params.get("fontSize"),
                    font_color=params.get("bodyFontColor") or params.get("fontColor"),
                    bold=params.get("bodyBold"),
                )
                if params.get("bodyAlign") or params.get("align"):
                    av = PP_ALIGN_MAP.get(str(params.get("bodyAlign") or params.get("align")).lower().strip())
                    if av is not None:
                        tr.ParagraphFormat.Alignment = av
                if params.get("lineSpacing") is not None:
                    tr.ParagraphFormat.SpaceWithin = float(params["lineSpacing"])
        except Exception:
            continue


def get_ppt_context(app: Any = None) -> dict[str, Any]:
    try:
        ppt = app or get_ppt_app(allow_create=False)
        if int(ppt.Presentations.Count) == 0:
            return {
                "app": "ppt",
                "connected": False,
                "reason": "PowerPoint 已打开但当前没有演示文稿。",
            }
        pres = _get_active_presentation(ppt)
        slide_count = int(pres.Slides.Count)
        try:
            slide_width = float(pres.PageSetup.SlideWidth)
            slide_height = float(pres.PageSetup.SlideHeight)
        except Exception:
            slide_width, slide_height = 960.0, 540.0

        if slide_count == 0:
            return {
                "app": "ppt",
                "connected": True,
                "presentationName": str(pres.Name),
                "slideCount": 0,
                "currentSlideIndex": 0,
                "slideWidth": slide_width,
                "slideHeight": slide_height,
                "shapes": [],
                "slidesOutline": [],
                "selectedText": "",
                "notes": "",
            }

        _, slide = _get_active_slide(ppt)
        shapes_info: list[dict[str, Any]] = []
        slide_title = ""
        for idx in range(1, int(slide.Shapes.Count) + 1):
            shp = slide.Shapes(idx)
            if getattr(shp, "HasTextFrame", 0):
                txt = str(shp.TextFrame.TextRange.Text or "").replace("\r", "\n")
                name = str(shp.Name)
                if not slide_title and ("Title" in name or "标题" in name or idx == 1):
                    slide_title = txt.strip()
                item: dict[str, Any] = {
                    "index": idx,
                    "name": name,
                    "text": txt,
                }
                try:
                    item["left"] = round(float(shp.Left), 1)
                    item["top"] = round(float(shp.Top), 1)
                    item["width"] = round(float(shp.Width), 1)
                    item["height"] = round(float(shp.Height), 1)
                except Exception:
                    pass
                try:
                    item["fontName"] = str(shp.TextFrame.TextRange.Font.Name or "")
                    item["fontSize"] = float(shp.TextFrame.TextRange.Font.Size)
                except Exception:
                    pass
                shapes_info.append(item)

        # Full presentation outline (up to 40 slides) so AI can see & manage the entire deck
        slides_outline: list[dict[str, Any]] = []
        for s_idx in range(1, min(slide_count, 40) + 1):
            try:
                s_obj = pres.Slides(s_idx)
                s_title = ""
                snippets: list[str] = []
                s_shapes = int(s_obj.Shapes.Count)
                for sh_idx in range(1, s_shapes + 1):
                    sh = s_obj.Shapes(sh_idx)
                    if getattr(sh, "HasTextFrame", 0):
                        t = str(sh.TextFrame.TextRange.Text or "").replace("\r", " ").strip()
                        if not t:
                            continue
                        if not s_title and _is_title_shape(s_obj, sh, sh_idx):
                            s_title = t[:80]
                        else:
                            snippets.append(t[:100])
                slides_outline.append(
                    {
                        "index": s_idx,
                        "title": s_title or f"第 {s_idx} 页",
                        "summary": " | ".join(snippets)[:180],
                        "shapeCount": s_shapes,
                    }
                )
            except Exception:
                continue

        selected_text = ""
        selected_shape_index: Optional[int] = None
        selected_shape_name = ""
        try:
            sel = ppt.ActiveWindow.Selection
            sel_type = int(sel.Type)
            if sel_type == 3:  # ppSelectionText
                selected_text = str(sel.TextRange.Text or "").replace("\r", "\n")
                try:
                    if int(sel.ShapeRange.Count) >= 1:
                        selected_shape_name = str(sel.ShapeRange(1).Name)
                except Exception:
                    pass
            elif sel_type == 2 and int(sel.ShapeRange.Count) >= 1:  # ppSelectionShapes
                texts: list[str] = []
                selected_shape_name = str(sel.ShapeRange(1).Name)
                for s_i in range(1, int(sel.ShapeRange.Count) + 1):
                    shp = sel.ShapeRange(s_i)
                    if getattr(shp, "HasTextFrame", 0):
                        txt = str(shp.TextFrame.TextRange.Text or "").replace("\r", "\n").strip()
                        if txt:
                            texts.append(txt)
                selected_text = "\n".join(texts)

            if selected_shape_name:
                for info in shapes_info:
                    if info["name"] == selected_shape_name:
                        selected_shape_index = int(info["index"])
                        break
        except Exception:
            selected_text = ""

        return {
            "app": "ppt",
            "connected": True,
            "presentationName": str(pres.Name),
            "slideCount": slide_count,
            "currentSlideIndex": int(slide.SlideIndex),
            "slideTitle": slide_title,
            "slideWidth": slide_width,
            "slideHeight": slide_height,
            "shapes": shapes_info,
            "slidesOutline": slides_outline,
            "selectedText": selected_text,
            "selectedShapeIndex": selected_shape_index,
            "selectedShapeName": selected_shape_name,
            "notes": _get_notes_text(slide),
        }
    except Exception as err:
        raise wrap_com_error(err, "PowerPoint") from err


def restore_ppt_snapshot(snap: dict[str, Any]) -> str:
    ppt = get_ppt_app(allow_create=False)
    pres = _get_active_presentation(ppt)
    if str(pres.Name) != snap.get("presentationName"):
        raise OfficeBridgeError(f"当前演示文稿不是「{snap.get('presentationName')}」，无法撤销。")

    kind = snap.get("kind")
    if kind == "ppt_shape_text":
        slide = pres.Slides.FindBySlideID(int(snap["slideId"]))
        shp = slide.Shapes(int(snap["shapeIndex"]))
        shp.TextFrame.TextRange.Text = str(snap["oldText"])
        return "已恢复幻灯片文本框原文"

    if kind == "ppt_delete_slide":
        slide = pres.Slides.FindBySlideID(int(snap["slideId"]))
        slide.Delete()
        return "已删除新建幻灯片"

    if kind == "ppt_delete_shape":
        slide = pres.Slides.FindBySlideID(int(snap["slideId"]))
        shape_name = str(snap["shapeName"])
        for idx in range(1, int(slide.Shapes.Count) + 1):
            if str(slide.Shapes(idx).Name) == shape_name:
                slide.Shapes(idx).Delete()
                break
        return f"已删除新增元素 {shape_name}"

    if kind == "ppt_reorder_slide":
        slide = pres.Slides.FindBySlideID(int(snap["slideId"]))
        slide.MoveTo(int(snap["oldIndex"]))
        return f"已将幻灯片移回第 {snap['oldIndex']} 页"

    if kind == "ppt_notes":
        slide = pres.Slides.FindBySlideID(int(snap["slideId"]))
        _set_notes_text(slide, str(snap["oldNotes"]))
        return "已恢复演讲者备注"

    if kind == "ppt_multi_text":
        for item in snap.get("items") or []:
            try:
                sl = pres.Slides.FindBySlideID(int(item["slideId"]))
                sl.Shapes(int(item["shapeIndex"])).TextFrame.TextRange.Text = str(item["oldText"])
            except Exception:
                continue
        return "已恢复全套 PPT 文本替换前内容"

    if kind == "ppt_noop":
        return str(snap.get("reason") or "已提示：请在 PowerPoint 中按 Ctrl+Z 撤销样式变更。")

    return "未知的 PPT 撤销快照。"


def execute_ppt_action(action_type: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    try:
        ppt = get_ppt_app(allow_create=False)
        pres, active_slide = _get_active_slide(ppt)
        slide = _resolve_slide(pres, active_slide, params.get("slideIndex"))
        snapshots: list[dict[str, Any]] = []

        if action_type == "ppt.update_slide_text":
            new_text = str(params.get("text", ""))
            target_shape = None
            target_idx = params.get("shapeIndex")

            if target_shape is None and target_idx is not None:
                idx = int(target_idx)
                if 1 <= idx <= int(slide.Shapes.Count):
                    target_shape = slide.Shapes(idx)

            if target_shape is None and params.get("slideIndex") is None:
                try:
                    sel = ppt.ActiveWindow.Selection
                    if int(sel.Type) in (2, 3) and int(sel.ShapeRange.Count) >= 1:
                        cand = sel.ShapeRange(1)
                        if getattr(cand, "HasTextFrame", 0):
                            target_shape = cand
                except Exception:
                    pass

            if target_shape is None:
                role = str(params.get("target", "body")).lower()
                text_shapes: list[tuple[int, Any]] = []
                for idx in range(1, int(slide.Shapes.Count) + 1):
                    shp = slide.Shapes(idx)
                    if getattr(shp, "HasTextFrame", 0):
                        text_shapes.append((idx, shp))
                if not text_shapes:
                    raise OfficeBridgeError("目标幻灯片没有可编辑的文本框。")
                if role == "title":
                    target_shape = text_shapes[0][1]
                else:
                    target_shape = text_shapes[-1][1]

            found_idx = None
            for idx in range(1, int(slide.Shapes.Count) + 1):
                if slide.Shapes(idx).Name == target_shape.Name:
                    found_idx = idx
                    break

            old_text = str(target_shape.TextFrame.TextRange.Text or "")
            target_shape.TextFrame.TextRange.Text = new_text
            if found_idx is not None:
                snapshots.append(
                    {
                        "kind": "ppt_shape_text",
                        "presentationName": str(pres.Name),
                        "slideId": int(slide.SlideID),
                        "shapeIndex": found_idx,
                        "oldText": old_text,
                    }
                )
            return f"已更新第 {int(slide.SlideIndex)} 页文本框内容", snapshots

        if action_type == "ppt.add_slide":
            title = str(params.get("title") or "新幻灯片")
            bullets = params.get("bullets") or []
            body_text = params.get("body")
            notes = params.get("notes")
            layout_key = str(params.get("layout", "text")).lower().strip()
            layout_id = PP_LAYOUT_TITLE if layout_key == "title" else (PP_LAYOUT_BLANK if layout_key == "blank" else PP_LAYOUT_TEXT)

            insert_pos = int(slide.SlideIndex) + 1 if int(pres.Slides.Count) > 0 else 1
            if str(params.get("position", "after")).lower() == "end":
                insert_pos = int(pres.Slides.Count) + 1
            elif str(params.get("position", "after")).lower() == "start":
                insert_pos = 1

            new_slide = pres.Slides.Add(insert_pos, layout_id)
            try:
                if getattr(new_slide.Shapes, "HasTitle", 0) or int(new_slide.Shapes.Count) >= 1:
                    new_slide.Shapes.Title.TextFrame.TextRange.Text = title
            except Exception:
                pass

            content_str = ""
            if isinstance(bullets, list) and bullets:
                content_str = "\r".join(str(b) for b in bullets)
            elif body_text:
                content_str = str(body_text).replace("\n", "\r")

            if content_str and int(new_slide.Shapes.Count) >= 2:
                try:
                    new_slide.Shapes(2).TextFrame.TextRange.Text = content_str
                except Exception:
                    pass

            if notes:
                _set_notes_text(new_slide, str(notes))

            try:
                ppt.ActiveWindow.View.GotoSlide(int(new_slide.SlideIndex))
            except Exception:
                pass

            snapshots.append(
                {
                    "kind": "ppt_delete_slide",
                    "presentationName": str(pres.Name),
                    "slideId": int(new_slide.SlideID),
                }
            )
            return f"已新建第 {int(new_slide.SlideIndex)} 页幻灯片「{title}」", snapshots

        if action_type == "ppt.delete_slide":
            idx = int(slide.SlideIndex)
            slide.Delete()
            snapshots.append(
                {
                    "kind": "ppt_noop",
                    "presentationName": str(pres.Name),
                    "reason": f"已删除第 {idx} 页（可在 PowerPoint 中按 Ctrl+Z 恢复）。",
                }
            )
            return f"已删除第 {idx} 页幻灯片", snapshots

        if action_type == "ppt.duplicate_slide":
            dup_range = slide.Duplicate()
            dup_slide = dup_range(1)
            snapshots.append(
                {
                    "kind": "ppt_delete_slide",
                    "presentationName": str(pres.Name),
                    "slideId": int(dup_slide.SlideID),
                }
            )
            return f"已复制第 {int(slide.SlideIndex)} 页到第 {int(dup_slide.SlideIndex)} 页", snapshots

        if action_type == "ppt.reorder_slide":
            from_idx = int(params.get("fromIndex") or slide.SlideIndex)
            to_idx = int(params.get("toIndex") or 1)
            total = int(pres.Slides.Count)
            if from_idx < 1 or from_idx > total or to_idx < 1 or to_idx > total:
                raise OfficeBridgeError(f"页码超出范围（共 {total} 页）。")
            src = pres.Slides(from_idx)
            src.MoveTo(to_idx)
            snapshots.append(
                {
                    "kind": "ppt_reorder_slide",
                    "presentationName": str(pres.Name),
                    "slideId": int(src.SlideID),
                    "oldIndex": from_idx,
                }
            )
            return f"已将第 {from_idx} 页移动到第 {to_idx} 页", snapshots

        if action_type == "ppt.format_slide":
            scope = str(params.get("scope", "current")).lower().strip()
            if scope == "all":
                total = int(pres.Slides.Count)
                for s_idx in range(1, total + 1):
                    _format_single_slide(pres.Slides(s_idx), params)
                label = f"全部 {total} 页幻灯片"
            else:
                _format_single_slide(slide, params)
                label = f"第 {int(slide.SlideIndex)} 页幻灯片"
            snapshots.append(
                {
                    "kind": "ppt_noop",
                    "presentationName": str(pres.Name),
                    "reason": "样式排版已生效（如需还原可在 PowerPoint 中按 Ctrl+Z）。",
                }
            )
            return f"已完成{label}排版美化", snapshots

        if action_type == "ppt.auto_typeset":
            theme_key = str(params.get("theme", "corporate_blue")).lower().strip()
            cfg = dict(PPT_THEME_PRESETS.get(theme_key, PPT_THEME_PRESETS["corporate_blue"]))
            for k in (
                "backgroundColor",
                "titleFontName",
                "titleFontSize",
                "titleFontColor",
                "titleBold",
                "bodyFontName",
                "bodyFontSize",
                "bodyFontColor",
                "lineSpacing",
            ):
                if params.get(k) is not None:
                    cfg[k] = params[k]
            total = int(pres.Slides.Count)
            for s_idx in range(1, total + 1):
                _format_single_slide(pres.Slides(s_idx), cfg)
            snapshots.append(
                {
                    "kind": "ppt_noop",
                    "presentationName": str(pres.Name),
                    "reason": "全套 PPT 统一排版已完成（如需还原可在 PowerPoint 中按 Ctrl+Z）。",
                }
            )
            return f"已完成全套 {total} 页 PPT 统一排版（主题：{theme_key}）", snapshots

        if action_type == "ppt.add_textbox":
            text = str(params.get("text") or "")
            left = float(params.get("left", 60))
            top = float(params.get("top", 120))
            width = float(params.get("width", 420))
            height = float(params.get("height", 140))
            box = slide.Shapes.AddTextbox(MSO_TEXT_ORIENTATION_HORIZONTAL, left, top, width, height)
            tr = box.TextFrame.TextRange
            tr.Text = text.replace("\n", "\r")
            _apply_font_to_text_range(
                tr,
                font_name=params.get("fontName", "微软雅黑"),
                font_size=params.get("fontSize", 16),
                font_color=params.get("fontColor"),
                bold=params.get("bold"),
            )
            if params.get("align"):
                av = PP_ALIGN_MAP.get(str(params["align"]).lower().strip())
                if av is not None:
                    tr.ParagraphFormat.Alignment = av
            if params.get("fillColor"):
                box.Fill.Solid()
                box.Fill.ForeColor.RGB = hex_to_bgr_int(str(params["fillColor"]))
            snapshots.append(
                {
                    "kind": "ppt_delete_shape",
                    "presentationName": str(pres.Name),
                    "slideId": int(slide.SlideID),
                    "shapeName": str(box.Name),
                }
            )
            return f"已在第 {int(slide.SlideIndex)} 页添加文本框", snapshots

        if action_type == "ppt.add_table":
            headers = params.get("headers") or []
            rows_data = params.get("rows") or []
            total_rows = (1 if headers else 0) + len(rows_data)
            if total_rows == 0:
                raise OfficeBridgeError("ppt.add_table 需要至少提供 headers 或 rows。")
            total_cols = max(
                len(headers),
                max((len(r) if isinstance(r, list) else 1 for r in rows_data), default=0),
            )
            if total_cols == 0:
                raise OfficeBridgeError("表格列数不能为 0。")
            left = float(params.get("left", 50))
            top = float(params.get("top", 110))
            width = float(params.get("width", 820))
            height = float(params.get("height", min(360, 38 * total_rows)))
            tbl_shape = slide.Shapes.AddTable(total_rows, total_cols, left, top, width, height)
            tbl = tbl_shape.Table
            all_rows: list[list[Any]] = []
            if headers:
                all_rows.append(list(headers))
            for r in rows_data:
                all_rows.append(list(r) if isinstance(r, list) else [r])
            font_size = float(params.get("fontSize", 13))
            header_fill = params.get("headerFillColor", "#1E3A8A")
            for r_idx, row_vals in enumerate(all_rows, start=1):
                for c_idx in range(1, total_cols + 1):
                    val = row_vals[c_idx - 1] if c_idx - 1 < len(row_vals) else ""
                    cell = tbl.Cell(r_idx, c_idx)
                    tr = cell.Shape.TextFrame.TextRange
                    tr.Text = "" if val is None else str(val)
                    tr.Font.Size = font_size
                    if headers and r_idx == 1:
                        tr.Font.Bold = -1
                        tr.Font.Color.RGB = hex_to_bgr_int("#FFFFFF")
                        cell.Shape.Fill.Solid()
                        cell.Shape.Fill.ForeColor.RGB = hex_to_bgr_int(str(header_fill))
            snapshots.append(
                {
                    "kind": "ppt_delete_shape",
                    "presentationName": str(pres.Name),
                    "slideId": int(slide.SlideID),
                    "shapeName": str(tbl_shape.Name),
                }
            )
            return f"已在第 {int(slide.SlideIndex)} 页插入 {total_rows}×{total_cols} 表格", snapshots

        if action_type == "ppt.find_replace":
            find_text = str(params.get("find") or "")
            replace_with = str(params.get("replaceWith") or "")
            if not find_text:
                raise OfficeBridgeError("ppt.find_replace 需要提供查找词 find。")
            match_case = bool(params.get("matchCase", False))
            changed_items: list[dict[str, Any]] = []
            replaced_count = 0
            for s_idx in range(1, int(pres.Slides.Count) + 1):
                sl = pres.Slides(s_idx)
                for sh_idx in range(1, int(sl.Shapes.Count) + 1):
                    sh = sl.Shapes(sh_idx)
                    if not getattr(sh, "HasTextFrame", 0):
                        continue
                    old_txt = str(sh.TextFrame.TextRange.Text or "")
                    if match_case:
                        if find_text in old_txt:
                            new_txt = old_txt.replace(find_text, replace_with)
                            sh.TextFrame.TextRange.Text = new_txt
                            changed_items.append({"slideId": int(sl.SlideID), "shapeIndex": sh_idx, "oldText": old_txt})
                            replaced_count += 1
                    else:
                        if find_text.lower() in old_txt.lower():
                            import re as _re
                            new_txt = _re.sub(_re.escape(find_text), replace_with, old_txt, flags=_re.IGNORECASE)
                            sh.TextFrame.TextRange.Text = new_txt
                            changed_items.append({"slideId": int(sl.SlideID), "shapeIndex": sh_idx, "oldText": old_txt})
                            replaced_count += 1
            if changed_items:
                snapshots.append(
                    {
                        "kind": "ppt_multi_text",
                        "presentationName": str(pres.Name),
                        "items": changed_items,
                    }
                )
            return f"已在全套 PPT 中替换 {replaced_count} 处文本框内容", snapshots

        if action_type == "ppt.set_notes":
            notes = str(params.get("notes", ""))
            append = bool(params.get("append", False))
            old_notes = _get_notes_text(slide)
            final_notes = (old_notes + "\n" + notes).strip() if append and old_notes else notes
            _set_notes_text(slide, final_notes)
            snapshots.append(
                {
                    "kind": "ppt_notes",
                    "presentationName": str(pres.Name),
                    "slideId": int(slide.SlideID),
                    "oldNotes": old_notes,
                }
            )
            return f"已更新第 {int(slide.SlideIndex)} 页演讲者备注", snapshots

        if action_type == "ppt.audit_consistency":
            fonts_seen: set[str] = set()
            small_text_hits: list[str] = []
            empty_slides: list[int] = []
            total = int(pres.Slides.Count)
            for s_idx in range(1, total + 1):
                sl = pres.Slides(s_idx)
                has_text = False
                for sh_idx in range(1, int(sl.Shapes.Count) + 1):
                    sh = sl.Shapes(sh_idx)
                    if getattr(sh, "HasTextFrame", 0) and sh.TextFrame.HasText:
                        txt = str(sh.TextFrame.TextRange.Text or "").strip()
                        if txt:
                            has_text = True
                            try:
                                fname = str(sh.TextFrame.TextRange.Font.Name or "").strip()
                                if fname:
                                    fonts_seen.add(fname)
                                fsize = float(sh.TextFrame.TextRange.Font.Size or 0)
                                if 0 < fsize < 12:
                                    small_text_hits.append(f"第{s_idx}页({fsize:.0f}pt)")
                            except Exception:
                                pass
                if not has_text:
                    empty_slides.append(s_idx)
            parts = [f"共扫描 {total} 页幻灯片"]
            if len(fonts_seen) > 2:
                parts.append(f"字体种类偏多({len(fonts_seen)}种: {', '.join(sorted(fonts_seen)[:5])})")
            elif fonts_seen:
                parts.append(f"字体较统一({', '.join(sorted(fonts_seen))})")
            if small_text_hits:
                parts.append(f"字号偏小(<12pt): {', '.join(small_text_hits[:8])}")
            if empty_slides:
                parts.append(f"空白页: {empty_slides}")
            return " | ".join(parts), snapshots

        if action_type == "ppt.export_notes":
            items: list[str] = []
            total = int(pres.Slides.Count)
            count_with_notes = 0
            for s_idx in range(1, total + 1):
                sl = pres.Slides(s_idx)
                note = _get_notes_text(sl).strip()
                if note:
                    count_with_notes += 1
                    items.append(f"第 {s_idx} 页：{note}")
            if count_with_notes == 0:
                return f"已扫描 {total} 页，暂未发现演讲者备注。", snapshots
            summary = f"已整理 {count_with_notes}/{total} 页备注：\n" + "\n".join(items)
            if len(summary) > 2400:
                summary = summary[:2400] + "\n…（内容较长已截断）"
            return summary, snapshots

        raise OfficeBridgeError(f"未知的 PowerPoint 操作类型: {action_type}")
    except Exception as err:
        raise wrap_com_error(err, "PowerPoint") from err
