from __future__ import annotations

import time
from typing import Any, Optional

try:
    import win32com.client  # type: ignore
except ImportError:  # pragma: no cover - non-Windows offline tests
    win32com = None  # type: ignore

try:
    from com_attach import attach_ppt_by_hwnd
except ImportError:  # pragma: no cover - non-Windows offline tests
    def attach_ppt_by_hwnd(_hwnd: Optional[int] = None) -> Any:
        return None

from com_utils import OfficeBridgeError, hex_to_bgr_int, wrap_com_error


PP_LAYOUT_TEXT = 2
PP_LAYOUT_TITLE = 1
PP_LAYOUT_BLANK = 12
MSO_TEXT_ORIENTATION_HORIZONTAL = 1

PP_ALIGN_MAP = {
    "left": 1,
    "center": 2,
    "right": 3,
    "justify": 4,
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
_ppt_outline_cache: dict[str, Any] = {"sig": None, "ts": 0.0, "outline": []}
PPT_CACHE_TTL_SEC = 4.0


def invalidate_ppt_cache() -> None:
    _ppt_outline_cache["sig"] = None
    _ppt_outline_cache["ts"] = 0.0


def set_preferred_ppt_hwnd(hwnd: Optional[int]) -> None:
    global _preferred_ppt_hwnd
    _preferred_ppt_hwnd = hwnd


def get_ppt_app(allow_create: bool = False) -> Any:
    app = attach_ppt_by_hwnd(_preferred_ppt_hwnd)
    if app is not None:
        return app
    if allow_create and win32com is not None:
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
        slide = ppt.ActiveWindow.View.Slide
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


def _apply_font_to_text_range(
    tr: Any,
    font_name: Any = None,
    font_size: Any = None,
    font_color: Any = None,
    bold: Any = None,
    italic: Any = None,
) -> None:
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


def get_ppt_context(app: Any = None, force_full: bool = False) -> dict[str, Any]:
    try:
        ppt = app or get_ppt_app(allow_create=False)
        if int(ppt.Presentations.Count) == 0:
            return {"app": "ppt", "connected": False, "reason": "PowerPoint 已打开但当前没有演示文稿。"}
        pres = _get_active_presentation(ppt)
        pres_name = str(pres.Name)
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
                "presentationName": pres_name,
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
        cur_slide_idx = int(slide.SlideIndex)
        shapes_info: list[dict[str, Any]] = []
        slide_title = ""
        for idx in range(1, int(slide.Shapes.Count) + 1):
            shp = slide.Shapes(idx)
            if getattr(shp, "HasTextFrame", 0):
                txt = str(shp.TextFrame.TextRange.Text or "").replace("\r", "\n")
                name = str(shp.Name)
                if not slide_title and ("Title" in name or "标题" in name or idx == 1):
                    slide_title = txt.strip()
                item: dict[str, Any] = {"index": idx, "name": name, "text": txt}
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

        cache_sig = (pres_name, slide_count, cur_slide_idx)
        now = time.monotonic()
        if (
            not force_full
            and _ppt_outline_cache["sig"] == cache_sig
            and (now - float(_ppt_outline_cache["ts"])) < PPT_CACHE_TTL_SEC
        ):
            slides_outline = list(_ppt_outline_cache["outline"])
        else:
            slides_outline = []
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
                    slides_outline.append({
                        "index": s_idx,
                        "title": s_title or f"第 {s_idx} 页",
                        "summary": " | ".join(snippets)[:180],
                        "shapeCount": s_shapes,
                    })
                except Exception:
                    continue
            _ppt_outline_cache.update({"sig": cache_sig, "ts": now, "outline": slides_outline})

        selected_text = ""
        selected_shape_index: Optional[int] = None
        selected_shape_name = ""
        try:
            sel = ppt.ActiveWindow.Selection
            sel_type = int(sel.Type)
            if sel_type == 3:
                selected_text = str(sel.TextRange.Text or "").replace("\r", "\n")
                try:
                    if int(sel.ShapeRange.Count) >= 1:
                        selected_shape_name = str(sel.ShapeRange(1).Name)
                except Exception:
                    pass
            elif sel_type == 2 and int(sel.ShapeRange.Count) >= 1:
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
            "presentationName": pres_name,
            "slideCount": slide_count,
            "currentSlideIndex": cur_slide_idx,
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

    invalidate_ppt_cache()
    kind = snap.get("kind")
    if kind == "ppt_shape_text":
        slide = pres.Slides.FindBySlideID(int(snap["slideId"]))
        slide.Shapes(int(snap["shapeIndex"])).TextFrame.TextRange.Text = str(snap["oldText"])
        return "已恢复幻灯片文本框原文"

    if kind == "ppt_delete_slide":
        pres.Slides.FindBySlideID(int(snap["slideId"])).Delete()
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
        pres.Slides.FindBySlideID(int(snap["slideId"])).MoveTo(int(snap["oldIndex"]))
        return f"已将幻灯片移回第 {snap['oldIndex']} 页"

    if kind == "ppt_notes":
        _set_notes_text(pres.Slides.FindBySlideID(int(snap["slideId"])), str(snap["oldNotes"]))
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
    import actions  # noqa: F401
    from action_registry import get_action

    spec = get_action(action_type)
    if spec is None or spec.domain != "ppt":
        raise OfficeBridgeError(f"未知的 PowerPoint 操作类型: {action_type}")
    invalidate_ppt_cache()
    return spec.handler(action_type, params)
