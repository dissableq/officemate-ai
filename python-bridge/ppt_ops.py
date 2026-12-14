from __future__ import annotations

from typing import Any, Optional
import pywintypes
import win32com.client

from com_attach import attach_ppt_by_hwnd
from excel_ops import OfficeBridgeError, wrap_com_error


PP_LAYOUT_TEXT = 2  # ppLayoutText (Title and Content)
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
        if slide_count == 0:
            return {
                "app": "ppt",
                "connected": True,
                "presentationName": str(pres.Name),
                "slideCount": 0,
                "currentSlideIndex": 0,
                "shapes": [],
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
                if not slide_title and ("Title" in name or idx == 1):
                    slide_title = txt.strip()
                shapes_info.append(
                    {
                        "index": idx,
                        "name": name,
                        "text": txt,
                    }
                )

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
            "shapes": shapes_info,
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

    if kind == "ppt_notes":
        slide = pres.Slides.FindBySlideID(int(snap["slideId"]))
        _set_notes_text(slide, str(snap["oldNotes"]))
        return "已恢复演讲者备注"

    return "未知的 PPT 撤销快照。"


def execute_ppt_action(action_type: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    try:
        ppt = get_ppt_app(allow_create=False)
        pres, slide = _get_active_slide(ppt)
        snapshots: list[dict[str, Any]] = []

        if action_type == "ppt.update_slide_text":
            new_text = str(params.get("text", ""))
            target_shape = None
            target_idx = params.get("shapeIndex")

            if target_shape is None and target_idx is not None:
                idx = int(target_idx)
                if 1 <= idx <= int(slide.Shapes.Count):
                    target_shape = slide.Shapes(idx)

            if target_shape is None:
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
                    raise OfficeBridgeError("当前幻灯片没有可编辑的文本框。")
                if role == "title":
                    target_shape = text_shapes[0][1]
                else:
                    target_shape = text_shapes[-1][1]

            # Find its 1-based index on slide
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

            insert_pos = int(slide.SlideIndex) + 1 if int(pres.Slides.Count) > 0 else 1
            if str(params.get("position", "after")).lower() == "end":
                insert_pos = int(pres.Slides.Count) + 1

            new_slide = pres.Slides.Add(insert_pos, PP_LAYOUT_TEXT)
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

        raise OfficeBridgeError(f"未知的 PowerPoint 操作类型: {action_type}")
    except Exception as err:
        raise wrap_com_error(err, "PowerPoint") from err
