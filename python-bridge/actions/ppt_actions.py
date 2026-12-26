from __future__ import annotations

import re
from typing import Any

from action_registry import register_action
from com_utils import OfficeBridgeError, hex_to_bgr_int
import ppt_ops


def _try_start_undo_entry(ppt: Any) -> None:
    try:
        ppt.StartNewUndoEntry()
    except Exception:
        pass


def _run_ppt_action(fn: Any, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    try:
        ppt = ppt_ops.get_ppt_app(allow_create=False)
        pres, active_slide = ppt_ops._get_active_slide(ppt)
        slide = ppt_ops._resolve_slide(pres, active_slide, params.get("slideIndex"))
        return fn(ppt, pres, slide, params)
    except Exception as err:
        raise ppt_ops.wrap_com_error(err, "PowerPoint") from err


@register_action(
    "ppt.update_slide_text",
    "ppt",
    risk="medium",
    describe=lambda p, _r: (f"修改幻灯片文本：{str(p.get('text', ''))[:35]}", "medium"),
)
def _act_update_slide_text(_atype: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    def run(ppt: Any, pres: Any, slide: Any, p: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
        new_text = str(p.get("text", ""))
        target_shape = None
        target_idx = p.get("shapeIndex")
        if target_idx is not None:
            idx = int(target_idx)
            if 1 <= idx <= int(slide.Shapes.Count):
                target_shape = slide.Shapes(idx)
        if target_shape is None and p.get("slideIndex") is None:
            try:
                sel = ppt.ActiveWindow.Selection
                if int(sel.Type) in (2, 3) and int(sel.ShapeRange.Count) >= 1:
                    cand = sel.ShapeRange(1)
                    if getattr(cand, "HasTextFrame", 0):
                        target_shape = cand
            except Exception:
                pass
        if target_shape is None:
            role = str(p.get("target", "body")).lower()
            text_shapes = [
                (idx, slide.Shapes(idx))
                for idx in range(1, int(slide.Shapes.Count) + 1)
                if getattr(slide.Shapes(idx), "HasTextFrame", 0)
            ]
            if not text_shapes:
                raise OfficeBridgeError("目标幻灯片没有可编辑的文本框。")
            target_shape = text_shapes[0][1] if role == "title" else text_shapes[-1][1]
        found_idx = None
        for idx in range(1, int(slide.Shapes.Count) + 1):
            if slide.Shapes(idx).Name == target_shape.Name:
                found_idx = idx
                break
        old_text = str(target_shape.TextFrame.TextRange.Text or "")
        _try_start_undo_entry(ppt)
        target_shape.TextFrame.TextRange.Text = new_text
        snapshots = []
        if found_idx is not None:
            snapshots.append({
                "kind": "ppt_shape_text",
                "presentationName": str(pres.Name),
                "slideId": int(slide.SlideID),
                "shapeIndex": found_idx,
                "oldText": old_text,
            })
        return f"已更新第 {int(slide.SlideIndex)} 页文本框内容", snapshots

    return _run_ppt_action(run, params)


@register_action(
    "ppt.add_slide",
    "ppt",
    risk="low",
    describe=lambda p, _r: (f"新建幻灯片「{p.get('title', '新页面')}」", "low"),
)
def _act_add_slide(_atype: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    def run(ppt: Any, pres: Any, slide: Any, p: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
        title = str(p.get("title") or "新幻灯片")
        bullets = p.get("bullets") or []
        body_text = p.get("body")
        notes = p.get("notes")
        layout_key = str(p.get("layout", "text")).lower().strip()
        layout_id = (
            ppt_ops.PP_LAYOUT_TITLE
            if layout_key == "title"
            else (ppt_ops.PP_LAYOUT_BLANK if layout_key == "blank" else ppt_ops.PP_LAYOUT_TEXT)
        )
        insert_pos = int(slide.SlideIndex) + 1 if int(pres.Slides.Count) > 0 else 1
        pos_opt = str(p.get("position", "after")).lower()
        if pos_opt == "end":
            insert_pos = int(pres.Slides.Count) + 1
        elif pos_opt == "start":
            insert_pos = 1

        _try_start_undo_entry(ppt)
        new_slide = pres.Slides.Add(insert_pos, layout_id)
        try:
            if getattr(new_slide.Shapes, "HasTitle", 0) or int(new_slide.Shapes.Count) >= 1:
                new_slide.Shapes.Title.TextFrame.TextRange.Text = title
        except Exception:
            pass
        content_str = "\r".join(str(b) for b in bullets) if isinstance(bullets, list) and bullets else (str(body_text).replace("\n", "\r") if body_text else "")
        if content_str and int(new_slide.Shapes.Count) >= 2:
            try:
                new_slide.Shapes(2).TextFrame.TextRange.Text = content_str
            except Exception:
                pass
        if notes:
            ppt_ops._set_notes_text(new_slide, str(notes))
        try:
            ppt.ActiveWindow.View.GotoSlide(int(new_slide.SlideIndex))
        except Exception:
            pass
        return f"已新建第 {int(new_slide.SlideIndex)} 页幻灯片「{title}」", [
            {"kind": "ppt_delete_slide", "presentationName": str(pres.Name), "slideId": int(new_slide.SlideID)}
        ]

    return _run_ppt_action(run, params)


@register_action(
    "ppt.delete_slide",
    "ppt",
    risk="high",
    describe=lambda p, _r: (f"删除第 {p.get('slideIndex', '当前')} 页幻灯片", "high"),
)
def _act_delete_slide(_atype: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    def run(ppt: Any, pres: Any, slide: Any, _p: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
        idx = int(slide.SlideIndex)
        _try_start_undo_entry(ppt)
        slide.Delete()
        return f"已删除第 {idx} 页幻灯片", [
            {"kind": "ppt_noop", "presentationName": str(pres.Name), "reason": f"已删除第 {idx} 页（可在 PowerPoint 中按 Ctrl+Z 恢复）。"}
        ]

    return _run_ppt_action(run, params)


@register_action(
    "ppt.duplicate_slide",
    "ppt",
    risk="low",
    describe=lambda p, _r: (f"复制第 {p.get('slideIndex', '当前')} 页幻灯片", "low"),
)
def _act_duplicate_slide(_atype: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    def run(ppt: Any, pres: Any, slide: Any, _p: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
        _try_start_undo_entry(ppt)
        dup_slide = slide.Duplicate()(1)
        return f"已复制第 {int(slide.SlideIndex)} 页到第 {int(dup_slide.SlideIndex)} 页", [
            {"kind": "ppt_delete_slide", "presentationName": str(pres.Name), "slideId": int(dup_slide.SlideID)}
        ]

    return _run_ppt_action(run, params)


@register_action(
    "ppt.reorder_slide",
    "ppt",
    risk="medium",
    describe=lambda p, _r: (f"将第 {p.get('fromIndex', '当前')} 页移动到第 {p.get('toIndex', 1)} 页", "medium"),
)
def _act_reorder_slide(_atype: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    def run(ppt: Any, pres: Any, slide: Any, p: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
        from_idx = int(p.get("fromIndex") or slide.SlideIndex)
        to_idx = int(p.get("toIndex") or 1)
        total = int(pres.Slides.Count)
        if from_idx < 1 or from_idx > total or to_idx < 1 or to_idx > total:
            raise OfficeBridgeError(f"页码超出范围（共 {total} 页）。")
        _try_start_undo_entry(ppt)
        src = pres.Slides(from_idx)
        src.MoveTo(to_idx)
        return f"已将第 {from_idx} 页移动到第 {to_idx} 页", [
            {"kind": "ppt_reorder_slide", "presentationName": str(pres.Name), "slideId": int(src.SlideID), "oldIndex": from_idx}
        ]

    return _run_ppt_action(run, params)


def _desc_format_slide(p: dict[str, Any], _r: str) -> tuple[str, str]:
    if p.get("scope") == "all":
        scope_label = "全部幻灯片"
    else:
        slide_idx = p.get("slideIndex", "当前")
        scope_label = f"第 {slide_idx} 页"
    return f"排版美化 {scope_label} 的字体、配色与背景", "low"


@register_action(
    "ppt.format_slide",
    "ppt",
    risk="low",
    describe=_desc_format_slide,
)
def _act_format_slide(_atype: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    def run(ppt: Any, pres: Any, slide: Any, p: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
        _try_start_undo_entry(ppt)
        scope = str(p.get("scope", "current")).lower().strip()
        if scope == "all":
            total = int(pres.Slides.Count)
            for s_idx in range(1, total + 1):
                ppt_ops._format_single_slide(pres.Slides(s_idx), p)
            label = f"全部 {total} 页幻灯片"
        else:
            ppt_ops._format_single_slide(slide, p)
            label = f"第 {int(slide.SlideIndex)} 页幻灯片"
        return f"已完成{label}排版美化", [
            {"kind": "ppt_noop", "presentationName": str(pres.Name), "reason": "样式排版已合并为单步记录，如需还原请在 PowerPoint 中按一次 Ctrl+Z。"}
        ]

    return _run_ppt_action(run, params)


@register_action(
    "ppt.auto_typeset",
    "ppt",
    risk="low",
    describe=lambda p, _r: (f"全套 PPT 一键统一排版（主题：{p.get('theme', 'corporate_blue')}）", "low"),
)
def _act_auto_typeset(_atype: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    def run(ppt: Any, pres: Any, _slide: Any, p: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
        theme_key = str(p.get("theme", "corporate_blue")).lower().strip()
        cfg = dict(ppt_ops.PPT_THEME_PRESETS.get(theme_key, ppt_ops.PPT_THEME_PRESETS["corporate_blue"]))
        for k in ("backgroundColor", "titleFontName", "titleFontSize", "titleFontColor", "titleBold", "bodyFontName", "bodyFontSize", "bodyFontColor", "lineSpacing"):
            if p.get(k) is not None:
                cfg[k] = p[k]
        _try_start_undo_entry(ppt)
        total = int(pres.Slides.Count)
        for s_idx in range(1, total + 1):
            ppt_ops._format_single_slide(pres.Slides(s_idx), cfg)
        return f"已完成全套 {total} 页 PPT 统一排版（主题：{theme_key}）", [
            {"kind": "ppt_noop", "presentationName": str(pres.Name), "reason": "全套 PPT 统一排版已合并为单步记录，如需还原请在 PowerPoint 中按一次 Ctrl+Z。"}
        ]

    return _run_ppt_action(run, params)


@register_action("ppt.add_textbox", "ppt", risk="low", summary="在幻灯片中新增文本框")
def _act_add_textbox(_atype: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    def run(ppt: Any, pres: Any, slide: Any, p: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
        _try_start_undo_entry(ppt)
        box = slide.Shapes.AddTextbox(
            ppt_ops.MSO_TEXT_ORIENTATION_HORIZONTAL,
            float(p.get("left", 60)),
            float(p.get("top", 120)),
            float(p.get("width", 420)),
            float(p.get("height", 140)),
        )
        tr = box.TextFrame.TextRange
        tr.Text = str(p.get("text") or "").replace("\n", "\r")
        ppt_ops._apply_font_to_text_range(
            tr,
            font_name=p.get("fontName", "微软雅黑"),
            font_size=p.get("fontSize", 16),
            font_color=p.get("fontColor"),
            bold=p.get("bold"),
        )
        if p.get("align"):
            av = ppt_ops.PP_ALIGN_MAP.get(str(p["align"]).lower().strip())
            if av is not None:
                tr.ParagraphFormat.Alignment = av
        if p.get("fillColor"):
            box.Fill.Solid()
            box.Fill.ForeColor.RGB = hex_to_bgr_int(str(p["fillColor"]))
        return f"已在第 {int(slide.SlideIndex)} 页添加文本框", [
            {"kind": "ppt_delete_shape", "presentationName": str(pres.Name), "slideId": int(slide.SlideID), "shapeName": str(box.Name)}
        ]

    return _run_ppt_action(run, params)


@register_action("ppt.add_table", "ppt", risk="low", summary="在幻灯片中插入并美化表格")
def _act_add_table(_atype: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    def run(ppt: Any, pres: Any, slide: Any, p: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
        headers = p.get("headers") or []
        rows_data = p.get("rows") or []
        total_rows = (1 if headers else 0) + len(rows_data)
        if total_rows == 0:
            raise OfficeBridgeError("ppt.add_table 需要至少提供 headers 或 rows。")
        total_cols = max(len(headers), max((len(r) if isinstance(r, list) else 1 for r in rows_data), default=0))
        if total_cols == 0:
            raise OfficeBridgeError("表格列数不能为 0。")
        _try_start_undo_entry(ppt)
        tbl_shape = slide.Shapes.AddTable(
            total_rows,
            total_cols,
            float(p.get("left", 50)),
            float(p.get("top", 110)),
            float(p.get("width", 820)),
            float(p.get("height", min(360, 38 * total_rows))),
        )
        tbl = tbl_shape.Table
        all_rows: list[list[Any]] = []
        if headers:
            all_rows.append(list(headers))
        for r in rows_data:
            all_rows.append(list(r) if isinstance(r, list) else [r])
        font_size = float(p.get("fontSize", 13))
        header_fill = p.get("headerFillColor", "#1E3A8A")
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
        return f"已在第 {int(slide.SlideIndex)} 页插入 {total_rows}×{total_cols} 表格", [
            {"kind": "ppt_delete_shape", "presentationName": str(pres.Name), "slideId": int(slide.SlideID), "shapeName": str(tbl_shape.Name)}
        ]

    return _run_ppt_action(run, params)


@register_action(
    "ppt.find_replace",
    "ppt",
    risk="medium",
    describe=lambda p, _r: (f"全套 PPT 查找替换「{p.get('find', '')}」→「{p.get('replaceWith', '')}」", "medium"),
)
def _act_find_replace(_atype: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    def run(ppt: Any, pres: Any, _slide: Any, p: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
        find_text = str(p.get("find") or "")
        replace_with = str(p.get("replaceWith") or "")
        if not find_text:
            raise OfficeBridgeError("ppt.find_replace 需要提供查找词 find。")
        match_case = bool(p.get("matchCase", False))
        changed_items: list[dict[str, Any]] = []
        replaced_count = 0
        pattern = re.compile(re.escape(find_text), re.IGNORECASE) if not match_case else None
        _try_start_undo_entry(ppt)
        for s_idx in range(1, int(pres.Slides.Count) + 1):
            sl = pres.Slides(s_idx)
            for sh_idx in range(1, int(sl.Shapes.Count) + 1):
                sh = sl.Shapes(sh_idx)
                if not getattr(sh, "HasTextFrame", 0):
                    continue
                old_txt = str(sh.TextFrame.TextRange.Text or "")
                if match_case:
                    if find_text in old_txt:
                        sh.TextFrame.TextRange.Text = old_txt.replace(find_text, replace_with)
                        changed_items.append({"slideId": int(sl.SlideID), "shapeIndex": sh_idx, "oldText": old_txt})
                        replaced_count += 1
                elif pattern is not None and find_text.lower() in old_txt.lower():
                    sh.TextFrame.TextRange.Text = pattern.sub(replace_with, old_txt)
                    changed_items.append({"slideId": int(sl.SlideID), "shapeIndex": sh_idx, "oldText": old_txt})
                    replaced_count += 1
        snapshots = [{"kind": "ppt_multi_text", "presentationName": str(pres.Name), "items": changed_items}] if changed_items else []
        return f"已在全套 PPT 中替换 {replaced_count} 处文本框内容", snapshots

    return _run_ppt_action(run, params)


@register_action("ppt.set_notes", "ppt", risk="low", summary="写入幻灯片演讲者备注")
def _act_set_notes(_atype: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    def run(_ppt: Any, pres: Any, slide: Any, p: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
        notes = str(p.get("notes", ""))
        append = bool(p.get("append", False))
        old_notes = ppt_ops._get_notes_text(slide)
        final_notes = (old_notes + "\n" + notes).strip() if append and old_notes else notes
        ppt_ops._set_notes_text(slide, final_notes)
        return f"已更新第 {int(slide.SlideIndex)} 页演讲者备注", [
            {"kind": "ppt_notes", "presentationName": str(pres.Name), "slideId": int(slide.SlideID), "oldNotes": old_notes}
        ]

    return _run_ppt_action(run, params)


@register_action("ppt.audit_consistency", "ppt", risk="low", summary="体检全套 PPT 字体、字号与空白页一致性")
def _act_audit_consistency(_atype: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    def run(_ppt: Any, pres: Any, _slide: Any, _p: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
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
            parts.append(f"字体种类偏多({len(fonts_seen)}种: {', '.join(sorted(fonts_seen)[:6])})")
        elif fonts_seen:
            parts.append(f"字体较统一({', '.join(sorted(fonts_seen))})")
        if small_text_hits:
            parts.append(f"字号偏小(<12pt): {', '.join(small_text_hits[:12])}")
        if empty_slides:
            parts.append(f"空白页: {empty_slides}")
        return "\n".join(parts), []

    return _run_ppt_action(run, params)


@register_action("ppt.export_notes", "ppt", risk="low", summary="提取并汇总全套 PPT 演讲者备注")
def _act_export_notes(_atype: str, params: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
    def run(_ppt: Any, pres: Any, _slide: Any, _p: dict[str, Any]) -> tuple[str, list[dict[str, Any]]]:
        items: list[str] = []
        total = int(pres.Slides.Count)
        count_with_notes = 0
        for s_idx in range(1, total + 1):
            note = ppt_ops._get_notes_text(pres.Slides(s_idx)).strip()
            if note:
                count_with_notes += 1
                items.append(f"第 {s_idx} 页：{note}")
        if count_with_notes == 0:
            return f"已扫描 {total} 页，暂未发现演讲者备注。", []
        return f"已整理 {count_with_notes}/{total} 页备注：\n" + "\n".join(items), []

    return _run_ppt_action(run, params)
