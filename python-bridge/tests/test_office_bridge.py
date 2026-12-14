from __future__ import annotations

import gc
import json
from pathlib import Path
import subprocess
import sys
import time
import urllib.request
import pytest
import pythoncom
import win32com.client

BRIDGE_DIR = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(BRIDGE_DIR))

import action_executor  # noqa: E402
import excel_ops        # noqa: E402
import ppt_ops          # noqa: E402
import word_ops         # noqa: E402


@pytest.fixture(autouse=True)
def reset_undo():
    action_executor.clear_undo_stack()
    yield
    action_executor.clear_undo_stack()


def test_excel_full_workflow_and_undo(monkeypatch):
    pythoncom.CoInitialize()
    xl = None
    wb = None
    try:
        xl = win32com.client.DispatchEx("Excel.Application")
        xl.Visible = False
        xl.DisplayAlerts = False
        wb = xl.Workbooks.Add()
        ws = wb.ActiveSheet
        ws.Name = "SalesTest"

        # Seed table with duplicates & dirty spacing
        ws.Range("A1:D5").Value = (
            ("部门", "一月", "二月", "三月"),
            (" 华东 ", 100, 120, 140),
            ("华南", 200, 220, 260),
            (" 华东 ", 100, 120, 140),
            ("西北", 40, 50, 60),
        )
        ws.Range("A1:D5").Select()

        # Route get_excel_app to our isolated test Excel instance
        monkeypatch.setattr(excel_ops, "get_excel_app", lambda allow_create=False: xl)

        ctx = excel_ops.get_excel_context()
        assert ctx["connected"] is True
        assert ctx["sheetName"] == "SalesTest"
        assert ctx["selectionAddress"] == "A1:D5"
        assert ctx["rowCount"] == 5
        assert ctx["colCount"] == 4

        # 1. Clean data (trim + deduplicate)
        res_clean = action_executor.execute_actions(
            [
                {
                    "type": "excel.clean_data",
                    "params": {"range": "A2:D5", "operations": ["trim", "deduplicate"]},
                }
            ]
        )
        assert res_clean["ok"] is True
        assert ws.Range("A2").Value == "华东"
        # Duplicate row removed; trailing row cleared
        assert ws.Range("A4").Value == "西北"
        assert ws.Range("A5").Value in (None, "")

        # 2. Write dynamic SUM formulas in column E (E2:E4)
        res_fml = action_executor.execute_actions(
            [
                {
                    "type": "excel.write_values",
                    "params": {"range": "E1", "values": [["合计"]]},
                },
                {
                    "type": "excel.write_formulas",
                    "params": {
                        "range": "E2:E4",
                        "formulas": [["=SUM(B2:D2)"], ["=SUM(B3:D3)"], ["=SUM(B4:D4)"]],
                    },
                },
            ]
        )
        assert res_fml["ok"] is True
        assert ws.Range("E2").Value == 360
        assert ws.Range("E3").Value == 680
        assert ws.Range("E4").Value == 150

        # 3. Conditional highlight below average in E2:E4
        res_hl = action_executor.execute_actions(
            [
                {
                    "type": "excel.conditional_highlight",
                    "params": {
                        "range": "E2:E4",
                        "operator": "below_avg",
                        "fillColor": "#FEE2E2",
                        "bold": True,
                    },
                }
            ]
        )
        assert res_hl["ok"] is True
        # Average is (360+680+150)/3 = 396.67, so E2 (360) and E4 (150) are highlighted
        expected_bgr = excel_ops.hex_to_bgr_int("#FEE2E2")
        assert int(ws.Range("E2").Interior.Color) == expected_bgr
        assert int(ws.Range("E4").Interior.Color) == expected_bgr

        # Undo highlight and verify color reverted
        undo_hl = action_executor.undo_last_batch()
        assert undo_hl["ok"] is True
        assert int(ws.Range("E4").Interior.ColorIndex) == excel_ops.XL_COLOR_INDEX_NONE

        # 4. Sort range A1:E4 descending by column 5
        res_sort = action_executor.execute_actions(
            [
                {
                    "type": "excel.sort_range",
                    "params": {"range": "A1:E4", "columnIndex": 5, "order": "desc", "hasHeader": True},
                }
            ]
        )
        assert res_sort["ok"] is True
        assert ws.Range("A2").Value == "华南"
        assert ws.Range("E2").Value == 680

        # 5. Create chart & add sheet, then undo both
        res_chart = action_executor.execute_actions(
            [
                {
                    "type": "excel.create_chart",
                    "params": {"dataRange": "A1:D4", "chartType": "column", "title": "销售对比"},
                },
                {
                    "type": "excel.add_sheet",
                    "params": {"name": "汇总分析", "headers": ["指标", "值"], "rows": [["最高", 680]]},
                },
            ]
        )
        assert res_chart["ok"] is True
        assert int(ws.ChartObjects().Count) == 1
        assert int(wb.Worksheets.Count) >= 2

        undo_chart_sheet = action_executor.undo_last_batch()
        assert undo_chart_sheet["ok"] is True
        assert int(ws.ChartObjects().Count) == 0

        # 6. Auto sum (row & col total) + clear formatting + undo
        res_sum = action_executor.execute_actions(
            [
                {
                    "type": "excel.auto_sum",
                    "params": {"range": "A1:D4", "addRowTotal": True, "addColTotal": True},
                },
                {
                    "type": "excel.clear_formatting",
                    "params": {"range": "A5:D5"},
                },
            ]
        )
        assert res_sum["ok"] is True
        assert ws.Range("A5").Value == "合计"
        assert ws.Range("B5").Value == 340
        assert int(ws.Range("B5").Interior.ColorIndex) == excel_ops.XL_COLOR_INDEX_NONE

        undo_sum = action_executor.undo_last_batch()
        assert undo_sum["ok"] is True
        assert ws.Range("A5").Value in (None, "")
    finally:
        if wb is not None:
            try:
                wb.Close(False)
            except Exception:
                pass
        if xl is not None:
            try:
                xl.Quit()
            except Exception:
                pass
        wb = None
        xl = None
        gc.collect()
        pythoncom.CoUninitialize()


def test_word_operations_and_undo(monkeypatch):
    pythoncom.CoInitialize()
    wd = None
    doc = None
    try:
        wd = win32com.client.DispatchEx("Word.Application")
        wd.Visible = False
        wd.DisplayAlerts = 0
        doc = wd.Documents.Add()
        doc.Content.Text = "原始合同条款内容。"
        doc.Range(0, 4).Select()

        monkeypatch.setattr(word_ops, "get_word_app", lambda allow_create=False: wd)

        ctx = word_ops.get_word_context()
        assert ctx["connected"] is True
        assert ctx["hasSelection"] is True

        res = action_executor.execute_actions(
            [
                {"type": "word.replace_selection", "params": {"text": "修订后的正式"}},
                {
                    "type": "word.insert_table",
                    "params": {"headers": ["项目", "金额"], "rows": [["服务费", "5000"]]},
                },
                {"type": "word.add_comment", "params": {"text": "请复核金额"}},
            ]
        )
        assert res["ok"] is True
        assert "修订后的正式" in str(doc.Content.Text)
        assert int(doc.Tables.Count) == 1
        assert int(doc.Comments.Count) == 1

        undo_res = action_executor.undo_last_batch()
        assert undo_res["ok"] is True
        assert int(doc.Comments.Count) == 0
        assert int(doc.Tables.Count) == 0
        assert "原始合同条款内容" in str(doc.Content.Text)
    finally:
        if doc is not None:
            try:
                doc.Saved = True
                doc.Close(0)
            except Exception:
                pass
            doc = None
        if wd is not None:
            try:
                wd.Quit(0)
            except Exception:
                pass
            wd = None
        gc.collect()
        pythoncom.CoUninitialize()


def test_ppt_operations_and_undo(monkeypatch):
    pythoncom.CoInitialize()
    ppt = None
    pres = None
    try:
        ppt = win32com.client.DispatchEx("PowerPoint.Application")
        # PowerPoint often requires WithWindow=False for headless Add
        pres = ppt.Presentations.Add(WithWindow=False)
        slide = pres.Slides.Add(1, 2)
        slide.Shapes.Title.TextFrame.TextRange.Text = "旧标题"
        slide.Shapes(2).TextFrame.TextRange.Text = "旧正文内容"

        monkeypatch.setattr(ppt_ops, "get_ppt_app", lambda allow_create=False: ppt)
        # Ensure _get_active_slide works even when WithWindow=False
        monkeypatch.setattr(ppt_ops, "_get_active_slide", lambda _app: (pres, pres.Slides(1)))

        ctx = ppt_ops.get_ppt_context()
        assert ctx["connected"] is True
        assert ctx["slideCount"] == 1

        res = action_executor.execute_actions(
            [
                {"type": "ppt.update_slide_text", "params": {"text": "新版核心要点", "target": "body"}},
                {"type": "ppt.set_notes", "params": {"notes": "开场白备注"}},
                {
                    "type": "ppt.add_slide",
                    "params": {"title": "总结页", "bullets": ["第一点", "第二点"], "position": "end"},
                },
            ]
        )
        assert res["ok"] is True
        assert int(pres.Slides.Count) == 2
        assert "新版核心要点" in str(pres.Slides(1).Shapes(2).TextFrame.TextRange.Text)

        undo_res = action_executor.undo_last_batch()
        assert undo_res["ok"] is True
        assert int(pres.Slides.Count) == 1
        assert "旧正文内容" in str(pres.Slides(1).Shapes(2).TextFrame.TextRange.Text)
    finally:
        if pres is not None:
            try:
                pres.Close()
            except Exception:
                pass
        if ppt is not None:
            try:
                ppt.Quit()
            except Exception:
                pass
        pres = None
        ppt = None
        gc.collect()
        pythoncom.CoUninitialize()


def test_http_bridge_server_startup_and_auth():
    python_exe = BRIDGE_DIR / ".venv" / "Scripts" / "python.exe"
    server_py = BRIDGE_DIR / "server.py"
    token = "test_secret_token_123"
    proc = subprocess.Popen(
        [str(python_exe), "-u", str(server_py), "--port", "0", "--token", token],
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
    )
    try:
        line = proc.stdout.readline()
        info = json.loads(line)
        assert info["ready"] is True
        port = info["port"]

        with urllib.request.urlopen(f"http://127.0.0.1:{port}/health", timeout=5) as resp:
            assert resp.status == 200
            data = json.loads(resp.read().decode("utf-8"))
            assert data["ok"] is True

        req = urllib.request.Request(
            f"http://127.0.0.1:{port}/api/actions/preview",
            data=json.dumps(
                {
                    "actions": [
                        {"type": "excel.write_formulas", "params": {"range": "E2:E4", "formulas": [["=SUM(B2:D2)"]]}}
                    ]
                }
            ).encode("utf-8"),
            headers={"Content-Type": "application/json", "X-Bridge-Token": token},
            method="POST",
        )
        with urllib.request.urlopen(req, timeout=5) as resp:
            preview = json.loads(resp.read().decode("utf-8"))
            assert preview["ok"] is True
            assert preview["count"] == 1
    finally:
        proc.terminate()
        try:
            proc.wait(timeout=5)
        except subprocess.TimeoutExpired:
            proc.kill()
