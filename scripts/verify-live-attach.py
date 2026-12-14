from __future__ import annotations

import json
import os
from pathlib import Path
import shutil
import subprocess
import tempfile
import time
import urllib.request
import pythoncom
import win32com.client


def http_get(port: int, token: str, route: str) -> dict:
    req = urllib.request.Request(
        f"http://127.0.0.1:{port}{route}",
        headers={"X-Bridge-Token": token},
    )
    with urllib.request.urlopen(req, timeout=10) as resp:
        return json.loads(resp.read().decode("utf-8"))


def wait_until(predicate, timeout_sec: float = 12.0, step_sec: float = 0.4):
    deadline = time.time() + timeout_sec
    last_val = None
    while time.time() < deadline:
        last_val = predicate()
        if last_val:
            return last_val
        time.sleep(step_sec)
    raise AssertionError(f"Condition timed out after {timeout_sec}s; last={last_val}")


def main() -> None:
    root = Path(__file__).resolve().parent.parent
    bridge_exe = root / "build-resources" / "bridge" / "office-bridge" / "office-bridge.exe"
    assert bridge_exe.exists(), f"Missing packaged bridge exe: {bridge_exe}"

    tmp_dir = Path(tempfile.mkdtemp(prefix="officemate_live_"))
    xlsx_path = tmp_dir / "live_test.xlsx"
    docx_path = tmp_dir / "live_test.docx"
    pptx_path = tmp_dir / "live_test.pptx"

    # Prepare 3 temporary documents headlessly before starting the live test
    pythoncom.CoInitialize()
    xl0 = wd0 = pp0 = None
    try:
        xl0 = win32com.client.DispatchEx("Excel.Application")
        xl0.Visible = False
        xl0.DisplayAlerts = False
        wb = xl0.Workbooks.Add()
        ws = wb.ActiveSheet
        ws.Range("A1:C3").Value = (
            ("城市", "一月", "二月"),
            ("北京", 100, 120),
            ("上海", 200, 260),
        )
        wb.SaveAs(str(xlsx_path))
        wb.Close(False)
        xl0.Quit()

        wd0 = win32com.client.DispatchEx("Word.Application")
        wd0.Visible = False
        wd0.DisplayAlerts = 0
        doc = wd0.Documents.Add()
        doc.Content.Text = "第一段测试文字。\r第二段需要修改的核心条款内容。"
        doc.SaveAs(str(docx_path))
        doc.Close(False)
        wd0.Quit(0)

        pp0 = win32com.client.DispatchEx("PowerPoint.Application")
        pres = pp0.Presentations.Add(WithWindow=False)
        s1 = pres.Slides.Add(1, 2)
        s1.Shapes.Title.TextFrame.TextRange.Text = "封面页标题"
        s1.Shapes(2).TextFrame.TextRange.Text = "第一页正文要点"
        s2 = pres.Slides.Add(2, 2)
        s2.Shapes.Title.TextFrame.TextRange.Text = "第二页总结"
        s2.Shapes(2).TextFrame.TextRange.Text = "第二页关键结论内容"
        pres.SaveAs(str(pptx_path))
        pres.Close()
        pp0.Quit()
    finally:
        xl0 = wd0 = pp0 = None
        time.sleep(0.8)

    # 1. Start packaged office-bridge.exe FIRST while ZERO Office windows exist
    token = "live_test_token"
    proc = subprocess.Popen(
        [str(bridge_exe), "--port", "0", "--token", token],
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
    )
    live_xl = live_wd = live_pp = None
    try:
        ready_line = proc.stdout.readline()
        ready = json.loads(ready_line)
        port = int(ready["port"])

        init_ctx = http_get(port, token, "/api/context?app=auto")
        assert init_ctx["connected"] is False, f"Expected disconnected initially, got {init_ctx}"
        print("STEP1_INIT_DISCONNECTED_OK")

        # 2. Open Excel AFTER launching bridge -> verify auto-connect & live selection updates
        os.startfile(str(xlsx_path))
        ctx_xl = wait_until(
            lambda: (
                lambda c: c
                if c.get("connected") and c.get("app") == "excel" and c.get("activeWindow")
                else None
            )(http_get(port, token, "/api/context?app=auto"))
        )
        assert ctx_xl["workbookName"] == "live_test.xlsx"
        xl_hwnd = int(ctx_xl["activeWindow"]["hwnd"])
        print("STEP2_EXCEL_AUTO_CONNECTED_OK:", ctx_xl["workbookName"], ctx_xl["selectionAddress"])

        # Change Excel selection dynamically and edit a cell -> confirm real-time reflection
        import sys
        sys.path.insert(0, str(root / "python-bridge"))
        from com_attach import attach_excel_by_hwnd, attach_word_by_hwnd, attach_ppt_by_hwnd

        live_xl = attach_excel_by_hwnd(xl_hwnd)
        live_xl.ActiveSheet.Range("B2:C3").Select()
        live_xl.ActiveSheet.Range("B2").Value = 999
        ctx_xl2 = http_get(port, token, "/api/context?app=auto")
        assert ctx_xl2["selectionAddress"] == "B2:C3"
        assert ctx_xl2["values"][0][0] == 999
        print("STEP3_EXCEL_LIVE_SELECTION_OK:", ctx_xl2["selectionAddress"], ctx_xl2["values"])

        # 3. Open Word AFTER Excel & bridge -> verify auto-switch + live selection update
        os.startfile(str(docx_path))
        ctx_wd = wait_until(
            lambda: (
                lambda c: c
                if c.get("connected") and c.get("app") == "word" and c.get("activeWindow")
                else None
            )(http_get(port, token, "/api/context?app=auto"))
        )
        assert ctx_wd["documentName"] == "live_test.docx"
        live_wd = attach_word_by_hwnd(ctx_wd["activeWindow"]["hwnd"])
        live_wd.ActiveDocument.Range(8, 18).Select()
        ctx_wd2 = http_get(port, token, "/api/context?app=word")
        assert ctx_wd2["hasSelection"] is True
        assert len(ctx_wd2["selectionText"].strip()) >= 5
        print("STEP4_WORD_LIVE_SELECTION_OK:", repr(ctx_wd2["selectionText"]))

        # 4. Open PowerPoint AFTER Word -> verify auto-switch + slide switch + shape selection
        os.startfile(str(pptx_path))
        ctx_pp = wait_until(
            lambda: (
                lambda c: c
                if c.get("connected") and c.get("app") == "ppt" and c.get("activeWindow")
                else None
            )(http_get(port, token, "/api/context?app=auto"))
        )
        assert ctx_pp["presentationName"] == "live_test.pptx"
        live_pp = attach_ppt_by_hwnd(ctx_pp["activeWindow"]["hwnd"])
        live_pp.ActiveWindow.View.GotoSlide(2)
        live_pp.ActivePresentation.Slides(2).Shapes(2).Select()
        ctx_pp2 = http_get(port, token, "/api/context?app=ppt")
        assert ctx_pp2["currentSlideIndex"] == 2
        assert "第二页关键结论内容" in ctx_pp2["selectedText"]
        print("STEP5_PPT_LIVE_SLIDE_AND_SHAPE_OK:", ctx_pp2["currentSlideIndex"], repr(ctx_pp2["selectedText"]))

        # 5. Verify multi-document hwnd locking switches back to Excel while Word & PPT stay open
        ctx_locked = http_get(port, token, f"/api/context?app=excel&hwnd={xl_hwnd}")
        assert ctx_locked["connected"] is True
        assert ctx_locked["app"] == "excel"
        assert ctx_locked["lockedHwnd"] == xl_hwnd
        assert ctx_locked["workbookName"] == "live_test.xlsx"
        assert len(ctx_locked.get("windows") or []) >= 2
        print("STEP6_MULTI_WINDOW_LOCK_OK: windows=", len(ctx_locked["windows"]), "locked=", ctx_locked["lockedHwnd"])

        print("ALL_LIVE_ATTACH_TESTS_PASSED")
    finally:
        # Cleanly close all opened Office test apps & bridge process
        for obj, kind in ((live_xl, "xl"), (live_wd, "wd"), (live_pp, "pp")):
            if obj is not None:
                try:
                    if kind == "xl":
                        obj.DisplayAlerts = False
                        for w in list(obj.Workbooks):
                            w.Close(False)
                        obj.Quit()
                    elif kind == "wd":
                        obj.DisplayAlerts = 0
                        for d in list(obj.Documents):
                            d.Close(False)
                        obj.Quit(0)
                    else:
                        for pr in list(obj.Presentations):
                            pr.Close()
                        obj.Quit()
                except Exception:
                    pass
        for getter in ("Excel.Application", "Word.Application", "PowerPoint.Application"):
            try:
                app_obj = win32com.client.GetActiveObject(getter)
                if getter == "Excel.Application":
                    app_obj.DisplayAlerts = False
                    for w in list(app_obj.Workbooks):
                        w.Close(False)
                    app_obj.Quit()
                elif getter == "Word.Application":
                    app_obj.DisplayAlerts = 0
                    for d in list(app_obj.Documents):
                        d.Close(False)
                    app_obj.Quit(0)
                else:
                    for pr in list(app_obj.Presentations):
                        pr.Close()
                    app_obj.Quit()
            except Exception:
                pass
        proc.terminate()
        try:
            proc.wait(timeout=5)
        except subprocess.TimeoutExpired:
            proc.kill()
        pythoncom.CoUninitialize()
        time.sleep(0.6)
        shutil.rmtree(tmp_dir, ignore_errors=True)


if __name__ == "__main__":
    main()
