from __future__ import annotations

import ctypes
from ctypes import wintypes
from typing import Any, Optional
import pythoncom
import win32com.client
import win32gui


OBJID_NATIVEOM = 0xFFFFFFF0
_IID_IDISPATCH_BYTES = bytes(pythoncom.IID_IDispatch)
_OLEACC = ctypes.oledll.oleacc


def _release_raw_com_ptr(ptr_val: int) -> None:
    if not ptr_val:
        return
    try:
        vtbl = ctypes.cast(ptr_val, ctypes.POINTER(ctypes.c_void_p))[0]
        release_fn_ptr = ctypes.cast(vtbl, ctypes.POINTER(ctypes.c_void_p))[2]
        release_fn = ctypes.WINFUNCTYPE(ctypes.c_ulong, ctypes.c_void_p)(release_fn_ptr)
        release_fn(ptr_val)
    except Exception:
        pass


def _attach_window_object(parent_hwnd: int, child_classes: tuple[str, ...]) -> Any:
    if not parent_hwnd or not win32gui.IsWindow(parent_hwnd):
        return None
    child_hwnds: list[int] = []

    def enum_child(ch: int, _extra: Any) -> bool:
        try:
            cls = win32gui.GetClassName(ch)
            if cls in child_classes:
                child_hwnds.append(ch)
        except Exception:
            pass
        return True

    try:
        win32gui.EnumChildWindows(parent_hwnd, enum_child, None)
    except Exception:
        return None

    for ch in child_hwnds:
        ptr = ctypes.c_void_p()
        try:
            hr = _OLEACC.AccessibleObjectFromWindow(
                wintypes.HWND(ch),
                wintypes.DWORD(OBJID_NATIVEOM),
                ctypes.c_char_p(_IID_IDISPATCH_BYTES),
                ctypes.byref(ptr),
            )
            if hr == 0 and ptr.value:
                raw_addr = ptr.value
                try:
                    disp = pythoncom.ObjectFromAddress(raw_addr, pythoncom.IID_IDispatch)
                finally:
                    _release_raw_com_ptr(raw_addr)
                return win32com.client.Dispatch(disp)
        except Exception:
            continue
    return None


def _enum_visible_windows_by_class(class_name: str) -> list[int]:
    result: list[int] = []

    def cb(hwnd: int, _extra: Any) -> bool:
        try:
            if win32gui.IsWindowVisible(hwnd) and win32gui.GetClassName(hwnd) == class_name:
                result.append(int(hwnd))
        except Exception:
            pass
        return True

    try:
        win32gui.EnumWindows(cb, None)
    except Exception:
        pass
    return result


def _is_excel_alive(app: Any) -> bool:
    if app is None:
        return False
    try:
        _ = app.Version
        return True
    except Exception:
        return False


def _scan_rot_for_excel() -> Any:
    """Fallback ROT scan when multiple Excel instances exist and GetActiveObject picks an empty one."""
    try:
        rot = pythoncom.GetRunningObjectTable(0)
        enum = rot.EnumRunning()
        ctx = pythoncom.CreateBindCtx(0)
        fallback_app = None
        while True:
            monikers = enum.Next(1)
            if not monikers:
                break
            moniker = monikers[0]
            try:
                name = moniker.GetDisplayName(ctx, None)
                lower_name = (name or "").lower()
                if lower_name.endswith((".xlsx", ".xlsm", ".xlsb", ".xls", ".csv")):
                    obj = rot.GetObject(moniker)
                    disp = obj.QueryInterface(pythoncom.IID_IDispatch)
                    wb = win32com.client.Dispatch(disp)
                    app = getattr(wb, "Application", None)
                    if _is_excel_alive(app):
                        if getattr(app, "ActiveWorkbook", None) is not None:
                            return app
                        fallback_app = app
            except Exception:
                continue
        return fallback_app
    except Exception:
        return None


def attach_excel_by_hwnd(hwnd: Optional[int] = None) -> Any:
    candidates: list[int] = []
    if hwnd and win32gui.IsWindow(hwnd):
        candidates.append(int(hwnd))
    for w in _enum_visible_windows_by_class("XLMAIN"):
        if w not in candidates:
            candidates.append(w)

    for win_hwnd in candidates:
        win_obj = _attach_window_object(win_hwnd, ("EXCEL7",))
        if win_obj is not None:
            try:
                app = win_obj.Application
                if _is_excel_alive(app):
                    return app
            except Exception:
                pass

    rot_app = _scan_rot_for_excel()
    if rot_app is not None:
        return rot_app

    try:
        app = win32com.client.GetActiveObject("Excel.Application")
        if _is_excel_alive(app):
            return app
    except Exception:
        pass
    return None


def attach_word_by_hwnd(hwnd: Optional[int] = None) -> Any:
    candidates: list[int] = []
    if hwnd and win32gui.IsWindow(hwnd):
        candidates.append(int(hwnd))
    for w in _enum_visible_windows_by_class("OpusApp"):
        if w not in candidates:
            candidates.append(w)

    for win_hwnd in candidates:
        win_obj = _attach_window_object(win_hwnd, ("_WwG",))
        if win_obj is not None:
            try:
                app = win_obj.Application
                _ = app.Version
                return app
            except Exception:
                pass

    try:
        app = win32com.client.GetActiveObject("Word.Application")
        _ = app.Version
        return app
    except Exception:
        return None


def attach_ppt_by_hwnd(hwnd: Optional[int] = None) -> Any:
    candidates: list[int] = []
    if hwnd and win32gui.IsWindow(hwnd):
        candidates.append(int(hwnd))
    for w in _enum_visible_windows_by_class("PPTFrameClass"):
        if w not in candidates:
            candidates.append(w)

    for win_hwnd in candidates:
        win_obj = _attach_window_object(win_hwnd, ("paneClassDC", "mdiClass", "MDIClass"))
        if win_obj is not None:
            try:
                app = win_obj.Application
                _ = app.Version
                return app
            except Exception:
                pass

    try:
        app = win32com.client.GetActiveObject("PowerPoint.Application")
        _ = app.Version
        return app
    except Exception:
        return None
