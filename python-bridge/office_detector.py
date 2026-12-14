from __future__ import annotations

from typing import Any, Optional
import win32con
import win32gui


OFFICE_CLASS_MAP: dict[str, str] = {
    "XLMAIN": "excel",
    "OpusApp": "word",
    "PPTFrameClass": "ppt",
}

_last_active_hwnd: Optional[int] = None
_last_active_app: Optional[str] = None


def _safe_window_info(hwnd: int) -> Optional[dict[str, Any]]:
    if not hwnd or not win32gui.IsWindow(hwnd):
        return None
    try:
        if not win32gui.IsWindowVisible(hwnd):
            return None
        cls = win32gui.GetClassName(hwnd)
        app = OFFICE_CLASS_MAP.get(cls)
        if not app:
            return None
        title = win32gui.GetWindowText(hwnd) or ""
        left, top, right, bottom = win32gui.GetWindowRect(hwnd)
        minimized = bool(win32gui.IsIconic(hwnd))
        maximized = bool(win32gui.IsZoomed(hwnd))
        return {
            "app": app,
            "hwnd": int(hwnd),
            "title": title,
            "rect": {
                "left": int(left),
                "top": int(top),
                "right": int(right),
                "bottom": int(bottom),
                "width": int(right - left),
                "height": int(bottom - top),
            },
            "minimized": minimized,
            "maximized": maximized,
        }
    except Exception:
        return None


def _enum_office_windows() -> list[dict[str, Any]]:
    found: list[dict[str, Any]] = []

    def callback(hwnd: int, _extra: Any) -> bool:
        info = _safe_window_info(hwnd)
        if info is not None:
            found.append(info)
        return True

    try:
        win32gui.EnumWindows(callback, None)
    except Exception:
        pass
    return found


def _resolve_root_office_window(hwnd: int) -> Optional[dict[str, Any]]:
    if not hwnd or not win32gui.IsWindow(hwnd):
        return None
    try:
        root = win32gui.GetAncestor(hwnd, win32con.GA_ROOT)
        info = _safe_window_info(root)
        if info:
            return info
        return _safe_window_info(hwnd)
    except Exception:
        return None


def get_active_office_state() -> dict[str, Any]:
    """Detect active/recent Office window and list all open Office windows."""
    global _last_active_hwnd, _last_active_app

    windows = _enum_office_windows()
    open_apps: list[str] = []
    for w in windows:
        if w["app"] not in open_apps:
            open_apps.append(w["app"])

    fg_hwnd = 0
    try:
        fg_hwnd = win32gui.GetForegroundWindow()
    except Exception:
        fg_hwnd = 0

    fg_info = _resolve_root_office_window(fg_hwnd)
    if fg_info:
        _last_active_hwnd = fg_info["hwnd"]
        _last_active_app = fg_info["app"]
        return {
            "activeWindow": fg_info,
            "openApps": open_apps,
            "windows": windows,
        }

    # Foreground is probably our workbench or another app; fall back to remembered Office window.
    if _last_active_hwnd:
        remembered = _safe_window_info(_last_active_hwnd)
        if remembered:
            return {
                "activeWindow": remembered,
                "openApps": open_apps,
                "windows": windows,
            }

    # Otherwise pick the top-most visible non-minimized Office window in z-order.
    for w in windows:
        if not w["minimized"]:
            _last_active_hwnd = w["hwnd"]
            _last_active_app = w["app"]
            return {
                "activeWindow": w,
                "openApps": open_apps,
                "windows": windows,
            }

    if windows:
        _last_active_hwnd = windows[0]["hwnd"]
        _last_active_app = windows[0]["app"]
        return {
            "activeWindow": windows[0],
            "openApps": open_apps,
            "windows": windows,
        }

    _last_active_hwnd = None
    _last_active_app = None
    return {
        "activeWindow": None,
        "openApps": [],
        "windows": [],
    }
