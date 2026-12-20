from __future__ import annotations

import ctypes
from ctypes import wintypes
from typing import Any, Optional
import pywintypes
import win32con
import win32gui


OFFICE_CLASS_MAP: dict[str, str] = {
    "XLMAIN": "excel",
    "OpusApp": "word",
    "PPTFrameClass": "ppt",
}

DWMWA_EXTENDED_FRAME_BOUNDS = 9
_USER32 = ctypes.windll.user32


class _RECT(ctypes.Structure):
    _fields_ = [
        ("left", ctypes.c_long),
        ("top", ctypes.c_long),
        ("right", ctypes.c_long),
        ("bottom", ctypes.c_long),
    ]


def _enable_dpi_awareness() -> bool:
    """Enable Per-Monitor V2 DPI awareness so DWM bounds match Electron physical coordinates."""
    try:
        fn = getattr(_USER32, "SetProcessDpiAwarenessContext", None)
        if fn and fn(ctypes.c_void_p(-4)):
            return True
    except Exception:
        pass
    try:
        shcore = ctypes.windll.shcore
        if shcore.SetProcessDpiAwareness(2) == 0:
            return True
    except Exception:
        pass
    try:
        if _USER32.SetProcessDPIAware():
            return True
    except Exception:
        pass
    return False


_DPI_AWARE = _enable_dpi_awareness()

_last_active_hwnd: Optional[int] = None
_last_active_app: Optional[str] = None
_last_hwnd_by_app: dict[str, int] = {}
_known_hwnds: set[int] = set()


def _get_visible_window_rect(hwnd: int) -> tuple[int, int, int, int]:
    """Return DWM visible frame bounds (without ~7px invisible Windows 10/11 drop-shadow border)."""
    try:
        dwmapi = ctypes.windll.dwmapi
        rect = _RECT()
        res = dwmapi.DwmGetWindowAttribute(
            wintypes.HWND(hwnd),
            wintypes.DWORD(DWMWA_EXTENDED_FRAME_BOUNDS),
            ctypes.byref(rect),
            wintypes.DWORD(ctypes.sizeof(rect)),
        )
        if res == 0 and rect.right > rect.left and rect.bottom > rect.top:
            return int(rect.left), int(rect.top), int(rect.right), int(rect.bottom)
    except Exception:
        pass
    left, top, right, bottom = win32gui.GetWindowRect(hwnd)
    return int(left), int(top), int(right), int(bottom)


def _is_zoomed(hwnd: int) -> bool:
    try:
        return bool(_USER32.IsZoomed(hwnd))
    except Exception:
        return False


def _safe_window_info(hwnd: int) -> Optional[dict[str, Any]]:
    if not hwnd:
        return None
    try:
        if not win32gui.IsWindow(hwnd) or not win32gui.IsWindowVisible(hwnd):
            return None
        cls = win32gui.GetClassName(hwnd)
        app = OFFICE_CLASS_MAP.get(cls)
        if not app:
            return None
        title = win32gui.GetWindowText(hwnd) or ""
        left, top, right, bottom = _get_visible_window_rect(hwnd)
        minimized = bool(win32gui.IsIconic(hwnd))
        maximized = _is_zoomed(hwnd)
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
            "dpiAware": bool(_DPI_AWARE),
        }
    except pywintypes.error:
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
    except pywintypes.error:
        pass
    return found


def _resolve_root_office_window(hwnd: int) -> Optional[dict[str, Any]]:
    if not hwnd:
        return None
    try:
        if not win32gui.IsWindow(hwnd):
            return None
        root = win32gui.GetAncestor(hwnd, win32con.GA_ROOT)
        info = _safe_window_info(root)
        if info:
            return info
        return _safe_window_info(hwnd)
    except pywintypes.error:
        return None


def arrange_office_window(
    hwnd: int, left: int, top: int, width: int, height: int
) -> dict[str, Any]:
    """Move & resize an Office window so its DWM visible frame lands flush on the requested rectangle."""
    if not hwnd or not win32gui.IsWindow(hwnd):
        return {"ok": False, "error": "目标 Office 窗口已关闭或无效。"}
    try:
        cls = win32gui.GetClassName(hwnd)
        if cls not in OFFICE_CLASS_MAP:
            return {"ok": False, "error": "目标窗口不是受支持的 Office 应用。"}

        if win32gui.IsIconic(hwnd) or _is_zoomed(hwnd):
            win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)

        wl, wt, wr, wb = win32gui.GetWindowRect(hwnd)
        vl, vt, vr, vb = _get_visible_window_rect(hwnd)
        pad_left = max(0, vl - wl)
        pad_top = max(0, vt - wt)
        pad_right = max(0, wr - vr)
        pad_bottom = max(0, wb - vb)

        win32gui.SetWindowPos(
            hwnd,
            0,
            int(left - pad_left),
            int(top - pad_top),
            int(max(240, width) + pad_left + pad_right),
            int(max(240, height) + pad_top + pad_bottom),
            win32con.SWP_NOZORDER | win32con.SWP_NOACTIVATE,
        )
        return {"ok": True, "window": _safe_window_info(hwnd)}
    except pywintypes.error as err:
        return {"ok": False, "error": f"调整 Office 窗口位置失败：{err}"}


def get_active_office_state() -> dict[str, Any]:
    """Detect active/recent/newly-opened Office window and list all open Office windows."""
    global _last_active_hwnd, _last_active_app, _known_hwnds

    windows = _enum_office_windows()
    open_apps: list[str] = []
    window_by_app: dict[str, dict[str, Any]] = {}
    current_hwnds: set[int] = set()

    for w in windows:
        hwnd = int(w["hwnd"])
        app = str(w["app"])
        current_hwnds.add(hwnd)
        if app not in open_apps:
            open_apps.append(app)
            window_by_app[app] = w

    # Track per-app latest active hwnd when remembered
    for app_name, rem_hwnd in list(_last_hwnd_by_app.items()):
        rem_info = _safe_window_info(rem_hwnd)
        if rem_info and rem_info["app"] == app_name and not rem_info["minimized"]:
            window_by_app[app_name] = rem_info
        elif app_name not in window_by_app:
            _last_hwnd_by_app.pop(app_name, None)

    # Auto-attach only when a genuinely new Office window appears (ignore background title changes like autosave)
    changed_windows = [
        w
        for w in windows
        if not w["minimized"] and int(w["hwnd"]) not in _known_hwnds
    ]
    _known_hwnds = current_hwnds

    fg_hwnd = 0
    try:
        fg_hwnd = win32gui.GetForegroundWindow()
    except pywintypes.error:
        fg_hwnd = 0

    fg_info = _resolve_root_office_window(fg_hwnd)
    if fg_info:
        _last_active_hwnd = int(fg_info["hwnd"])
        _last_active_app = str(fg_info["app"])
        _last_hwnd_by_app[_last_active_app] = _last_active_hwnd
        window_by_app[_last_active_app] = fg_info
        return {
            "activeWindow": fg_info,
            "openApps": open_apps,
            "windows": windows,
            "windowByApp": window_by_app,
        }

    # If user just launched/opened a new Office document while workbench remained focused/topmost
    if changed_windows:
        chosen_new = changed_windows[0]
        _last_active_hwnd = int(chosen_new["hwnd"])
        _last_active_app = str(chosen_new["app"])
        _last_hwnd_by_app[_last_active_app] = _last_active_hwnd
        window_by_app[_last_active_app] = chosen_new
        return {
            "activeWindow": chosen_new,
            "openApps": open_apps,
            "windows": windows,
            "windowByApp": window_by_app,
        }

    # Foreground is our workbench or another app; fall back to remembered Office window.
    if _last_active_hwnd:
        remembered = _safe_window_info(_last_active_hwnd)
        if remembered:
            _last_hwnd_by_app[str(remembered["app"])] = int(remembered["hwnd"])
            return {
                "activeWindow": remembered,
                "openApps": open_apps,
                "windows": windows,
                "windowByApp": window_by_app,
            }

    # Otherwise pick the top-most visible non-minimized Office window in z-order.
    for w in windows:
        if not w["minimized"]:
            _last_active_hwnd = int(w["hwnd"])
            _last_active_app = str(w["app"])
            _last_hwnd_by_app[_last_active_app] = _last_active_hwnd
            return {
                "activeWindow": w,
                "openApps": open_apps,
                "windows": windows,
                "windowByApp": window_by_app,
            }

    if windows:
        _last_active_hwnd = int(windows[0]["hwnd"])
        _last_active_app = str(windows[0]["app"])
        _last_hwnd_by_app[_last_active_app] = _last_active_hwnd
        return {
            "activeWindow": windows[0],
            "openApps": open_apps,
            "windows": windows,
            "windowByApp": window_by_app,
        }

    _last_active_hwnd = None
    _last_active_app = None
    return {
        "activeWindow": None,
        "openApps": [],
        "windows": [],
        "windowByApp": {},
    }
