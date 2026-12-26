from __future__ import annotations

import argparse
from http.server import BaseHTTPRequestHandler, HTTPServer
import json
from typing import Any, Optional
from urllib.parse import parse_qs, urlparse

try:
    import pythoncom  # type: ignore
except ImportError:  # pragma: no cover - non-Windows offline tests
    pythoncom = None  # type: ignore

from action_executor import (
    execute_actions,
    get_undo_count,
    list_action_catalog,
    preview_actions,
    undo_last_batch,
)
from com_utils import OfficeBridgeError
from excel_ops import get_excel_context, open_demo_excel_workbook, set_preferred_excel_hwnd
from ppt_ops import get_ppt_context, set_preferred_ppt_hwnd
from word_ops import get_word_context, set_preferred_word_hwnd

try:
    from com_attach import attach_excel_by_hwnd, attach_ppt_by_hwnd, attach_word_by_hwnd
    from office_detector import arrange_office_window, get_active_office_state
except ImportError:  # pragma: no cover - non-Windows offline tests
    def attach_excel_by_hwnd(_hwnd: Optional[int] = None) -> Any:
        return None

    def attach_word_by_hwnd(_hwnd: Optional[int] = None) -> Any:
        return None

    def attach_ppt_by_hwnd(_hwnd: Optional[int] = None) -> Any:
        return None

    def arrange_office_window(_hwnd: int, _left: int, _top: int, _width: int, _height: int) -> dict[str, Any]:
        return {"ok": False, "error": "Window arrangement is only supported on Windows."}

    def get_active_office_state() -> dict[str, Any]:
        return {"activeWindow": None, "openApps": [], "windows": [], "windowByApp": {}}


def _read_context(target_app: str, target_hwnd: Optional[int] = None, force_full: bool = False) -> dict[str, Any]:
    win_state = get_active_office_state()
    open_apps: list[str] = win_state.get("openApps") or []
    active_win = win_state.get("activeWindow")
    window_by_app: dict[str, dict[str, Any]] = win_state.get("windowByApp") or {}
    raw_windows: list[dict[str, Any]] = win_state.get("windows") or []
    windows_summary = [
        {
            "hwnd": int(w["hwnd"]),
            "app": w["app"],
            "title": str(w.get("title") or ""),
            "minimized": bool(w.get("minimized", False)),
        }
        for w in raw_windows
    ]

    locked_hwnd: Optional[int] = None
    chosen = target_app
    chosen_win_override: Optional[dict[str, Any]] = None

    if target_hwnd is not None:
        for w in raw_windows:
            if int(w["hwnd"]) == target_hwnd:
                chosen = str(w["app"])
                active_win = w
                chosen_win_override = w
                locked_hwnd = target_hwnd
                break

    if chosen == "auto":
        if active_win and active_win.get("app"):
            chosen = str(active_win["app"])
        elif open_apps:
            chosen = open_apps[0]
        else:
            xl = attach_excel_by_hwnd()
            if xl is not None and getattr(xl, "ActiveWorkbook", None) is not None:
                chosen = "excel"
            else:
                wd = attach_word_by_hwnd()
                if wd is not None and int(wd.Documents.Count) > 0:
                    chosen = "word"
                else:
                    pp = attach_ppt_by_hwnd()
                    if pp is not None and int(pp.Presentations.Count) > 0:
                        chosen = "ppt"
                    else:
                        chosen = "none"

    context: dict[str, Any] = {
        "app": chosen,
        "connected": False,
        "openApps": open_apps,
        "windows": windows_summary,
        "lockedHwnd": locked_hwnd,
        "activeWindow": active_win,
        "undoAvailable": get_undo_count(),
    }

    if chosen == "none":
        context["reason"] = "暂未检测到打开的 Excel、Word 或 PowerPoint 窗口。"
        return context

    chosen_win = chosen_win_override or window_by_app.get(chosen)
    chosen_hwnd = int(chosen_win["hwnd"]) if chosen_win and chosen_win.get("hwnd") else None

    try:
        if chosen == "excel":
            set_preferred_excel_hwnd(chosen_hwnd)
            ctx = get_excel_context(force_full=force_full)
        elif chosen == "word":
            set_preferred_word_hwnd(chosen_hwnd)
            ctx = get_word_context(force_full=force_full)
        elif chosen == "ppt":
            set_preferred_ppt_hwnd(chosen_hwnd)
            ctx = get_ppt_context(force_full=force_full)
        else:
            ctx = {"app": chosen, "connected": False, "reason": f"未知应用: {chosen}"}
        context.update(ctx)
    except OfficeBridgeError as err:
        context["connected"] = False
        context["reason"] = str(err)
    except Exception as err:
        context["connected"] = False
        context["reason"] = f"读取上下文出错: {err}"

    context["openApps"] = open_apps
    context["windows"] = windows_summary
    context["lockedHwnd"] = locked_hwnd
    context["activeWindow"] = active_win
    context["undoAvailable"] = get_undo_count()
    return context


class BridgeHTTPServer(HTTPServer):
    allow_reuse_address = True

    def __init__(self, server_address: tuple[str, int], handler_cls: type[BaseHTTPRequestHandler], token: str):
        self.auth_token = token
        super().__init__(server_address, handler_cls)


class BridgeHandler(BaseHTTPRequestHandler):
    server: BridgeHTTPServer

    def log_message(self, format: str, *args: Any) -> None:
        return

    def _send_json(self, status: int, payload: Any) -> None:
        raw = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        try:
            self.send_response(status)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.send_header("Content-Length", str(len(raw)))
            self.end_headers()
            self.wfile.write(raw)
        except (BrokenPipeError, ConnectionResetError, ConnectionAbortedError):
            return

    def _authorized(self) -> bool:
        expected = self.server.auth_token
        if not expected:
            return True
        provided = self.headers.get("X-Bridge-Token", "")
        if provided != expected:
            self._send_json(401, {"ok": False, "error": "Unauthorized bridge token"})
            return False
        return True

    MAX_BODY_BYTES = 25 * 1024 * 1024

    def _read_json_body(self) -> dict[str, Any]:
        length = int(self.headers.get("Content-Length") or 0)
        if length <= 0:
            return {}
        if length > self.MAX_BODY_BYTES:
            raise ValueError(f"Request body too large ({length} bytes)")
        raw = self.rfile.read(length)
        return json.loads(raw.decode("utf-8"))

    def do_GET(self) -> None:
        parsed = urlparse(self.path)
        if parsed.path == "/health":
            self._send_json(200, {"ok": True, "service": "office-ai-bridge"})
            return

        if not self._authorized():
            return

        if parsed.path == "/api/actions/catalog":
            self._send_json(200, list_action_catalog())
            return

        if parsed.path == "/api/window":
            qs = parse_qs(parsed.query)
            hwnd_raw = (qs.get("hwnd") or [""])[0].strip()
            target_hwnd = int(hwnd_raw) if hwnd_raw.isdigit() else None
            state = get_active_office_state()
            if target_hwnd is not None:
                for w in state.get("windows") or []:
                    if int(w["hwnd"]) == target_hwnd:
                        state["activeWindow"] = w
                        break
            self._send_json(200, state)
            return

        if parsed.path == "/api/context":
            qs = parse_qs(parsed.query)
            app_param = (qs.get("app") or ["auto"])[0]
            hwnd_raw = (qs.get("hwnd") or [""])[0].strip()
            full_raw = (qs.get("full") or ["0"])[0].strip()
            target_hwnd = int(hwnd_raw) if hwnd_raw.isdigit() else None
            self._send_json(200, _read_context(app_param, target_hwnd, force_full=full_raw == "1"))
            return

        self._send_json(404, {"ok": False, "error": f"Not found: {parsed.path}"})

    def do_POST(self) -> None:
        if not self._authorized():
            return

        parsed = urlparse(self.path)
        try:
            body = self._read_json_body()
        except Exception as err:
            self._send_json(400, {"ok": False, "error": f"Invalid JSON body: {err}"})
            return

        try:
            if parsed.path == "/api/actions/preview":
                self._send_json(200, preview_actions(body.get("actions") or []))
                return

            if parsed.path == "/api/actions/execute":
                self._send_json(200, execute_actions(body.get("actions") or []))
                return

            if parsed.path == "/api/actions/undo":
                self._send_json(200, undo_last_batch())
                return

            if parsed.path == "/api/demo/open-excel":
                self._send_json(200, open_demo_excel_workbook())
                return

            if parsed.path == "/api/window/arrange":
                try:
                    hwnd = int(body["hwnd"])
                    left = int(body["left"])
                    top = int(body["top"])
                    width = int(body["width"])
                    height = int(body["height"])
                except (KeyError, TypeError, ValueError) as parse_err:
                    self._send_json(400, {"ok": False, "error": f"Invalid arrange params: {parse_err}"})
                    return
                self._send_json(200, arrange_office_window(hwnd, left, top, width, height))
                return

            self._send_json(404, {"ok": False, "error": f"Not found: {parsed.path}"})
        except OfficeBridgeError as err:
            self._send_json(200, {"ok": False, "error": str(err), "undoAvailable": get_undo_count()})
        except Exception as err:
            self._send_json(500, {"ok": False, "error": str(err), "undoAvailable": get_undo_count()})


def main() -> None:
    parser = argparse.ArgumentParser(description="Local Office COM bridge server")
    parser.add_argument("--port", type=int, default=0, help="Port to bind (0 for auto)")
    parser.add_argument("--token", type=str, default="", help="Shared auth token")
    args = parser.parse_args()

    if pythoncom is not None:
        pythoncom.CoInitialize()
    server: BridgeHTTPServer | None = None
    try:
        server = BridgeHTTPServer(("127.0.0.1", args.port), BridgeHandler, args.token)
        actual_port = int(server.server_address[1])
        print(json.dumps({"ready": True, "port": actual_port}), flush=True)
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        if server is not None:
            server.server_close()
        if pythoncom is not None:
            pythoncom.CoUninitialize()


if __name__ == "__main__":
    main()
