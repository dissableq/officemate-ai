from __future__ import annotations

import datetime
from decimal import Decimal
import re
from typing import Any, Optional

try:
    import pywintypes  # type: ignore
    COM_ERROR_TYPES: tuple[type[BaseException], ...] = (pywintypes.com_error,)
except ImportError:  # pragma: no cover - non-Windows offline tests
    pywintypes = None  # type: ignore
    COM_ERROR_TYPES = ()

MAX_CONTEXT_ROWS = 200
MAX_CONTEXT_COLS = 30
MAX_SNAPSHOT_CELLS = 5000
MAX_STYLE_SNAPSHOT_CELLS = 1500

XL_COLOR_INDEX_NONE = -4142
XL_ASCENDING = 1
XL_DESCENDING = 2
XL_YES = 1
XL_NO = 2
XL_TOP_TO_BOTTOM = 1
XL_LEFT = -4131
XL_CENTER = -4108
XL_RIGHT = -4152
XL_TOP = -4160
XL_BOTTOM = -4107
XL_PORTRAIT = 1
XL_LANDSCAPE = 2
XL_CONTINUOUS = 1
XL_DOUBLE = -4119
XL_THIN = 2
XL_MEDIUM = -4138
XL_PART = 2
CM_TO_PT = 28.3465
XL_SHIFT_UP = -4162
XL_SHIFT_TO_LEFT = -4159
XL_SHIFT_DOWN = -4121
XL_SHIFT_TO_RIGHT = -4161

EXCEL_CVERR_MAP: dict[int, str] = {
    -2146826281: "#DIV/0!",
    -2146826246: "#N/A",
    -2146826259: "#NAME?",
    -2146826288: "#NULL!",
    -2146826252: "#NUM!",
    -2146826265: "#REF!",
    -2146826273: "#VALUE!",
}

EXCEL_ERROR_CODES: set[str] = set(EXCEL_CVERR_MAP.values())

CHART_TYPE_MAP: dict[str, int] = {
    "column": 51,  # xlColumnClustered
    "bar": 57,     # xlBarClustered
    "line": 4,     # xlLine
    "pie": 5,      # xlPie
    "area": 1,     # xlArea
}

NAMED_COLORS: dict[str, str] = {
    "red": "#FEE2E2",
    "lightred": "#FEE2E2",
    "green": "#DCFCE7",
    "lightgreen": "#DCFCE7",
    "yellow": "#FEF3C7",
    "lightyellow": "#FEF3C7",
    "blue": "#DBEAFE",
    "lightblue": "#DBEAFE",
    "orange": "#FFEDD5",
    "gray": "#F3F4F6",
    "grey": "#F3F4F6",
    "white": "#FFFFFF",
    "black": "#111827",
}

INVALID_SHEET_CHARS_RE = re.compile(r"[\\/?*\[\]:]")


class OfficeBridgeError(Exception):
    """Structured error surfaced clearly to the desktop workbench UI."""


def _is_busy_com_error(err: BaseException) -> bool:
    hr = getattr(err, "hresult", None)
    if hr is None and getattr(err, "args", None):
        hr = err.args[0]
    return hr in (-2147418111, -2146777998)


def wrap_com_error(err: Exception, app_name: str = "Excel") -> OfficeBridgeError:
    if isinstance(err, OfficeBridgeError):
        return err
    if COM_ERROR_TYPES and isinstance(err, COM_ERROR_TYPES):
        if _is_busy_com_error(err):
            return OfficeBridgeError(
                f"{app_name} 当前处于单元格编辑或弹窗阻塞状态，请先按 Enter 或 Esc 退出编辑后再试。"
            )
        return OfficeBridgeError(f"{app_name} COM 调用失败: {err}")
    return OfficeBridgeError(f"{app_name} 操作失败: {err}")


def sanitize_sheet_name(raw_name: str, fallback: str = "Sheet") -> str:
    cleaned = INVALID_SHEET_CHARS_RE.sub("_", str(raw_name or "")).strip().strip("'")
    if not cleaned:
        cleaned = fallback
    return cleaned[:31]


def hex_to_bgr_int(color: str) -> int:
    text = (color or "").strip().lower()
    if text in NAMED_COLORS:
        text = NAMED_COLORS[text].lower()
    if text.startswith("#"):
        text = text[1:]
    if len(text) == 3:
        text = "".join(ch * 2 for ch in text)
    if not re.fullmatch(r"[0-9a-f]{6}", text):
        raise OfficeBridgeError(f"不支持的颜色格式: {color}，请使用 #RRGGBB 格式。")
    r = int(text[0:2], 16)
    g = int(text[2:4], 16)
    b = int(text[4:6], 16)
    return (b << 16) + (g << 8) + r


def normalize_cell_value(val: Any) -> Any:
    if val is None:
        return None
    if isinstance(val, bool):
        return val
    if isinstance(val, (int, float)):
        return val
    if isinstance(val, Decimal):
        return float(val)
    if isinstance(val, (datetime.datetime, datetime.date)):
        if isinstance(val, datetime.datetime):
            if val.hour == 0 and val.minute == 0 and val.second == 0:
                return val.strftime("%Y-%m-%d")
            return val.strftime("%Y-%m-%d %H:%M:%S")
        return val.strftime("%Y-%m-%d")
    if isinstance(val, str):
        return val
    return str(val)


def normalize_matrix(raw: Any, rows: int, cols: int) -> list[list[Any]]:
    if rows <= 0 or cols <= 0:
        return []
    if rows == 1 and cols == 1 and not isinstance(raw, (tuple, list)):
        return [[normalize_cell_value(raw)]]
    if not isinstance(raw, (tuple, list)):
        return [[normalize_cell_value(raw)]]
    matrix: list[list[Any]] = []
    for row in raw:
        if isinstance(row, (tuple, list)):
            matrix.append([normalize_cell_value(cell) for cell in row])
        else:
            matrix.append([normalize_cell_value(row)])
    return matrix


def col_index_to_letter(col_idx: int) -> str:
    result = ""
    n = int(col_idx)
    while n > 0:
        n, rem = divmod(n - 1, 26)
        result = chr(65 + rem) + result
    return result


def build_address(start_row: int, start_col: int, rows: int, cols: int) -> str:
    end_row = start_row + max(rows, 1) - 1
    end_col = start_col + max(cols, 1) - 1
    c1 = col_index_to_letter(start_col)
    c2 = col_index_to_letter(end_col)
    if start_row == end_row and start_col == end_col:
        return f"{c1}{start_row}"
    return f"{c1}{start_row}:{c2}{end_row}"


def _parse_number(val: Any) -> Optional[float]:
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        return float(val)
    if isinstance(val, str):
        cleaned = val.strip().replace(",", "").replace("¥", "").replace("$", "").replace("%", "")
        if not cleaned:
            return None
        try:
            num = float(cleaned)
            if "%" in val:
                return num / 100.0
            return num
        except ValueError:
            return None
    return None


def _matches_condition(
    val: Any,
    operator: str,
    threshold: Any,
    avg: Optional[float],
    counts: dict[str, int],
) -> bool:
    op = (operator or "").lower().strip()
    if op == "empty":
        return val is None or (isinstance(val, str) and val.strip() == "")
    if op == "duplicate":
        if val is None or (isinstance(val, str) and val.strip() == ""):
            return False
        return counts.get(str(val), 0) > 1
    if op in ("above_avg", "below_avg"):
        num = _parse_number(val)
        if num is None or avg is None:
            return False
        return num > avg if op == "above_avg" else num < avg
    if op == "contains":
        if val is None or threshold is None:
            return False
        return str(threshold).lower() in str(val).lower()

    num_val = _parse_number(val)
    num_th = _parse_number(threshold)
    if op in ("gt", "lt", "gte", "lte"):
        if num_val is None or num_th is None:
            return False
        if op == "gt":
            return num_val > num_th
        if op == "lt":
            return num_val < num_th
        if op == "gte":
            return num_val >= num_th
        if op == "lte":
            return num_val <= num_th
    if op in ("eq", "neq"):
        if num_val is not None and num_th is not None:
            res = abs(num_val - num_th) < 1e-9
        else:
            res = str(val or "").strip() == str(threshold or "").strip()
        return res if op == "eq" else not res
    return False
