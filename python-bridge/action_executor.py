from __future__ import annotations

import time
from typing import Any

import actions  # noqa: F401 - register all domain actions on import
from action_registry import describe_action, get_action, get_action_catalog
from com_utils import COM_ERROR_TYPES, OfficeBridgeError, _is_busy_com_error
from excel_ops import execute_excel_action, restore_excel_snapshot
from ppt_ops import execute_ppt_action, invalidate_ppt_cache, restore_ppt_snapshot
from word_ops import execute_word_action, invalidate_word_cache, restore_word_snapshot


def _call_with_busy_retry(fn: Any, *args: Any, max_retries: int = 3, base_delay: float = 0.18) -> Any:
    """Retry transient Office COM 'call rejected by callee' busy errors with linear backoff."""
    for attempt in range(max_retries + 1):
        try:
            return fn(*args)
        except Exception as err:
            if COM_ERROR_TYPES and isinstance(err, COM_ERROR_TYPES):
                if attempt < max_retries and _is_busy_com_error(err):
                    time.sleep(base_delay * (attempt + 1))
                    continue
                raise
            if isinstance(err, OfficeBridgeError):
                cause = err.__cause__
                if attempt < max_retries and cause is not None and _is_busy_com_error(cause):
                    time.sleep(base_delay * (attempt + 1))
                    continue
                raise
            raise


MAX_UNDO_BATCHES = 10
_undo_stack: list[dict[str, Any]] = []


def get_undo_count() -> int:
    return len(_undo_stack)


def clear_undo_stack() -> None:
    _undo_stack.clear()


def _describe_single_action(action: dict[str, Any]) -> dict[str, Any]:
    return describe_action(action)


def preview_actions(actions_list: list[dict[str, Any]]) -> dict[str, Any]:
    items = [describe_action(a) for a in actions_list]
    return {
        "ok": True,
        "count": len(items),
        "items": items,
        "undoAvailable": len(_undo_stack),
    }


def list_action_catalog() -> dict[str, Any]:
    catalog = get_action_catalog()
    return {"ok": True, "count": len(catalog), "actions": catalog}


def execute_actions(actions_list: list[dict[str, Any]]) -> dict[str, Any]:
    if not actions_list:
        return {"ok": False, "error": "没有可执行的操作。", "results": [], "undoAvailable": len(_undo_stack)}

    batch_snapshots: list[tuple[str, dict[str, Any]]] = []
    results: list[dict[str, Any]] = []
    all_ok = True

    for idx, action in enumerate(actions_list):
        atype = str(action.get("type", "")).strip()
        params = action.get("params") or {}
        action_id = action.get("id") or f"act_{idx}"
        try:
            spec = get_action(atype)
            if spec is None:
                raise OfficeBridgeError(f"不支持的操作类型: {atype}")

            if spec.domain == "excel":
                msg, snaps = _call_with_busy_retry(execute_excel_action, atype, params)
            elif spec.domain == "word":
                msg, snaps = _call_with_busy_retry(execute_word_action, atype, params)
                invalidate_word_cache()
            elif spec.domain == "ppt":
                msg, snaps = _call_with_busy_retry(execute_ppt_action, atype, params)
                invalidate_ppt_cache()
            else:
                raise OfficeBridgeError(f"不支持的操作域: {spec.domain}")

            for s in snaps:
                batch_snapshots.append((spec.domain, s))
            results.append({"id": action_id, "type": atype, "ok": True, "message": msg})
        except Exception as err:
            all_ok = False
            results.append({"id": action_id, "type": atype, "ok": False, "error": str(err)})

    if batch_snapshots:
        _undo_stack.append({"snapshots": batch_snapshots})
        if len(_undo_stack) > MAX_UNDO_BATCHES:
            _undo_stack.pop(0)

    return {
        "ok": all_ok,
        "results": results,
        "undoAvailable": len(_undo_stack),
    }


def undo_last_batch() -> dict[str, Any]:
    if not _undo_stack:
        return {
            "ok": False,
            "error": "当前没有可撤销的变更记录。",
            "undoAvailable": 0,
        }

    batch = _undo_stack.pop()
    snapshots: list[tuple[str, dict[str, Any]]] = batch.get("snapshots") or []
    messages: list[str] = []
    errors: list[str] = []

    for domain, snap in reversed(snapshots):
        try:
            if domain == "excel":
                messages.append(restore_excel_snapshot(snap))
            elif domain == "word":
                messages.append(restore_word_snapshot(snap))
                invalidate_word_cache()
            elif domain == "ppt":
                messages.append(restore_ppt_snapshot(snap))
                invalidate_ppt_cache()
        except Exception as err:
            errors.append(str(err))

    return {
        "ok": len(errors) == 0,
        "messages": messages,
        "errors": errors,
        "undoAvailable": len(_undo_stack),
    }
