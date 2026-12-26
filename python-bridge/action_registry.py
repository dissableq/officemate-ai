from __future__ import annotations

from dataclasses import dataclass
from typing import Any, Callable, Optional

DescribeFn = Callable[[dict[str, Any], str], tuple[str, str]]
HandlerFn = Callable[[str, dict[str, Any]], tuple[str, list[dict[str, Any]]]]


@dataclass(frozen=True)
class ActionSpec:
    name: str
    domain: str
    risk: str
    summary: str
    handler: HandlerFn
    describe: Optional[DescribeFn] = None


_REGISTRY: dict[str, ActionSpec] = {}


def register_action(
    name: str,
    domain: str,
    *,
    risk: str = "low",
    summary: str = "",
    describe: Optional[DescribeFn] = None,
    aliases: tuple[str, ...] = (),
) -> Callable[[HandlerFn], HandlerFn]:
    def decorator(fn: HandlerFn) -> HandlerFn:
        spec = ActionSpec(
            name=name,
            domain=domain,
            risk=risk,
            summary=summary or name,
            handler=fn,
            describe=describe,
        )
        _REGISTRY[name] = spec
        for alias in aliases:
            _REGISTRY[alias] = ActionSpec(
                name=alias,
                domain=domain,
                risk=risk,
                summary=summary or alias,
                handler=fn,
                describe=describe,
            )
        return fn

    return decorator


def get_action(name: str) -> Optional[ActionSpec]:
    return _REGISTRY.get(str(name or "").strip())


def is_supported_action(name: str) -> bool:
    return get_action(name) is not None


def _default_range_label(params: dict[str, Any]) -> str:
    return str(
        params.get("range")
        or params.get("dataRange")
        or params.get("scope")
        or (f"第 {params['slideIndex']} 页" if params.get("slideIndex") else "")
        or (f"第 {params['paragraphIndex']} 段" if params.get("paragraphIndex") else "")
        or "当前文档"
    )


def describe_action(action: dict[str, Any]) -> dict[str, Any]:
    atype = str(action.get("type", "")).strip()
    params = action.get("params") or {}
    title = str(action.get("title") or "").strip()
    range_label = _default_range_label(params)

    spec = get_action(atype)
    if spec is None:
        return {
            "id": action.get("id"),
            "type": atype,
            "title": title or f"不支持的操作：{atype}",
            "target": range_label,
            "risk": "high",
            "supported": False,
        }

    risk = spec.risk
    detail = title or spec.summary.replace("{range}", range_label)
    if spec.describe is not None:
        try:
            computed_detail, computed_risk = spec.describe(params, range_label)
            if not title:
                detail = computed_detail
            risk = computed_risk or risk
        except Exception:
            pass

    return {
        "id": action.get("id"),
        "type": atype,
        "title": detail,
        "target": range_label,
        "risk": risk,
        "supported": True,
    }


def get_action_catalog() -> list[dict[str, str]]:
    return [
        {
            "type": spec.name,
            "domain": spec.domain,
            "risk": spec.risk,
            "summary": spec.summary,
        }
        for spec in sorted(_REGISTRY.values(), key=lambda s: (s.domain, s.name))
    ]
