"""Safe Pay-Per-Event billing helper with automatic spend-cap halting."""

from __future__ import annotations

from typing import Any


async def charge_and_check_limit(actor_cls: Any, event_name: str, count: int = 1) -> bool:
    if actor_cls is None or not hasattr(actor_cls, "charge"):
        return False
    try:
        res = await actor_cls.charge(event_name, count=count)
        return bool(getattr(res, "event_charge_limit_reached", False))
    except Exception:
        return False
