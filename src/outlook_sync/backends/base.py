"""Backend interface: the extension point.

A backend reads raw calendar events and sends/cancels blocker meetings.
Register built-ins in `BUILTIN`, or point `backend` in the config at any
"package.module:ClassName" whose class has a `from_config(cfg)` classmethod.
A future `owa_ui` (UI-driving Playwright) backend plugs in here.
"""

from __future__ import annotations

import importlib
from datetime import datetime
from typing import TYPE_CHECKING, Protocol, runtime_checkable

from outlook_sync.model import Event, Slot

if TYPE_CHECKING:
    from outlook_sync.config import Config


class BackendError(RuntimeError):
    pass


class SessionExpired(BackendError):
    """Sign-in is needed (run `outlook-sync login`). Nothing was sent."""


@runtime_checkable
class CalendarBackend(Protocol):
    def list_events(self, start: datetime, end: datetime) -> list[Event]:
        """All calendar items overlapping [start, end), recurring ones expanded."""

    def send_blocker(self, slot: Slot, to: list[str], subject: str) -> None:
        """Create a meeting with ONLY: subject, slot times, private, busy,
        no body/location/online meeting, no reminder, no response requested."""

    def cancel_blocker(self, blocker_id: str) -> None:
        """Cancel (send cancellation for) a blocker this mailbox organised."""

    def close(self) -> None:
        ...


BUILTIN = {
    "owa_json": "outlook_sync.backends.owa_json:OwaJsonBackend",
    "fake": "outlook_sync.backends.fake:FakeBackend",
}


def load_backend(cfg: "Config") -> CalendarBackend:
    target = BUILTIN.get(cfg.backend, cfg.backend)
    if ":" not in target:
        raise BackendError(
            f"unknown backend {cfg.backend!r}; use one of {sorted(BUILTIN)} or 'module:Class'"
        )
    mod_name, cls_name = target.split(":", 1)
    cls = getattr(importlib.import_module(mod_name), cls_name)
    return cls.from_config(cfg)
