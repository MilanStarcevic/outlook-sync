"""In-memory backend for tests and demos.

Simulates the source mailbox: sent blockers appear as organiser items with the
blocker subject, cancelled ones disappear. Optional config key `fake_events_file`
loads events from JSON: [{"subject","start","end", "show_as"?, ...}].
"""

from __future__ import annotations

import itertools
import json
from datetime import datetime
from pathlib import Path

from outlook_sync.model import Event, Response, ShowAs, Slot


class FakeBackend:
    def __init__(self, events: list[Event] | None = None):
        self.events: list[Event] = list(events or [])
        self.sent: list[tuple[Slot, tuple[str, ...], str]] = []
        self.cancelled: list[str] = []
        self._ids = itertools.count(1)

    @classmethod
    def from_config(cls, cfg) -> "FakeBackend":
        path = cfg.extra.get("fake_events_file")
        events: list[Event] = []
        if path:
            for i, raw in enumerate(json.loads(Path(path).expanduser().read_text())):
                events.append(
                    Event(
                        item_id=raw.get("id", f"file-{i}"),
                        subject=raw.get("subject", ""),
                        start=datetime.fromisoformat(raw["start"]),
                        end=datetime.fromisoformat(raw["end"]),
                        is_all_day=raw.get("is_all_day", False),
                        show_as=ShowAs(raw.get("show_as", "Busy")),
                        is_cancelled=raw.get("is_cancelled", False),
                        is_organizer=raw.get("is_organizer", False),
                        response=Response(raw.get("response", "Unknown")),
                    )
                )
        return cls(events)

    def list_events(self, start: datetime, end: datetime) -> list[Event]:
        return [e for e in self.events if e.start < end and e.end > start]

    def send_blocker(self, slot: Slot, to: list[str], subject: str) -> None:
        self.sent.append((slot, tuple(to), subject))
        self.events.append(
            Event(
                item_id=f"blk-{next(self._ids)}",
                subject=subject,
                start=slot.start,
                end=slot.end,
                is_organizer=True,
                response=Response.ORGANIZER,
            )
        )

    def cancel_blocker(self, blocker_id: str) -> None:
        self.cancelled.append(blocker_id)
        self.events = [e for e in self.events if e.item_id != blocker_id]

    def close(self) -> None:
        pass
