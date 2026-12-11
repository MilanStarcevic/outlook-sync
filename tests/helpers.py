from __future__ import annotations

from datetime import datetime, timedelta, timezone

from outlook_sync.model import Event, Response, ShowAs

NOW = datetime(2026, 12, 14, 8, 0, tzinfo=timezone.utc)
SUBJ = "Busy (other calendar)"
TAG = "[outlook-sync]"
SENT = f"{SUBJ} {TAG}"


def at(hour: float, day: int = 0) -> datetime:
    return NOW + timedelta(days=day, hours=hour)


_n = 0


def ev(h1, h2, subject="Secret client workshop", day=0, **kw) -> Event:
    global _n
    _n += 1
    kw.setdefault("show_as", ShowAs.BUSY)
    return Event(item_id=kw.pop("item_id", f"ev-{_n}"), subject=subject,
                 start=at(h1, day), end=at(h2, day), **kw)


def blocker(h1, h2, day=0, **kw) -> Event:
    return ev(h1, h2, subject=SUBJ, day=day, is_organizer=True, response=Response.ORGANIZER, **kw)
