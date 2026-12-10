"""Data types.

`Event` is backend-internal and may hold sensitive data (subject). It must
never leave `sanitize.py`; everything downstream only sees `Slot` / `Blocker`,
which carry times (and an opaque backend id for blockers) and nothing else.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import datetime, timezone
from enum import Enum


class ShowAs(str, Enum):
    FREE = "Free"
    TENTATIVE = "Tentative"
    BUSY = "Busy"
    OOF = "OOF"
    WORKING_ELSEWHERE = "WorkingElsewhere"
    UNKNOWN = "Unknown"


class Response(str, Enum):
    ORGANIZER = "Organizer"
    ACCEPT = "Accept"
    TENTATIVE = "Tentative"
    DECLINE = "Decline"
    NO_RESPONSE = "NoResponseReceived"
    UNKNOWN = "Unknown"


def to_utc(dt: datetime) -> datetime:
    """Normalise to aware UTC with whole seconds (stable equality across runs)."""
    if dt.tzinfo is None:
        raise ValueError("naive datetime; backends must return aware datetimes")
    return dt.astimezone(timezone.utc).replace(microsecond=0)


@dataclass(frozen=True)
class Event:
    """A calendar item as read by a backend. Sensitive: do not log or forward."""

    item_id: str = field(repr=False)
    subject: str = field(repr=False)
    start: datetime
    end: datetime
    is_all_day: bool = False
    show_as: ShowAs = ShowAs.BUSY
    is_cancelled: bool = False
    is_organizer: bool = False
    response: Response = Response.UNKNOWN


@dataclass(frozen=True, order=True)
class Slot:
    """A busy time range. The only information ever shared."""

    start: datetime
    end: datetime

    def __post_init__(self) -> None:
        object.__setattr__(self, "start", to_utc(self.start))
        object.__setattr__(self, "end", to_utc(self.end))
        if self.end <= self.start:
            raise ValueError("slot end must be after start")

    def __str__(self) -> str:
        return f"{self.start:%Y-%m-%d %H:%M}–{self.end:%H:%M}Z" if self.start.date() == self.end.date() \
            else f"{self.start:%Y-%m-%d %H:%M}Z–{self.end:%Y-%m-%d %H:%M}Z"


@dataclass(frozen=True)
class Blocker:
    """A blocker invite this calendar already sent (found by reading the calendar)."""

    id: str = field(repr=False)
    slot: Slot
