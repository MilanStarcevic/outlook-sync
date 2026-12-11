"""The ONLY place where calendar `Event`s are turned into shareable data.

Output is limited to:
  * `Slot`s  - start/end of real busy meetings (nothing else)
  * `Blocker`s - our own previously sent blocker invites (opaque id + times)
"""

from __future__ import annotations

from dataclasses import dataclass
from typing import Iterable

from outlook_sync.model import Blocker, Event, Response, ShowAs, Slot

_BUSY = {ShowAs.BUSY, ShowAs.OOF}


@dataclass(frozen=True)
class Classified:
    slots: list[Slot]
    own_blockers: list[Blocker]
    ignored_incoming_blockers: int
    ignored_other: int


def blocker_title(blocker_subject: str, blocker_tag: str) -> str:
    """Subject actually sent: the configured subject plus the shared tag."""
    subject, tag = blocker_subject.strip(), blocker_tag.strip()
    if tag.casefold() in subject.casefold():
        return subject
    return f"{subject} {tag}"


def _is_blocker_subject(event: Event, blocker_subject: str, blocker_tag: str | None) -> bool:
    subject = event.subject.strip().casefold()
    if blocker_tag and blocker_tag.strip().casefold() in subject:
        return True  # any calendar's blocker, whatever its subject
    return subject == blocker_subject.strip().casefold()  # legacy: sent before tagging


def _counts_as_busy(event: Event, include_tentative: bool, include_all_day: bool) -> bool:
    if event.is_cancelled or event.response == Response.DECLINE:
        return False
    if event.is_all_day and not include_all_day:
        return False
    if event.show_as in _BUSY:
        return True
    return include_tentative and event.show_as == ShowAs.TENTATIVE


def classify(
    events: Iterable[Event],
    blocker_subject: str,
    *,
    blocker_tag: str | None = None,
    include_tentative: bool = False,
    include_all_day: bool = False,
    merge_adjacent: bool = True,
) -> Classified:
    slots: list[Slot] = []
    own: list[Blocker] = []
    incoming = other = 0
    for ev in events:
        if _is_blocker_subject(ev, blocker_subject, blocker_tag):
            if ev.is_organizer:
                if not ev.is_cancelled:
                    own.append(Blocker(id=ev.item_id, slot=Slot(ev.start, ev.end)))
            else:
                incoming += 1  # blocker from another calendar: never mirror back
            continue
        if ev.end > ev.start and _counts_as_busy(ev, include_tentative, include_all_day):
            slots.append(Slot(ev.start, ev.end))
        else:
            other += 1
    return Classified(
        slots=merge(slots) if merge_adjacent else sorted(set(slots)),
        own_blockers=own,
        ignored_incoming_blockers=incoming,
        ignored_other=other,
    )


def merge(slots: Iterable[Slot]) -> list[Slot]:
    """Merge overlapping and back-to-back slots."""
    out: list[Slot] = []
    for s in sorted(slots):
        if out and s.start <= out[-1].end:
            if s.end > out[-1].end:
                out[-1] = Slot(out[-1].start, s.end)
        else:
            out.append(s)
    return out
