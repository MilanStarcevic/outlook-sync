"""Stateless reconciliation: desired slots vs blockers already in the calendar.

A blocker is kept only if it matches a desired slot exactly. Everything else
is cancelled and (where needed) re-sent - blockers are never updated in place.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Iterable

from outlook_sync.model import Blocker, Slot


@dataclass(frozen=True)
class Plan:
    keep: list[Blocker] = field(default_factory=list)
    cancel: list[Blocker] = field(default_factory=list)
    send: list[Slot] = field(default_factory=list)

    @property
    def is_noop(self) -> bool:
        return not self.cancel and not self.send


def reconcile(desired: Iterable[Slot], existing: Iterable[Blocker]) -> Plan:
    wanted = set(desired)
    covered: set[Slot] = set()
    keep: list[Blocker] = []
    cancel: list[Blocker] = []
    for b in sorted(existing, key=lambda b: b.slot):
        if b.slot in wanted and b.slot not in covered:
            covered.add(b.slot)
            keep.append(b)
        else:  # stale, moved, or duplicate
            cancel.append(b)
    send = sorted(wanted - covered)
    return Plan(keep=keep, cancel=cancel, send=send)
