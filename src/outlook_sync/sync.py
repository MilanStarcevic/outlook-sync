"""One sync cycle: read -> classify/sanitize -> reconcile -> apply."""

from __future__ import annotations

import logging
from dataclasses import dataclass, field
from datetime import datetime, timedelta, timezone

from outlook_sync.backends.base import CalendarBackend, SessionExpired
from outlook_sync.config import Config
from outlook_sync.model import Blocker
from outlook_sync.reconcile import Plan, reconcile
from outlook_sync.sanitize import blocker_title, classify

log = logging.getLogger("outlook_sync")


@dataclass
class Result:
    plan: Plan
    dry_run: bool
    ignored_incoming: int = 0
    errors: list[str] = field(default_factory=list)


def run_once(
    backend: CalendarBackend, cfg: Config, *, dry_run: bool = False, now: datetime | None = None
) -> Result:
    now = (now or datetime.now(timezone.utc)).replace(microsecond=0)
    end = now + timedelta(days=cfg.window_days)

    events = backend.list_events(now, end)
    if log.isEnabledFor(logging.DEBUG):  # counts only, never subjects
        from collections import Counter
        log.debug("read %d item(s); show_as=%s; response=%s", len(events),
                  dict(Counter(e.show_as.value for e in events)),
                  dict(Counter(e.response.value for e in events)))
    c = classify(
        events,
        cfg.blocker_subject,
        blocker_tag=cfg.blocker_tag,
        include_tentative=cfg.include_tentative,
        include_all_day=cfg.include_all_day,
        merge_adjacent=cfg.merge_adjacent,
    )
    del events  # nothing sensitive is kept beyond this point

    plan = reconcile(c.slots, c.own_blockers)
    res = Result(plan=plan, dry_run=dry_run, ignored_incoming=c.ignored_incoming_blockers)
    log.debug("skipped: %d incoming blocker(s), %d free/tentative/declined/all-day item(s)",
              c.ignored_incoming_blockers, c.ignored_other)
    log.info(
        "window %s..%s: %d busy slot(s), %d existing blocker(s) -> keep %d, cancel %d, send %d%s",
        f"{now:%Y-%m-%d}", f"{end:%Y-%m-%d}", len(c.slots), len(c.own_blockers),
        len(plan.keep), len(plan.cancel), len(plan.send), " [dry-run]" if dry_run else "",
    )
    if dry_run:
        for b in plan.cancel:
            log.info("  would cancel blocker %s", b.slot)
        for s in plan.send:
            log.info("  would send blocker   %s -> %s", s, ", ".join(cfg.to))
        return res

    # Cancel first so a moved meeting never shows two blockers for long.
    _cancel_all(backend, plan.cancel, res)
    _send_all(backend, cfg, plan.send, res)
    return res


def cleanup(
    backend: CalendarBackend, cfg: Config, *, days: int | None = None,
    dry_run: bool = False, now: datetime | None = None,
) -> Result:
    """Cancel every blocker this calendar has sent, from now on. Sends nothing new."""
    now = (now or datetime.now(timezone.utc)).replace(microsecond=0)
    end = now + timedelta(days=days or cfg.window_days)
    found: dict[str, Blocker] = {}
    chunk_start = now
    while chunk_start < end:  # 30-day chunks keep each read under OWA's item limit
        chunk_end = min(chunk_start + timedelta(days=30), end)
        for b in classify(backend.list_events(chunk_start, chunk_end), cfg.blocker_subject,
                          blocker_tag=cfg.blocker_tag).own_blockers:
            found[b.id] = b  # a blocker spanning a chunk edge is listed twice
        chunk_start = chunk_end
    own = list(found.values())
    plan = Plan(cancel=sorted(own, key=lambda b: b.slot))
    res = Result(plan=plan, dry_run=dry_run)
    log.info("cleanup %s..%s: %d blocker(s) to cancel%s",
             f"{now:%Y-%m-%d}", f"{end:%Y-%m-%d}", len(own), " [dry-run]" if dry_run else "")
    if dry_run:
        for b in plan.cancel:
            log.info("  would cancel blocker %s", b.slot)
        return res
    _cancel_all(backend, plan.cancel, res)
    return res


def _cancel_all(backend: CalendarBackend, blockers, res: Result) -> None:
    for b in blockers:
        try:
            backend.cancel_blocker(b.id)
            log.info("  cancelled blocker %s", b.slot)
        except SessionExpired:
            raise
        except Exception as e:  # keep going; next run retries statelessly
            res.errors.append(f"cancel {b.slot}: {e}")
            log.error("  cancel failed %s: %s", b.slot, e)


def _send_all(backend: CalendarBackend, cfg: Config, slots, res: Result) -> None:
    subject = blocker_title(cfg.blocker_subject, cfg.blocker_tag)
    for s in slots:
        try:
            backend.send_blocker(s, cfg.to, subject)
            log.info("  sent blocker %s", s)
        except SessionExpired:
            raise
        except Exception as e:
            res.errors.append(f"send {s}: {e}")
            log.error("  send failed %s: %s", s, e)
