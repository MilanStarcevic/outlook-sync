from dataclasses import replace

from helpers import NOW, SENT, SUBJ, TAG, at, ev
from outlook_sync.backends.fake import FakeBackend
from outlook_sync.config import from_dict
from outlook_sync.model import Slot
from outlook_sync.sync import run_once

CFG = from_dict({"to": ["me@other.example"], "backend": "fake"})


def test_end_to_end_lifecycle_and_idempotence():
    meeting = ev(1, 2, subject="Confidential: layoffs planning", item_id="m1")
    be = FakeBackend([meeting])

    run_once(be, CFG, now=NOW)
    assert be.sent == [(Slot(at(1), at(2)), ("me@other.example",), SENT)]

    # second run: nothing to do (state comes from the calendar itself)
    assert run_once(be, CFG, now=NOW).plan.is_noop

    # move the meeting -> old blocker cancelled, new one sent
    be.events = [replace(e, start=at(3), end=at(4)) if e.item_id == "m1" else e for e in be.events]
    run_once(be, CFG, now=NOW)
    assert len(be.cancelled) == 1 and be.sent[-1][0] == Slot(at(3), at(4))

    # delete the meeting -> blocker cancelled
    be.events = [e for e in be.events if e.item_id != "m1"]
    run_once(be, CFG, now=NOW)
    assert len(be.cancelled) == 2
    assert all(e.subject != SENT for e in be.events)


def test_nothing_sensitive_is_sent():
    be = FakeBackend([ev(1, 2, subject="Project Falcon")])
    run_once(be, CFG, now=NOW)
    assert "Falcon" not in repr(be.sent)


def test_incoming_blockers_never_echo():
    be = FakeBackend([ev(1, 2, subject=SUBJ, is_organizer=False)])
    res = run_once(be, CFG, now=NOW)
    assert res.plan.is_noop and be.sent == [] and res.ignored_incoming == 1


def test_dry_run_sends_nothing():
    be = FakeBackend([ev(1, 2)])
    res = run_once(be, CFG, now=NOW, dry_run=True)
    assert res.plan.send and be.sent == []


def test_cleanup_cancels_only_own_blockers_across_chunks():
    from outlook_sync.sync import cleanup

    be = FakeBackend([
        ev(1, 2, subject="Real meeting"),
        ev(3, 4, subject=SUBJ, is_organizer=False),  # incoming: not ours
    ])
    run_once(be, CFG, now=NOW)
    be.send_blocker(Slot(at(0, day=100), at(1, day=100)), ["x@y.com"], SUBJ)  # far ahead
    be.send_blocker(Slot(at(-1, day=30), at(1, day=30)), ["x@y.com"], SUBJ)   # spans chunk edge

    dry = cleanup(be, CFG, days=365, dry_run=True, now=NOW)
    assert len(dry.plan.cancel) == 3 and be.cancelled == []

    cleanup(be, CFG, days=365, now=NOW)
    assert len(be.cancelled) == 3
    assert [e.subject for e in be.events] == ["Real meeting", SUBJ]  # incoming untouched
    assert be.sent[-1][0] == Slot(at(-1, day=30), at(1, day=30))  # nothing new sent


def test_past_meetings_ignored():
    be = FakeBackend([ev(-3, -2)])
    assert run_once(be, CFG, now=NOW).plan.is_noop


def test_tagged_blocker_from_calendar_with_other_subject_never_echoes():
    be = FakeBackend([ev(1, 2, subject=f"(Z Company) {TAG}", is_organizer=False)])
    res = run_once(be, CFG, now=NOW)
    assert res.plan.is_noop and be.sent == [] and res.ignored_incoming == 1


def test_legacy_untagged_own_blocker_is_kept():
    from helpers import blocker
    be = FakeBackend([ev(1, 2), blocker(1, 2)])
    res = run_once(be, CFG, now=NOW)
    assert res.plan.is_noop and be.sent == []
