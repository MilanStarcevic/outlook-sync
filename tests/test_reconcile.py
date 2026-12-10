from helpers import at
from outlook_sync.model import Blocker, Slot
from outlook_sync.reconcile import reconcile


def S(a, b):
    return Slot(at(a), at(b))


def B(i, a, b):
    return Blocker(id=i, slot=S(a, b))


def test_new_meeting_sends():
    p = reconcile([S(1, 2)], [])
    assert p.send == [S(1, 2)] and not p.cancel


def test_unchanged_is_noop():
    p = reconcile([S(1, 2)], [B("x", 1, 2)])
    assert p.is_noop and [b.id for b in p.keep] == ["x"]


def test_moved_meeting_cancels_and_resends():
    p = reconcile([S(3, 4)], [B("x", 1, 2)])
    assert [b.id for b in p.cancel] == ["x"] and p.send == [S(3, 4)]


def test_deleted_meeting_cancels():
    p = reconcile([], [B("x", 1, 2)])
    assert [b.id for b in p.cancel] == ["x"] and not p.send


def test_duplicate_blockers_cancelled_except_one():
    p = reconcile([S(1, 2)], [B("a", 1, 2), B("b", 1, 2)])
    assert len(p.keep) == 1 and len(p.cancel) == 1 and not p.send
