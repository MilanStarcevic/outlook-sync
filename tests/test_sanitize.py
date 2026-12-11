from dataclasses import fields, replace

from helpers import SUBJ, TAG, at, blocker, ev
from outlook_sync.model import Response, ShowAs, Slot
from outlook_sync.sanitize import blocker_title, classify, merge


def test_busy_and_oof_become_slots_free_and_declined_do_not():
    c = classify(
        [
            ev(1, 2),
            ev(3, 4, show_as=ShowAs.OOF),
            ev(5, 6, show_as=ShowAs.FREE),
            ev(7, 8, response=Response.DECLINE),
            ev(9, 10, is_cancelled=True),
            ev(11, 12, show_as=ShowAs.TENTATIVE),
        ],
        SUBJ, merge_adjacent=False,
    )
    assert c.slots == [Slot(at(1), at(2)), Slot(at(3), at(4))]


def test_tentative_and_all_day_are_configurable():
    events = [ev(1, 2, show_as=ShowAs.TENTATIVE), ev(0, 24, day=1, is_all_day=True)]
    assert classify(events, SUBJ).slots == []
    c = classify(events, SUBJ, include_tentative=True, include_all_day=True)
    assert len(c.slots) == 2


def test_own_blockers_recognised_incoming_ignored():
    incoming = ev(1, 2, subject=SUBJ, is_organizer=False, show_as=ShowAs.TENTATIVE)
    own = blocker(3, 4)
    c = classify([incoming, own], SUBJ)
    assert c.slots == []  # neither is mirrored
    assert [b.slot for b in c.own_blockers] == [Slot(at(3), at(4))]
    assert c.ignored_incoming_blockers == 1


def test_subject_match_is_case_and_space_insensitive():
    c = classify([replace(blocker(1, 2), subject="  busy (OTHER calendar) ")], SUBJ)
    assert len(c.own_blockers) == 1


def test_merge_overlapping_and_adjacent():
    s = merge([Slot(at(1), at(2)), Slot(at(2), at(3)), Slot(at(2.5), at(2.75)), Slot(at(5), at(6))])
    assert s == [Slot(at(1), at(3)), Slot(at(5), at(6))]


def test_no_merge_dedupes_identical():
    c = classify([ev(1, 2), ev(1, 2), ev(1.5, 3)], SUBJ, merge_adjacent=False)
    assert c.slots == [Slot(at(1), at(2)), Slot(at(1.5), at(3))]


def test_output_types_carry_no_sensitive_fields():
    assert {f.name for f in fields(Slot)} == {"start", "end"}
    c = classify([ev(1, 2, subject="M&A Project Falcon - board only")], SUBJ)
    assert "Falcon" not in repr(c) and "Falcon" not in str(c.slots)


def test_tagged_blockers_recognised_whatever_their_subject():
    incoming = ev(1, 2, subject=f"(Other Co) {TAG}", is_organizer=False)
    own = replace(blocker(3, 4), subject=f"Anything {TAG}")
    cancelled_notice = ev(5, 6, subject=f"Canceled: (Other Co) {TAG.upper()}", is_organizer=False)
    c = classify([incoming, own, cancelled_notice], SUBJ, blocker_tag=TAG)
    assert c.slots == []
    assert [b.slot for b in c.own_blockers] == [Slot(at(3), at(4))]
    assert c.ignored_incoming_blockers == 2


def test_untagged_legacy_blocker_still_recognised_and_other_subjects_are_not():
    c = classify([blocker(1, 2), ev(3, 4, subject="(Other Co)", is_organizer=False)], SUBJ, blocker_tag=TAG)
    assert [b.slot for b in c.own_blockers] == [Slot(at(1), at(2))]
    assert c.slots == [Slot(at(3), at(4))]  # untagged foreign subject: a normal meeting


def test_custom_tag():
    c = classify([ev(1, 2, subject="X #blk", is_organizer=False), ev(3, 4, subject=f"X {TAG}")],
                 SUBJ, blocker_tag="#BLK")
    assert c.ignored_incoming_blockers == 1 and c.slots == [Slot(at(3), at(4))]


def test_blocker_title_appends_tag_once():
    assert blocker_title(" (Z Company) ", TAG) == f"(Z Company) {TAG}"
    assert blocker_title(f"Busy {TAG.upper()}", TAG) == f"Busy {TAG.upper()}"
