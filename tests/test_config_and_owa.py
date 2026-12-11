import json

import pytest

from helpers import at
from outlook_sync.backends.owa_json import client
from outlook_sync.config import ConfigError, from_dict
from outlook_sync.model import Response, ShowAs, Slot
from outlook_sync.schedule import macos, windows


def test_config_defaults_and_validation():
    cfg = from_dict({"to": "a@b.com"})
    assert cfg.to == ["a@b.com"] and cfg.blocker_subject == "Busy (other calendar)"
    assert cfg.interval_minutes == 15 and cfg.blocker_tag == "[outlook-sync]"
    assert from_dict({"to": "a@b.com", "blocker_tag": " #blk "}).blocker_tag == "#blk"
    for bad in ({}, {"to": ["nope"]}, {"to": ["a@b.com"], "interval_minutes": 0},
                {"to": ["a@b.com"], "merge_adjacent": "yes"}, {"to": ["a@b.com"], "blocker_subject": " "},
                {"to": ["a@b.com"], "blocker_tag": ""}):
        with pytest.raises(ConfigError):
            from_dict(bad)


def test_blocker_request_contains_only_allowed_data():
    req = client.create_blocker_request(Slot(at(1), at(2)), ["x@y.com"], "Busy (other calendar)")
    item = req["Body"]["Items"][0]
    assert item["Sensitivity"] == "Private"
    assert item["IsResponseRequested"] is False
    assert item["ReminderIsSet"] is False
    assert item["Body"]["Value"] == ""
    assert "Location" not in item
    assert item["Start"] == "2026-12-14T09:00:00Z"
    assert [a["Mailbox"]["EmailAddress"] for a in item["RequiredAttendees"]] == ["x@y.com"]
    json.dumps(req)


def test_parse_find_items():
    resp = {"Body": {"ResponseMessages": {"Items": [{
        "ResponseClass": "Success",
        "RootFolder": {"IncludesLastItemInRange": True, "Items": [{
            "ItemId": {"Id": "AAA"}, "Subject": "x", "Start": "2026-12-14T09:00:00Z",
            "End": "2026-12-14T10:00:00+01:00", "LegacyFreeBusyStatus": "OOF",
            "IsOrganizer": True, "MyResponseType": "Organizer"}]}}]}}}
    (e,) = client.parse_find_items(resp)
    assert e.show_as == ShowAs.OOF and e.response == Response.ORGANIZER and e.is_organizer
    assert e.end == at(1)
    assert client.describe_shape(resp)[0].startswith("End:")


def test_parse_owa_field_names():
    resp = {"Body": {"ResponseMessages": {"Items": [{
        "ResponseClass": "Success",
        "RootFolder": {"Items": [{
            "ItemId": {"Id": "A"}, "Subject": "x", "Start": "2026-12-14T09:00:00Z",
            "End": "2026-12-14T10:00:00Z", "FreeBusyType": "Busy",
            "IsOrganizer": False, "ResponseType": "Accept", "Charm": "None"}]}}]}}}
    (e,) = client.parse_find_items(resp)
    assert e.show_as == ShowAs.BUSY and e.response == Response.ACCEPT


def test_error_response_raises():
    from outlook_sync.backends.base import BackendError
    with pytest.raises(BackendError):
        client.check_ok({"Body": {"ResponseMessages": {"Items": [
            {"ResponseClass": "Error", "ResponseCode": "ErrorAccessDenied"}]}}}, "CreateItem")


def test_schedule_uses_configured_interval():
    cfg = from_dict({"to": ["a@b.com"], "interval_minutes": 7})
    assert macos.build_plist(cfg, ["py"])["StartInterval"] == 420
    args = windows.build_args(cfg, ["C:\\Program Files\\py.exe", "-m", "outlook_sync", "run"])
    assert args[args.index("/MO") + 1] == "7"
    assert args[-1].startswith('"C:\\Program Files\\py.exe"')
