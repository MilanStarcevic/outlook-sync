"""Calls to Outlook web's JSON service (EWS-schema operations over service.svc).

ALL wire formats live here. If Microsoft changes OWA, this is the one file to
fix (verify with `outlook-sync probe`).
"""

from __future__ import annotations

from datetime import datetime, timezone
from typing import Any

from outlook_sync.backends.base import BackendError
from outlook_sync.model import Event, Response, ShowAs, Slot

SERVER_VERSION = "V2018_01_08"
_FIELDS = (
    "item:Subject",
    "calendar:Start",
    "calendar:End",
    "calendar:IsAllDayEvent",
    "calendar:LegacyFreeBusyStatus",
    "calendar:IsCancelled",
    "calendar:IsOrganizer",
    "calendar:MyResponseType",
)
_MAX_ENTRIES = 2000


def _header() -> dict[str, Any]:
    return {
        "__type": "JsonRequestHeaders:#Exchange",
        "RequestServerVersion": SERVER_VERSION,
        "TimeZoneContext": {
            "__type": "TimeZoneContext:#Exchange",
            "TimeZoneDefinition": {"__type": "TimeZoneDefinitionType:#Exchange", "Id": "UTC"},
        },
    }


def _iso(dt: datetime) -> str:
    return dt.astimezone(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def parse_dt(value: str) -> datetime:
    v = value.strip()
    if v.endswith("Z"):
        v = v[:-1] + "+00:00"
    dt = datetime.fromisoformat(v)
    return dt if dt.tzinfo else dt.replace(tzinfo=timezone.utc)  # we request UTC context


def _check(resp: dict[str, Any], action: str) -> list[dict[str, Any]]:
    try:
        items = resp["Body"]["ResponseMessages"]["Items"]
    except (KeyError, TypeError) as e:
        raise BackendError(f"{action}: unexpected response shape") from e
    for it in items:
        if it.get("ResponseClass") != "Success":
            raise BackendError(f"{action}: {it.get('ResponseCode')} {it.get('MessageText', '')}".strip())
    return items


# -- requests --------------------------------------------------------------

def find_items_request(start: datetime, end: datetime) -> dict[str, Any]:
    return {
        "__type": "FindItemJsonRequest:#Exchange",
        "Header": _header(),
        "Body": {
            "__type": "FindItemRequest:#Exchange",
            "Traversal": "Shallow",
            "ItemShape": {
                "__type": "ItemResponseShape:#Exchange",
                "BaseShape": "IdOnly",
                "AdditionalProperties": [
                    {"__type": "PropertyUri:#Exchange", "FieldURI": f} for f in _FIELDS
                ],
            },
            "Paging": {
                "__type": "CalendarPageView:#Exchange",
                "StartDate": _iso(start),
                "EndDate": _iso(end),
                "MaxEntriesReturned": _MAX_ENTRIES,
            },
            "ParentFolderIds": [
                {"__type": "DistinguishedFolderId:#Exchange", "Id": "calendar"}
            ],
        },
    }


def create_blocker_request(slot: Slot, to: list[str], subject: str) -> dict[str, Any]:
    return {
        "__type": "CreateItemJsonRequest:#Exchange",
        "Header": _header(),
        "Body": {
            "__type": "CreateItemRequest:#Exchange",
            "MessageDisposition": "SendAndSaveCopy",
            "SendMeetingInvitations": "SendToAllAndSaveCopy",
            "Items": [
                {
                    "__type": "CalendarItem:#Exchange",
                    "Subject": subject,
                    "Body": {"__type": "BodyContentType:#Exchange", "BodyType": "Text", "Value": ""},
                    "Sensitivity": "Private",
                    "ReminderIsSet": False,
                    "Start": _iso(slot.start),
                    "End": _iso(slot.end),
                    "IsAllDayEvent": False,
                    "LegacyFreeBusyStatus": "Busy",
                    "IsResponseRequested": False,
                    "AllowNewTimeProposal": False,
                    "RequiredAttendees": [
                        {
                            "__type": "AttendeeType:#Exchange",
                            "Mailbox": {
                                "__type": "EmailAddress:#Exchange",
                                "EmailAddress": addr,
                                "RoutingType": "SMTP",
                                "MailboxType": "Mailbox",
                            },
                        }
                        for addr in to
                    ],
                }
            ],
        },
    }


def cancel_request(item_id: str) -> dict[str, Any]:
    return {
        "__type": "DeleteItemJsonRequest:#Exchange",
        "Header": _header(),
        "Body": {
            "__type": "DeleteItemRequest:#Exchange",
            "ItemIds": [{"__type": "ItemId:#Exchange", "Id": item_id}],
            "DeleteType": "MoveToDeletedItems",
            "SendMeetingCancellations": "SendToAllAndSaveCopy",
        },
    }


# -- responses -------------------------------------------------------------

def _enum(cls, value, default):
    if not isinstance(value, str):
        return default
    v = value.strip().casefold()
    for member in cls:
        if member.value.casefold() == v:
            return member
    return default


def _first(item: dict[str, Any], *keys: str) -> Any:
    """OWA and EWS name some fields differently; take the first present."""
    for k in keys:
        if k in item:
            return item[k]
    return None


def parse_find_items(resp: dict[str, Any]) -> list[Event]:
    events: list[Event] = []
    for msg in _check(resp, "FindItem"):
        root = msg.get("RootFolder") or {}
        if root.get("IncludesLastItemInRange") is False:
            raise BackendError("calendar view truncated; reduce window_days")
        for it in root.get("Items") or []:
            try:
                events.append(
                    Event(
                        item_id=it["ItemId"]["Id"],
                        subject=it.get("Subject") or "",
                        start=parse_dt(it["Start"]),
                        end=parse_dt(it["End"]),
                        is_all_day=bool(it.get("IsAllDayEvent", False)),
                        show_as=_enum(ShowAs, _first(it, "FreeBusyType", "LegacyFreeBusyStatus"),
                                      ShowAs.UNKNOWN),
                        is_cancelled=bool(it.get("IsCancelled", False)),
                        is_organizer=bool(it.get("IsOrganizer", False)),
                        response=_enum(Response, _first(it, "ResponseType", "MyResponseType"),
                                       Response.UNKNOWN),
                    )
                )
            except (KeyError, TypeError, ValueError) as e:
                raise BackendError(f"FindItem: cannot parse item ({type(e).__name__}: {e})") from e
    return events


def describe_shape(resp: dict[str, Any]) -> list[str]:
    """Field names + value types of the first item (no values) - for `probe`."""
    try:
        items = resp["Body"]["ResponseMessages"]["Items"][0]["RootFolder"]["Items"]
    except (KeyError, IndexError, TypeError):
        return [f"unexpected response top-level keys: {sorted(resp)}"]
    if not items:
        return ["(no items in window)"]
    return [f"{k}: {type(v).__name__}" for k, v in sorted(items[0].items())]


def check_ok(resp: dict[str, Any], action: str) -> None:
    _check(resp, action)
