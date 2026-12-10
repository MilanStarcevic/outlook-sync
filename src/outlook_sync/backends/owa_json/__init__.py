"""v1 backend: Outlook on the web's own JSON service, no UI automation."""

from __future__ import annotations

from datetime import datetime

from outlook_sync.backends.owa_json import client
from outlook_sync.backends.owa_json.session import OwaSession
from outlook_sync.model import Event, Slot


class OwaJsonBackend:
    def __init__(self, session: OwaSession):
        self.session = session

    @classmethod
    def from_config(cls, cfg) -> "OwaJsonBackend":
        session = OwaSession(cfg, headless=True).open()
        try:
            session.ensure_signed_in()
        except Exception:
            session.close()
            raise
        return cls(session)

    def list_events(self, start: datetime, end: datetime) -> list[Event]:
        return client.parse_find_items(self.session.call("FindItem", client.find_items_request(start, end)))

    def send_blocker(self, slot: Slot, to: list[str], subject: str) -> None:
        resp = self.session.call("CreateItem", client.create_blocker_request(slot, to, subject))
        client.check_ok(resp, "CreateItem")

    def cancel_blocker(self, blocker_id: str) -> None:
        client.check_ok(self.session.call("DeleteItem", client.cancel_request(blocker_id)), "DeleteItem")

    def probe(self, start: datetime, end: datetime) -> list[str]:
        return client.describe_shape(self.session.call("FindItem", client.find_items_request(start, end)))

    def close(self) -> None:
        self.session.close()
