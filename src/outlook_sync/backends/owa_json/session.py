"""Signed-in Outlook-on-the-web session via a persistent browser profile.

Playwright is used ONLY to sign in and to borrow the auth headers that the
Outlook web app itself sends to its JSON service. No UI is clicked.
"""

from __future__ import annotations

import json
import logging
import time
from typing import Any

from outlook_sync.backends.base import BackendError, SessionExpired

log = logging.getLogger("outlook_sync")

_LOGIN_HOSTS = ("login.microsoftonline.com", "login.live.com", "login.windows.net", "adfs")
# Headers the browser / Playwright manage themselves or that are per-request.
_SKIP_HEADERS = {
    "content-type", "content-length", "cookie", "host", "action", "origin", "referer",
    "x-owa-urlpostdata", "x-owa-correlationid", "x-owa-actionname", "x-owa-actionid",
    "x-owa-clientbegin", "client-request-id", "ms-cv", "user-agent",
}


def _origin(url: str | None) -> str:
    parts = (url or "").split("/", 3)
    return "/".join(parts[:3]) if len(parts) >= 3 else (url or "")


def _is_service_request(url: str) -> bool:
    return "/owa/service.svc" in url or "/owa/0/service.svc" in url


class OwaSession:
    def __init__(self, cfg, *, headless: bool = True):
        self.cfg = cfg
        self.headless = headless
        self.base = cfg.owa_base_url
        self._pw = None
        self.context = None
        self.page = None
        self.auth_headers: dict[str, str] = {}
        # Origin + path of the JSON service as OWA itself calls it. OWA may redirect
        # away from owa_base_url (e.g. outlook.office.com -> outlook.cloud.microsoft);
        # an in-page fetch to the old host is then cross-origin and fails CORS.
        self.service_url: str | None = None

    # -- lifecycle --------------------------------------------------------
    def open(self) -> "OwaSession":
        try:
            from playwright.sync_api import sync_playwright
        except ImportError as e:  # pragma: no cover
            raise BackendError("playwright not installed: run `uv sync` / `pip install playwright`") from e
        self.cfg.profile_dir.mkdir(parents=True, exist_ok=True)
        self._pw = sync_playwright().start()
        try:
            self.context = self._pw.chromium.launch_persistent_context(
                str(self.cfg.profile_dir),
                channel=self.cfg.browser_channel or None,
                headless=self.headless,
            )
        except Exception as e:
            self.close()
            raise BackendError(
                f"could not start browser channel {self.cfg.browser_channel!r}: {e}\n"
                "Is it installed? Otherwise set browser_channel = \"chrome\" in the config."
            ) from e
        self.page = self.context.pages[0] if self.context.pages else self.context.new_page()
        self.page.on("request", self._capture)
        return self

    def close(self) -> None:
        for closer in (lambda: self.context and self.context.close(), lambda: self._pw and self._pw.stop()):
            try:
                closer()
            except Exception:
                pass
        self.context = self._pw = self.page = None

    def __enter__(self) -> "OwaSession":
        return self.open()

    def __exit__(self, *exc) -> None:
        self.close()

    # -- auth -------------------------------------------------------------
    def _capture(self, request) -> None:
        if not _is_service_request(request.url):
            return
        headers = request.headers
        if not any(k.lower() == "authorization" for k in headers):
            return
        self.auth_headers = {
            k: v for k, v in headers.items()
            if k.lower() not in _SKIP_HEADERS
            and not k.startswith(":")  # HTTP/2 pseudo-headers
            and not k.lower().startswith(("sec-", "proxy-"))  # forbidden in fetch()
        }
        self.service_url = request.url.split("?", 1)[0]

    def _on_login_page(self) -> bool:
        return any(h in (self.page.url or "") for h in _LOGIN_HOSTS)

    def ensure_signed_in(self, timeout_s: float = 60) -> None:
        """Load the calendar and wait until OWA has made an authenticated call."""
        self.page.goto(f"{self.base}/calendar/", wait_until="domcontentloaded")
        deadline = time.monotonic() + timeout_s
        while time.monotonic() < deadline:
            if self.auth_headers:
                return
            if self._on_login_page():
                raise SessionExpired("not signed in - run `outlook-sync login`")
            self.page.wait_for_timeout(500)
        raise SessionExpired("Outlook web did not finish loading signed in - run `outlook-sync login`")

    def interactive_login(self, timeout_s: float = 600) -> None:
        """Visible browser; user signs in (MFA etc.). Returns once OWA is authenticated."""
        self.page.goto(f"{self.base}/calendar/", wait_until="domcontentloaded")
        print("Sign in in the opened browser window. It closes automatically when done...")
        deadline = time.monotonic() + timeout_s
        while time.monotonic() < deadline and not self.auth_headers:
            self.page.wait_for_timeout(1000)
        if not self.auth_headers:
            raise SessionExpired("sign-in not completed in time")
        self.page.wait_for_timeout(3000)  # let the profile persist cookies

    # -- JSON service -----------------------------------------------------
    def call(self, action: str, payload: dict[str, Any]) -> dict[str, Any]:
        if not self.auth_headers:
            self.ensure_signed_in()
        url = f"{self.service_url or self.base + '/owa/service.svc'}?action={action}&app=Calendar"
        headers = {
            **self.auth_headers,
            "action": action,
            "content-type": "application/json; charset=utf-8",
        }
        # Send from inside the signed-in page, not via context.request: the browser's
        # network stack trusts the OS certificate store (corporate TLS inspection),
        # Playwright's separate HTTP client does not.
        try:
            resp = self.page.evaluate(_FETCH_JS, {"url": url, "headers": headers, "body": json.dumps(payload)})
        except Exception as e:
            # First line only: Playwright's full message includes a call log with the bearer token.
            reason = str(e).strip().splitlines()[0] if str(e).strip() else type(e).__name__
            log.debug("OWA %s request headers: %s", action, sorted(headers))
            log.debug("OWA %s target %s from page %s", action, url, _origin(self.page.url))
            raise BackendError(f"OWA {action} request failed: {reason}") from None
        status = resp["status"]
        if status in (401, 403, 440):
            raise SessionExpired(f"OWA returned {status} - run `outlook-sync login`")
        if not 200 <= status < 300:
            raise BackendError(f"OWA {action} failed: HTTP {status}")
        try:
            return json.loads(resp["text"])
        except Exception as e:
            raise BackendError(f"OWA {action}: non-JSON response") from e


_FETCH_JS = """async ({url, headers, body}) => {
  const r = await fetch(url, {method: "POST", headers, body, credentials: "include"});
  return {status: r.status, text: await r.text()};
}"""
