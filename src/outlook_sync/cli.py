from __future__ import annotations

import argparse
import logging
import logging.handlers
import sys
from datetime import datetime, timedelta, timezone
from pathlib import Path

from outlook_sync import config as config_mod
from outlook_sync.backends.base import BackendError, SessionExpired, load_backend
from outlook_sync.notify import notify

log = logging.getLogger("outlook_sync")


def _setup_logging(verbose: bool) -> None:
    log.setLevel(logging.DEBUG if verbose else logging.INFO)
    fmt = logging.Formatter("%(asctime)s %(levelname)s %(message)s")
    stream = logging.StreamHandler(sys.stderr)
    stream.setFormatter(fmt)
    log.addHandler(stream)
    try:
        logs = config_mod.APP_DIR / "logs"
        logs.mkdir(parents=True, exist_ok=True)
        fh = logging.handlers.RotatingFileHandler(logs / "outlook-sync.log", maxBytes=1_000_000, backupCount=3)
        fh.setFormatter(fmt)
        log.addHandler(fh)
    except OSError:
        pass


def cmd_login(cfg, _args) -> int:
    from outlook_sync.backends.owa_json.session import OwaSession

    with OwaSession(cfg, headless=False) as s:
        s.interactive_login()
    print("Signed in. The session is stored in", cfg.profile_dir)
    return 0


def cmd_run(cfg, args) -> int:
    from outlook_sync.sync import run_once

    backend = load_backend(cfg)
    try:
        res = run_once(backend, cfg, dry_run=args.dry_run)
    finally:
        backend.close()
    return 1 if res.errors else 0


def cmd_cleanup(cfg, args) -> int:
    from outlook_sync.sync import cleanup

    backend = load_backend(cfg)
    try:
        res = cleanup(backend, cfg, days=args.days, dry_run=args.dry_run)
    finally:
        backend.close()
    if not args.dry_run and res.plan.cancel:
        log.info("note: the next `run` (or scheduled run) re-creates blockers; "
                 "use `uninstall-schedule` first to stop for good")
    return 1 if res.errors else 0


def cmd_status(cfg, _args) -> int:
    print(f"config:   {cfg.source}")
    print(f"backend:  {cfg.backend}")
    from outlook_sync.sanitize import blocker_title
    print(f"subject:  {blocker_title(cfg.blocker_subject, cfg.blocker_tag)}")
    print(f"tag:      {cfg.blocker_tag}  (must match on all calendars)")
    print(f"to:       {', '.join(cfg.to)}")
    print(f"window:   {cfg.window_days} days, every {cfg.interval_minutes} min")
    backend = load_backend(cfg)  # raises SessionExpired if not signed in
    backend.close()
    print("session:  signed in")
    return 0


def cmd_probe(cfg, _args) -> int:
    backend = load_backend(cfg)
    try:
        if not hasattr(backend, "probe"):
            print("this backend has no probe")
            return 1
        now = datetime.now(timezone.utc)
        print("Fields of the first calendar item (names and types only, no values):")
        for line in backend.probe(now, now + timedelta(days=cfg.window_days)):
            print("  " + line)
    finally:
        backend.close()
    return 0


def cmd_install(cfg, _args) -> int:
    from outlook_sync import schedule
    print(schedule.install(cfg))
    return 0


def cmd_uninstall(_cfg, _args) -> int:
    from outlook_sync import schedule
    print(schedule.uninstall())
    return 0


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(prog="outlook-sync", description=__doc__)
    p.add_argument("--config", type=Path, help=f"config file (default {config_mod.DEFAULT_CONFIG})")
    p.add_argument("-v", "--verbose", action="store_true")
    sub = p.add_subparsers(dest="command", required=True)
    sub.add_parser("login", help="sign in once in a visible browser").set_defaults(fn=cmd_login)
    r = sub.add_parser("run", help="sync once (used by the schedule)")
    r.add_argument("--dry-run", action="store_true", help="print the plan, send nothing")
    r.set_defaults(fn=cmd_run)
    c = sub.add_parser("cleanup", help="cancel all blockers this calendar has sent")
    c.add_argument("--dry-run", action="store_true", help="list them, cancel nothing")
    c.add_argument("--days", type=int, default=365,
                   help="how far ahead to look for blockers (default 365)")
    c.set_defaults(fn=cmd_cleanup)
    sub.add_parser("status", help="show config and check sign-in").set_defaults(fn=cmd_status)
    sub.add_parser("probe", help="show calendar item field names (spike/debug)").set_defaults(fn=cmd_probe)
    sub.add_parser("install-schedule", help="run every interval_minutes").set_defaults(fn=cmd_install)
    sub.add_parser("uninstall-schedule", help="remove the scheduled job").set_defaults(fn=cmd_uninstall)
    return p


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    _setup_logging(args.verbose)
    try:
        cfg = config_mod.load(args.config)
        return args.fn(cfg, args)
    except config_mod.ConfigError as e:
        log.error("config: %s", e)
        return 2
    except SessionExpired as e:
        log.error("%s", e)
        notify("outlook-sync", "Outlook sign-in expired. Run: outlook-sync login")
        return 3
    except BackendError as e:
        log.error("backend: %s", e)
        return 4
