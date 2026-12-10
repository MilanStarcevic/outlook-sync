from __future__ import annotations

import os
import plistlib
import subprocess
from pathlib import Path

from outlook_sync.config import APP_DIR, Config

LABEL = "com.outlook-sync.run"
PLIST = Path.home() / "Library" / "LaunchAgents" / f"{LABEL}.plist"


def build_plist(cfg: Config, cmd: list[str]) -> dict:
    logs = APP_DIR / "logs"
    return {
        "Label": LABEL,
        "ProgramArguments": cmd,
        "StartInterval": cfg.interval_minutes * 60,
        "RunAtLoad": True,
        "StandardOutPath": str(logs / "launchd.out.log"),
        "StandardErrorPath": str(logs / "launchd.err.log"),
        "EnvironmentVariables": {"PATH": os.environ.get("PATH", "/usr/bin:/bin")},
    }


def _launchctl(*args: str) -> None:
    subprocess.run(["launchctl", *args], check=False, capture_output=True)


def install(cfg: Config, cmd: list[str]) -> str:
    (APP_DIR / "logs").mkdir(parents=True, exist_ok=True)
    PLIST.parent.mkdir(parents=True, exist_ok=True)
    domain = f"gui/{os.getuid()}"
    _launchctl("bootout", domain, str(PLIST))
    with PLIST.open("wb") as fh:
        plistlib.dump(build_plist(cfg, cmd), fh)
    _launchctl("bootstrap", domain, str(PLIST))
    return f"launchd agent {LABEL} installed: every {cfg.interval_minutes} min ({PLIST})"


def uninstall() -> str:
    _launchctl("bootout", f"gui/{os.getuid()}", str(PLIST))
    if PLIST.exists():
        PLIST.unlink()
    return f"launchd agent {LABEL} removed"
