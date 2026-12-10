from __future__ import annotations

import subprocess

from outlook_sync.config import Config

TASK = "outlook-sync"


def _quote(arg: str) -> str:
    return f'"{arg}"' if " " in arg else arg


def build_args(cfg: Config, cmd: list[str]) -> list[str]:
    return [
        "schtasks", "/Create", "/F",
        "/TN", TASK,
        "/SC", "MINUTE", "/MO", str(cfg.interval_minutes),
        "/TR", " ".join(_quote(a) for a in cmd),
    ]


def install(cfg: Config, cmd: list[str]) -> str:
    r = subprocess.run(build_args(cfg, cmd), capture_output=True, text=True)
    if r.returncode != 0:
        raise SystemExit(f"schtasks failed: {r.stderr.strip() or r.stdout.strip()}")
    return f"Scheduled task '{TASK}' installed: every {cfg.interval_minutes} min"


def uninstall() -> str:
    subprocess.run(["schtasks", "/Delete", "/F", "/TN", TASK], capture_output=True)
    return f"Scheduled task '{TASK}' removed"
