"""Install / remove the periodic `outlook-sync run` job for the current OS."""

from __future__ import annotations

import sys
from pathlib import Path

from outlook_sync.config import Config


def run_command(cfg: Config) -> list[str]:
    exe = Path(sys.executable)
    if sys.platform == "win32":  # no console window popping up every N minutes
        pyw = exe.with_name("pythonw.exe")
        if pyw.exists():
            exe = pyw
    cmd = [str(exe), "-m", "outlook_sync", "run"]
    if cfg.source:
        cmd += ["--config", str(cfg.source)]
    return cmd


def install(cfg: Config) -> str:
    if sys.platform == "darwin":
        from outlook_sync.schedule import macos
        return macos.install(cfg, run_command(cfg))
    if sys.platform == "win32":
        from outlook_sync.schedule import windows
        return windows.install(cfg, run_command(cfg))
    raise SystemExit("install-schedule supports macOS and Windows; use cron elsewhere: "
                     + " ".join(run_command(cfg)))


def uninstall() -> str:
    if sys.platform == "darwin":
        from outlook_sync.schedule import macos
        return macos.uninstall()
    if sys.platform == "win32":
        from outlook_sync.schedule import windows
        return windows.uninstall()
    raise SystemExit("unsupported platform")
