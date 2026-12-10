"""Best-effort desktop notification (used when sign-in has expired)."""

from __future__ import annotations

import subprocess
import sys


def notify(title: str, message: str) -> None:
    try:
        if sys.platform == "darwin":
            script = f"display notification {_as(message)} with title {_as(title)}"
            subprocess.run(["osascript", "-e", script], check=False, capture_output=True, timeout=10)
        elif sys.platform == "win32":
            ps = (
                "Add-Type -AssemblyName System.Windows.Forms;"
                "$n=New-Object System.Windows.Forms.NotifyIcon;"
                "$n.Icon=[System.Drawing.SystemIcons]::Information;$n.Visible=$true;"
                f"$n.ShowBalloonTip(10000,{_ps(title)},{_ps(message)},'Warning');"
                "Start-Sleep -Seconds 10;$n.Dispose()"
            )
            subprocess.Popen(["powershell", "-NoProfile", "-WindowStyle", "Hidden", "-Command", ps])
    except Exception:
        pass


def _as(s: str) -> str:
    return '"' + s.replace("\\", "\\\\").replace('"', '\\"') + '"'


def _ps(s: str) -> str:
    return "'" + s.replace("'", "''") + "'"
