from __future__ import annotations

import re
import sys
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

if sys.version_info >= (3, 11):
    import tomllib
else:  # pragma: no cover
    import tomli as tomllib

APP_DIR = Path.home() / ".outlook-sync"
DEFAULT_CONFIG = APP_DIR / "config.toml"
_EMAIL = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")


class ConfigError(ValueError):
    pass


@dataclass(frozen=True)
class Config:
    to: list[str]
    backend: str = "owa_json"
    blocker_subject: str = "Busy (other calendar)"
    blocker_tag: str = "[outlook-sync]"
    window_days: int = 28
    interval_minutes: int = 15
    include_tentative: bool = False
    include_all_day: bool = False
    merge_adjacent: bool = True
    browser_channel: str = "msedge"
    owa_base_url: str = "https://outlook.office.com"
    profile_dir: Path = APP_DIR / "profile"
    extra: dict[str, Any] = field(default_factory=dict)  # backend-specific keys
    source: Path | None = None


def from_dict(data: dict[str, Any], source: Path | None = None) -> Config:
    known = {f for f in Config.__dataclass_fields__ if f not in ("extra", "source")}
    kwargs = {k: v for k, v in data.items() if k in known}
    extra = {k: v for k, v in data.items() if k not in known}

    to = kwargs.get("to")
    if isinstance(to, str):
        to = [to]
    if not to or not isinstance(to, list):
        raise ConfigError("'to' must list at least one email address")
    bad = [a for a in to if not isinstance(a, str) or not _EMAIL.match(a)]
    if bad:
        raise ConfigError(f"invalid address(es) in 'to': {bad}")
    kwargs["to"] = [a.strip() for a in to]

    for key, lo, hi in (("window_days", 1, 366), ("interval_minutes", 1, 24 * 60)):
        if key in kwargs:
            v = kwargs[key]
            if not isinstance(v, int) or isinstance(v, bool) or not lo <= v <= hi:
                raise ConfigError(f"'{key}' must be an integer between {lo} and {hi}")
    for key in ("include_tentative", "include_all_day", "merge_adjacent"):
        if key in kwargs and not isinstance(kwargs[key], bool):
            raise ConfigError(f"'{key}' must be true or false")
    for key in ("blocker_subject", "blocker_tag"):
        if key in kwargs:
            v = kwargs[key]
            if not isinstance(v, str) or not v.strip():
                raise ConfigError(f"'{key}' must be a non-empty string")
            kwargs[key] = v.strip()
    if "profile_dir" in kwargs:
        kwargs["profile_dir"] = Path(str(kwargs["profile_dir"])).expanduser()
    if "owa_base_url" in kwargs:
        kwargs["owa_base_url"] = str(kwargs["owa_base_url"]).rstrip("/")
    return Config(**kwargs, extra=extra, source=source)


def load(path: Path | None = None) -> Config:
    path = (path or DEFAULT_CONFIG).expanduser()
    if not path.exists():
        raise ConfigError(
            f"config not found: {path}\n"
            f"Copy config.example.toml there (or pass --config) and set 'to'."
        )
    with path.open("rb") as fh:
        try:
            data = tomllib.load(fh)
        except tomllib.TOMLDecodeError as e:
            raise ConfigError(f"{path}: {e}") from e
    return from_dict(data, source=path)
