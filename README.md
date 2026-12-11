# outlook-sync

Keeps several Outlook calendars (different tenants, different machines) aware of each other's busy times. They share **nothing else**.

On each machine, every *N* minutes, the tool:
1. reads that machine's calendar for the next *window_days*;
2. for every busy meeting, makes sure a meeting invite titled **"Busy (other calendar)"** has been sent to your addresses in the other calendars;
3. cancels any blocker whose meeting was moved or deleted, and re-sends it at the new time.

## What is shared

| Shared | Never shared |
|---|---|
| Start and end time of busy/OOF slots (overlapping meetings merged by default) | Title, body, location, attendees, organizer, Teams link, attachments, categories |

Each blocker is sent with these settings:
- **Private**, shown as **Busy**.
- No reminder.
- **No response requested**.
- Recipients cannot propose new times.

In code, `sanitize.py` is the only place a calendar item is turned into shareable data, and it outputs times only. Tests check that nothing else leaks.

**No local state.** Every run works out what has already been sent by looking for blockers in the calendar itself: items you organised whose subject carries the blocker tag. Nothing else is written to disk except:
- the browser sign-in profile;
- a log, which holds times and counts only.

Every blocker subject ends with a shared tag (`blocker_tag`, default `[outlook-sync]`), so each calendar can use its own `blocker_subject`. Blockers *received* from your other calendars carry the tag but a different organizer, so they are never mirrored back. Use the same tag on all your calendars.

> Check that your employer's and client's policies allow sending busy blocks to your own addresses. The tool is designed so that this is the only thing leaving the calendar.

## Quick start

Do this once on each machine that has a calendar. You need Chrome or Edge, and the calendar must open at https://outlook.office.com. Use **Option A** if you can install [uv](https://docs.astral.sh/uv/), otherwise **Option B**.

### Option A: with uv

macOS (Terminal):
```bash
curl -LsSf https://astral.sh/uv/install.sh | sh     # 1. install uv, then open a new terminal
cd ~/path/to/outlook-sync                           # 2. go to the project folder
uv sync                                             # 3. install
mkdir -p ~/.outlook-sync                            # 4. create the config
cp config.example.toml ~/.outlook-sync/config.toml
open -e ~/.outlook-sync/config.toml                 # 5. edit the config (see below), then save
uv run outlook-sync login                           # 6. sign in once (browser opens)
uv run outlook-sync run --dry-run                   # 7. preview, sends nothing
uv run outlook-sync run                             # 8. first real sync
uv run outlook-sync install-schedule                # 9. run every interval_minutes
```

Windows (PowerShell):
```powershell
powershell -ExecutionPolicy ByPass -c "irm https://astral.sh/uv/install.ps1 | iex"   # 1. then open a new terminal
cd C:\path\to\outlook-sync                                                          # 2.
uv sync                                                                             # 3.
New-Item -ItemType Directory -Force "$HOME\.outlook-sync"                           # 4.
Copy-Item config.example.toml "$HOME\.outlook-sync\config.toml"
notepad "$HOME\.outlook-sync\config.toml"                                           # 5. edit, then save
uv run outlook-sync login                                                           # 6.
uv run outlook-sync run --dry-run                                                   # 7.
uv run outlook-sync run                                                             # 8.
uv run outlook-sync install-schedule                                                # 9.
```

### Option B: without uv (Python 3.9+ and pip)

macOS (Terminal):
```bash
python3 --version                                   # 1. must be 3.9+ (else python.org)
cd ~/path/to/outlook-sync                           # 2. go to the project folder
python3 -m venv .venv                               # 3. create a virtual environment
source .venv/bin/activate                           # 4. activate it (again in every new terminal)
pip install -e .                                    # 5. install
mkdir -p ~/.outlook-sync                            # 6. create the config
cp config.example.toml ~/.outlook-sync/config.toml
open -e ~/.outlook-sync/config.toml                 # 7. edit the config (see below), then save
outlook-sync login                                  # 8. sign in once (browser opens)
outlook-sync run --dry-run                          # 9. preview, sends nothing
outlook-sync run                                    # 10. first real sync
outlook-sync install-schedule                       # 11. run every interval_minutes
```

Windows (PowerShell):
```powershell
py --version                                                      # 1. must be 3.9+ (else python.org, tick "Add to PATH")
cd C:\path\to\outlook-sync                                        # 2.
py -m venv .venv                                                  # 3.
.venv\Scripts\Activate.ps1                                        # 4. if blocked: Set-ExecutionPolicy -Scope CurrentUser RemoteSigned
pip install -e .                                                  # 5.
New-Item -ItemType Directory -Force "$HOME\.outlook-sync"         # 6.
Copy-Item config.example.toml "$HOME\.outlook-sync\config.toml"
notepad "$HOME\.outlook-sync\config.toml"                         # 7. edit, then save
outlook-sync login                                                # 8.
outlook-sync run --dry-run                                        # 9.
outlook-sync run                                                  # 10.
outlook-sync install-schedule                                     # 11.
```

### Config: what to edit
```toml
to = ["you@other-calendar.com"]   # your address(es) in the OTHER calendar(s)
browser_channel = "chrome"        # or "msedge"
window_days = 28                  # days ahead to mirror
interval_minutes = 15             # how often the schedule runs
```

### Notes
- **Other commands:**
  - `status`: check settings and sign-in.
  - `cleanup --dry-run` / `cleanup`: list or cancel all sent blockers. The next `run` re-creates them, so use `uninstall-schedule` first to stop.
  - `uninstall-schedule`: stop the background sync.
  - `-v run --dry-run`: counts per status.

  Run them with `uv run outlook-sync ...` (Option A) or `outlook-sync ...` (Option B).
- **Changing the interval:** edit the config, then run `install-schedule` again.
- **Config in another place:** `outlook-sync --config PATH <command>`.
- **Sign-in expired:** the run stops without sending anything and shows a notification. Run `login` again.
- **`uv run login` shows a `login:` prompt:** that's the system program. Press Ctrl+C and use `uv run outlook-sync login`.
- **"msedge is not found":** set `browser_channel = "chrome"` and save the file.
- Logs are in `~/.outlook-sync/logs/`. They hold times and counts only.

## How it talks to Outlook (backend `owa_json`)
There is no Graph, no COM and no EWS. Playwright opens your installed Edge/Chrome with a dedicated profile, only to **sign in**. The tool then makes the same JSON calls that Outlook on the web itself makes (`/owa/service.svc`: `FindItem`, `CreateItem`, `DeleteItem`), using that signed-in session. It clicks nothing and publishes nothing.

These calls are **undocumented** and can change. Every wire format lives in `src/outlook_sync/backends/owa_json/client.py`.

**First-run check (spike):** on each machine, run:
- `outlook-sync probe`: prints the *field names* (no values) of a calendar item. Check that `Start`, `End`, `IsOrganizer`, a status field (`FreeBusyType` or `LegacyFreeBusyStatus`) and a response field (`ResponseType` or `MyResponseType`) are present.
- `run --dry-run`: check the plan matches your calendar.
- One real `run` with a test meeting.

If a call fails, compare it with the requests the browser's DevTools Network tab shows for `service.svc`, and adjust `client.py`.

## Adding a backend (e.g. UI automation)
Implement the `CalendarBackend` protocol in `backends/base.py`:
- `list_events`
- `send_blocker`
- `cancel_blocker`
- `close`
- a `from_config(cfg)` classmethod

Then either add it to `BUILTIN` or set `backend = "your.module:YourBackend"` in the config. A UI-driving `owa_ui` backend (Playwright clicking through Outlook web) is the planned fallback if the JSON service becomes unusable.

## Development
```bash
uv run --extra dev pytest        # without uv: pip install -e ".[dev]" && python -m pytest
```
To try the tool without Outlook, use `backend = "fake"` with `fake_events_file = "events.json"`.

## Limitations
- Blockers are recognised by the tag in their subject. If you create a meeting yourself whose subject contains the tag, the tool treats it as a blocker. For backward compatibility, items you organised with exactly your `blocker_subject` (sent before tagging) count as blockers too.
- Every calendar must run a version that tags blockers, with the same `blocker_tag`; otherwise untagged blockers with a different subject are mirrored back.
- A moved meeting is handled as a cancel plus a new invite. This is by design: there is no update in place.
- Your tenant may block external invites or automated browsers.

## License
MIT © Milan Starcevic. See [LICENSE](LICENSE).
