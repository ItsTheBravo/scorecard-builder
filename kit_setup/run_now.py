"""Make the Client scorecards now, on this PC ("Run Client scorecards now.cmd" runs this): any day, any time.

"another command to run it now? I'd like for him to be able to generate reports at will".
1. checks nothing else is making them or refreshing the data, last week's decks are in Weeklies (this week's are made
   from them), and this PC reaches Field System and Power BI;
2. takes last week (the last complete Monday to Sunday). If it's already in Weeklies, asks first: make it again and
   replace it, make a practice copy (made, checked and emailed; Weeklies left as it is), or stop;
3. starts the Windows task "Client scorecards run now" (build_scorecards.py --now), hidden, as the Monday run: on the
   dashboard's data from today's refresh (refreshed first only if the dashboard hasn't refreshed today), the decks made
   and checked, saved to Weeklies (and the period decks when the week closes a period) and the PDFs emailed. The window
   can then be closed. Outlook is optional (13 November 2026): if it can't send the email, the summary is in the kit's
   logs (build_scorecards.summary_file) and the window says so.
It runs on any PC set up from the kit, whichever PC [runner] names for the Monday run.
"""
from __future__ import annotations

import datetime as dt
import os
import sys
from pathlib import Path

SETUP = Path(__file__).resolve().parent
BUILDER = SETUP.parent
sys.path.insert(0, str(BUILDER))


def say(text: str = "") -> None:
    print(text, flush=True)


def ask(prompt: str) -> str:
    try:
        return input(prompt).strip()
    except (EOFError, KeyboardInterrupt):
        return ""


def main() -> int:
    try:
        import build_scorecards as build
        import scorecard_config as config
    except Exception as error:  # noqa: BLE001 - not set up: the packages or the kit's files aren't there
        say(f"This PC isn't set up for the scorecards yet ({type(error).__name__}: {error}).")
        say('Double-click "Set up this PC.cmd" first, then this again.')
        return 1
    say(f"Client scorecards: make them now ({os.environ.get('USERNAME')} on {os.environ.get('COMPUTERNAME')}, "
        f"{dt.datetime.now():%a %d %b %H:%M})\n")
    end = config.last_complete_week_end()
    year, week, _ = end.isocalendar()
    if year != config.YEAR:
        say(f"Last week is W{week} {year}, but the scorecards are set up for {config.YEAR}: ask the product owner.")
        return 1
    label = f"W{week} (Monday {end - dt.timedelta(days=6):%d %b} to Sunday {end:%d %b})"
    # 1. Nothing else making them or refreshing the data, and last week's decks to start from
    running = build.lock_holder()
    if running:
        say(f"The scorecards are being made already ({running}). Their email comes when they're done.")
        return 1
    pulling = config.running_pull()
    if pulling:
        say(f"The dashboard's data is being refreshed right now ({pulling}). Try again when that's done, in about half "
            "an hour.")
        return 1
    previous = config.WEEKLIES / f"W{week - 1}"
    missing = [f"{name.format(w=week - 1)}.pptx" for name in build.DECKS.values()
               if not (previous / f"{name.format(w=week - 1)}.pptx").exists()]
    if missing:
        say(f"W{week}'s scorecards are made from W{week - 1}'s, and these aren't in Weeklies: {', '.join(missing)}. "
            "Ask the product owner.")
        return 1
    # 2. This PC reaches what the run needs
    say("Checking the Field System database (the company network or VPN)...")
    sys.path.insert(0, str(config.TOOLS))
    try:
        import extract_field_system

        extract_field_system.connect().close()
    except Exception:  # noqa: BLE001
        say("Can't reach the Field System database: connect to the VPN (or the company network), then try again.")
        return 1
    say("Checking the Power BI sign-in...")
    try:
        import auth

        auth.get_token()
    except Exception:  # noqa: BLE001
        say('Power BI needs you to sign in again: double-click "Set up this PC.cmd", then this again.')
        return 1
    try:
        period = config.period_ending(week)
    except Exception:  # noqa: BLE001 - the calendar unread: the build itself says what it found
        period = None
    refreshed = build.refreshed_today()
    say(f"The dashboard's data was refreshed today at {refreshed:%H:%M}, so it uses that." if refreshed else
        "The dashboard hasn't been refreshed today, so the data is refreshed first (about 30 minutes more).")
    # 3. Last week, and what to do if it's already in Weeklies
    published = [config.WEEKLIES / f"W{week}" / f"{name.format(w=week)}.pptx" for name in build.DECKS.values()]
    extra: list[str] = []
    if all(p.exists() for p in published):
        saved = dt.datetime.fromtimestamp(max(p.stat().st_mtime for p in published))
        say(f"\n{label} is already in Weeklies (saved {saved:%a %d %b %H:%M}).")
        say("  1  Make it again and replace it in Weeklies"
            + (f" (and the P{period['number']} decks in Periods)" if period else ""))
        say("  2  Make a practice copy: made, checked and emailed, Weeklies left as it is")
        say("  3  Stop")
        choice = ask("Type 1, 2 or 3 and press Enter: ")
        if choice == "2":
            extra, period = ["--dry-run", "--email", "--skip-period"], None
        elif choice != "1":
            say("Stopped: nothing was made.")
            return 0
    # 4. Start it in the background, as the Monday run
    state = build.now_task(extra)
    if state != "Running":
        say(f"It didn't start (the task said: {state}). Ask the product owner; the log is {build.LOG}")
        return 1
    say(f"\nStarted: {'a practice copy of ' if extra else ''}{label}.")
    say("It runs in the background: " + ("" if refreshed else "the dashboard's data is refreshed first, then ")
        + "the Impulse and Grocery scorecards are made and checked"
        + (f", then the P{period['number']} period decks" if period else "") + ".")
    minutes = 25 + (0 if refreshed else 30) + (30 if period else 0)
    length = f"{minutes} minutes" if minutes < 45 else "an hour" if minutes < 75 else "an hour and a half"
    to = config.email_to()
    if extra:
        say(f"About {length}. The practice copy is made and checked in this PC's build folder, {config.STAGING / f'W{week}'}"
            + (f", and emailed to {to} when it's done." if to else ".") + " Weeklies is left as it is.")
    else:
        say(f"About {length}. They're saved in Weeklies\\W{week}"
            + (f" and Periods\\Period {period['number']}" if period else "")
            + (f", and emailed to {to} when it's done." if to else "."))
    say(f"If Outlook can't send the email (it's optional), the summary is saved in:\n  {build.summary_file(week, bool(extra))}")
    say("\nYou can close this window.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
