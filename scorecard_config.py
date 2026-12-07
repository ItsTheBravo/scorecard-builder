"""Which week and period a scorecard build is for, the build's folders, and the choices in scorecard_settings.toml.

The week is the dashboard's reporting week: the latest complete Monday-Sunday week in the published model
(dim_ReportingWeek), the week the deck scripts used to have typed in by hand. SCORECARD_WEEK overrides it, e.g.
SCORECARD_WEEK=43 to rebuild W43. build_scorecards.py sets SCORECARD_WEEK for every step, so the model is asked once.
"""
from __future__ import annotations

import datetime as dt
import os
import re
import sys
import tomllib
from functools import lru_cache
from pathlib import Path

HERE = Path(__file__).resolve().parent


def _first(*candidates: Path) -> Path:
    return next((p for p in candidates if p.exists()), candidates[-1])


# The other projects the build uses sit beside this folder in the Scorecard Builder kit on the shared team site, the copy any
# PC runs (11 November 2026: so a colleague can run it while the product owner is away); the product owner's own copies are the fallback.
KIT = HERE.parent
TOOLS = KIT / "ROI Distribution Model" / "tools"   # beside Scorecard_Builder in both layouts
APP = _first(KIT / "streamlit-semantic-dashboard", Path.home() / "Local" / "Client" / "streamlit-semantic-dashboard")
XGS = _first(KIT / "XGS", Path.home() / "Local" / "Client" / "XGS")
OFFLICENCE_REFRESH = XGS / "Client_brandd_OffLicence_refresh" / "refresh_brandd_offlicence.py"
# The XGS Distribution Scorecard: its own build, checks and SOP; the period step builds its period edition.
XGS_BUILD = XGS / "XGS_Distribution_Scorecard" / "build_xgs_scorecard.py"
# Jordan Lee's XGS Brand Ambassador Scorecard and KPI workbook: its own build, checks and SOP; built with the period decks
# ("a new period scorecard similar to the other 5 we do for periods").
BA_BUILD = XGS / "XGS_BA_Scorecard" / "build_ba_scorecard.py"
# Reporting on the shared team site: the kit sits in it; the product owner's own copy finds it in his sync folder.
REPORTING = (KIT.parent if (KIT.parent / "Weeklies").exists()
             else Path.home() / "Company" / "BI Team - Documents" / "General" / "Vendor" / "Reporting")
WEEKLIES = REPORTING / "Weeklies"
PERIODS = REPORTING / "Periods"
FRAMES = HERE / "frames"
# Builds and checks happen here first (outside OneDrive: the Impulse deck alone is about 120 MB); only checked decks are
# copied to Weeklies.
STAGING = Path(os.environ.get("SCORECARD_STAGING", Path.home() / "Local" / "Client" / "Scorecard_Builder_output"))
LOGS = HERE / "logs"
# The settings every copy reads (the campaign, photos, email, [runner] and [pull]): the kit's on the shared team site when it is
# there, so every PC builds with the same choices; this folder's own file otherwise.
KIT_SETTINGS = REPORTING / "Scorecard Builder" / "Scorecard_Builder" / "scorecard_settings.toml"
SETTINGS_FILE = KIT_SETTINGS if KIT_SETTINGS.exists() else HERE / "scorecard_settings.toml"
# The deck scripts label weeks and name files for one year (e.g. "W44 2026"); a new year needs them checked first.
YEAR = 2026


@lru_cache(maxsize=1)
def settings() -> dict:
    with SETTINGS_FILE.open("rb") as fh:
        return tomllib.load(fh)


# What differs from one PC to another, written by the kit's setup: %LOCALAPPDATA%\ClientScorecards\machine.toml.
MACHINE_FILE = Path(os.environ.get("LOCALAPPDATA", Path.home() / "AppData" / "Local")) / "ClientScorecards" / "machine.toml"
MACHINE = tomllib.loads(MACHINE_FILE.read_text(encoding="utf-8")) if MACHINE_FILE.exists() else {}
# The morning pull's folder, which the dashboard's dataflow, the Shelf Space Model and the BrandX Rep KPIs read:
# [pull] location "share" is its copy on the shared team site, beside the kit, so another PC can run the pull while
# the product owner is away (11 November 2026); anything else is Data\Pull in the product owner's OneDrive (on another PC, its shortcut
# to it, as the setup found it). Only tools\pull_location.py changes it: it moves the readers too.
PULL_LOCATION = "share" if str(settings().get("pull", {}).get("location", "")).strip().lower() == "share" else "onedrive"
SHARE_PULL = REPORTING / "Scorecard Builder" / "ROI Distribution Model" / "Data" / "Pull"
ONEDRIVE_PULL = Path(MACHINE["pull_folder"]) if MACHINE.get("pull_folder") else (
    Path.home() / "OneDrive - Company" / "Documents" / "Client" / "ROI Distribution Model" / "Data" / "Pull")
PULL_FOLDER = SHARE_PULL if PULL_LOCATION == "share" else ONEDRIVE_PULL
PULL_LOG = PULL_FOLDER / "pull_log.txt"


def pull_folder(location: str) -> Path:
    return SHARE_PULL if location == "share" else ONEDRIVE_PULL


def pid_alive(pid: int) -> bool:
    import ctypes

    handle = ctypes.windll.kernel32.OpenProcess(0x1000, False, pid)   # PROCESS_QUERY_LIMITED_INFORMATION
    if not handle:
        return False
    code = ctypes.c_ulong()
    ctypes.windll.kernel32.GetExitCodeProcess(handle, ctypes.byref(code))
    ctypes.windll.kernel32.CloseHandle(handle)
    return code.value == 259   # STILL_ACTIVE


def running_pull(hours: float = 8) -> str | None:
    """The morning pull running now, from its log: "run 952ab07a on PC-NAME since Thu 12 Nov 08:54", else None.
    A run counts until it logs its end (finished, failed or stopped), for at most `hours` (the pull task's limit); on this
    PC only while its process is alive (the "started" line names it, from 12 November 2026). So a pull made by hand (Run
    Client scorecards now) and the 07:00 one never run at once."""
    if not PULL_LOG.exists():
        return None
    runs: dict[str, tuple[dt.datetime, str | None, str | None]] = {}
    pattern = re.compile(r"^(\d{4}-\d\d-\d\d \d\d:\d\d:\d\d)  run (\w+) (started|finished|failed|stopped)(?: \(pid (\d+) on (\S+)\))?")
    for line in PULL_LOG.read_text(encoding="utf-8", errors="replace").splitlines()[-500:]:
        match = pattern.match(line)
        if not match:
            continue
        when, run, what, pid, pc = match.groups()
        if what == "started":
            runs[run] = (dt.datetime.strptime(when, "%Y-%m-%d %H:%M:%S"), pid, pc)
        else:
            runs.pop(run, None)
    here = os.environ.get("COMPUTERNAME", "").lower()
    for run, (started, pid, pc) in runs.items():
        if dt.datetime.now() - started >= dt.timedelta(hours=hours):
            continue
        if pid and pc and pc.lower() == here and not pid_alive(int(pid)):
            continue
        return f"run {run}{f' on {pc}' if pc else ''} since {started:%a %d %b %H:%M}"
    return None


def runner() -> str | None:
    """The Windows account whose PC runs the automatic morning pull and Monday build ([runner] user), or None for any PC.

    One PC at a time, or both would pull, build and email (11 November 2026: a colleague's PC takes over while
    the product owner is on leave)."""
    return str(settings().get("runner", {}).get("user", "")).strip() or None


def is_runner() -> bool:
    who = runner()
    return who is None or who.lower() == os.environ.get("USERNAME", "").lower()


def dax(query: str):
    """DAX on the published dashboard model (tools\\reconcile_with_streamlit.py, REST with tools\\auth.py's sign-in)."""
    sys.path.insert(0, str(TOOLS))
    from reconcile_with_streamlit import dax as run

    return run(0, query)


def as_date(text: str) -> dt.date:
    return dt.datetime.strptime(text[:10], "%m/%d/%Y").date()


def reporting_week() -> tuple[dt.date, dt.datetime]:
    """(Sunday that ends the dashboard's reporting week, when the model was refreshed), from the published model."""
    row = dax("EVALUATE ROW(\"end\", MAX('dim_ReportingWeek'[Reporting Week End]), \"refreshed\", MAX('dim_ReportingWeek'[Refreshed]))")
    return as_date(row.iloc[0]["end"]), dt.datetime.strptime(row.iloc[0]["refreshed"], "%m/%d/%Y %H:%M:%S")


def last_complete_week_end(today: dt.date | None = None) -> dt.date:
    today = today or dt.date.today()
    return today - dt.timedelta(days=today.isoweekday())


@lru_cache(maxsize=1)
def week() -> int:
    override = os.environ.get("SCORECARD_WEEK", "").strip()
    if override:
        return int(override)
    end, _ = reporting_week()
    year, number, _ = end.isocalendar()
    if year != YEAR:
        raise SystemExit(f"The reporting week is W{number} {year}; the deck scripts are written for {YEAR} (YEAR in scorecard_config.py)")
    return number


def week_start(number: int) -> dt.date:
    return dt.date.fromisocalendar(YEAR, number, 1)


def wc_date(number: int) -> str:
    """The decks' 'WC dd/mm/yyyy' date: the Monday that starts the week."""
    return week_start(number).strftime("%d/%m/%Y")


def activation_campaign() -> tuple[str, dict[str, str]]:
    """(campaign name, {Field System POS item code: slide type}) for the Impulse Activations slide."""
    section = settings()["activations"]
    return section["campaign"], dict(section["types"])


def restate_groups() -> dict[str, tuple[str, ...]]:
    return {channel: tuple(groups) for channel, groups in settings().get("restate", {}).items() if groups}


def invalid_share_captures() -> dict[str, str]:
    """The app's captures confirmed invalid and left out of Space (sql_source.INVALID_SHARE_CAPTURES: id -> description)."""
    text = (APP / "sql_source.py").read_text(encoding="utf-8")
    block = re.search(r"^INVALID_SHARE_CAPTURES\s*=\s*\{(.*?)^\}", text, flags=re.M | re.S)
    return dict(re.findall(r'^\s*"([^"]+)":\s*"([^"]*)"', block.group(1), flags=re.M)) if block else {}


def space_note(number: int) -> str | None:
    """The note under the Space figures. 'auto': one when an invalid capture left out of Space was keyed in the week
    (its description ends with the visit date, e.g. '..., 21 Oct 2026'); otherwise the settings' text, or none."""
    choice = str(settings().get("space_note", {}).get("text", "auto")).strip()
    if choice.lower() == "none":
        return None
    if choice.lower() != "auto":
        return choice
    start = week_start(number)
    found = []
    for description in invalid_share_captures().values():
        match = re.search(r",\s*(\d{1,2} \w{3} \d{4})\s*$", description)
        if match and start <= dt.datetime.strptime(match.group(1), "%d %b %Y").date() <= start + dt.timedelta(days=6):
            found.append(re.split(r" at ", description[:match.start()])[0])
    if not found:
        return None
    if len(found) == 1:
        return f"Space excludes one invalid capture ({found[0]} at one store)"
    return f"Space excludes {len(found)} invalid captures"


def photo_mode() -> str:
    return str(settings().get("photos", {}).get("mode", "auto")).strip().lower()


def email_to() -> str | None:
    return settings().get("email", {}).get("to") or None


@lru_cache(maxsize=1)
def client_periods() -> list[dict]:
    """Every Client period in the dashboard's calendar: number, year, first day (a Monday) and closing Sunday."""
    frame = dax("EVALUATE SUMMARIZECOLUMNS('dim_Calendar'[Client PeriodnYear], 'dim_Calendar'[Client Period Number], "
                "\"first\", MIN('dim_Calendar'[Date]), \"end\", MAX('dim_Calendar'[Client Period End]))")
    frame.columns = ["key", "number", "first", "end"]
    return sorted(({"year": int(float(r.key)) // 100, "number": int(float(r.number)), "start": as_date(r.first), "end": as_date(r.end)}
                   for r in frame.itertuples()), key=lambda p: (p["year"], p["number"]))


def period_ending(number: int) -> dict | None:
    """The Client period whose closing Sunday is in ISO week `number` of YEAR, with the week its previous period ended."""
    periods = [p for p in client_periods() if p["year"] == YEAR]
    for i, p in enumerate(periods):
        if p["end"].isocalendar()[:2] == (YEAR, number):
            if i == 0:
                raise SystemExit(f"P{p['number']} {YEAR} follows a period of the previous year: the period scripts are written for {YEAR}")
            return {**p, "prev_end_week": periods[i - 1]["end"].isocalendar()[1], "prev_end": periods[i - 1]["end"]}
    return None


SHARE_MODEL = "Shelf Space Model"   # Space for the period decks (Share of Space left the dashboard on 27 October 2026)


def share_dax(query: str):
    """DAX on the published Share of Shelf model (REST, tools\\auth.py's sign-in), same output shape as dax()."""
    sys.path.insert(0, str(TOOLS))
    import reconcile_with_streamlit as r

    model, r.SERVICE_MODEL = r.SERVICE_MODEL, SHARE_MODEL
    try:
        return r.service_dax(query)
    finally:
        r.SERVICE_MODEL = model


def share_refreshed() -> tuple[str, dt.datetime | None]:
    """The Share of Shelf model's last refresh in the service: its status and when it ended (local time). Since 2 November
    2026 it refreshes in the service after the dashboard each morning (tools\\pull_field_system.py)."""
    sys.path.insert(0, str(TOOLS))
    import auth
    import reconcile_with_streamlit as r
    import requests

    headers = {"Authorization": f"Bearer {auth.get_token()}"}
    base = f"https://api.powerbi.com/v1.0/myorg/groups/{r.SERVICE_WORKSPACE_ID}"
    models = requests.get(f"{base}/datasets", headers=headers, timeout=60).json()["value"]
    model_id = next(m["id"] for m in models if m["name"] == SHARE_MODEL)
    runs = requests.get(f"{base}/datasets/{model_id}/refreshes?$top=1", headers=headers, timeout=60).json().get("value", [])
    if not runs:
        return "never refreshed", None
    end = runs[0].get("endTime")
    return runs[0].get("status", "?"), dt.datetime.fromisoformat(end.replace("Z", "+00:00")).astimezone() if end else None


if __name__ == "__main__":
    end, refreshed = reporting_week()
    number = week()
    print(f"reporting week ends {end:%a %d %b %Y} (model refreshed {refreshed:%d %b %H:%M} UTC) -> W{number}, "
          f"previous W{number - 1}, WC {wc_date(number)}; last complete week ends {last_complete_week_end():%d %b}")
    print("campaign:", activation_campaign())
    print("space note:", space_note(number))
    print("restate:", restate_groups(), "| photos:", photo_mode(), "| email:", email_to())
