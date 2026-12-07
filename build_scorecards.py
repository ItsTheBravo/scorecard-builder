"""Build the Client weekly scorecards unattended: the Monday routine, checked, published to Weeklies and emailed.

Run by the Windows task "Client scorecards build" (Mondays 07:30, hidden; `--install-task` registers it), or by hand:
  py -3 build_scorecards.py                 this week's decks, once the dashboard has refreshed today
  py -3 build_scorecards.py --week 44       rebuild W44 now (no waiting; replaces W44 in Weeklies)
  py -3 build_scorecards.py --week 45 --skip-period   rebuild a period's last week without rebuilding the period decks
  py -3 build_scorecards.py --dry-run       build and check in the staging folder only: no BRANDD deploy, no publish,
                                            no email (add --email to send the summary anyway)
  py -3 build_scorecards.py --email-only 44 email W44's summary and its weekly PDFs again (no build)
  py -3 build_scorecards.py --xgs-only 45   build only the XGS scorecard of the period W45 closes and publish it to
                                            Periods\\Period <n> (no email)
  py -3 build_scorecards.py --install-task  register the Monday task
  py -3 build_scorecards.py --now           make last week's scorecards now, on this PC (whichever PC [runner] names):
                                            on the dashboard's data from today's refresh (refreshed first only when the
                                            dashboard hasn't refreshed today), built, checked, published to Weeklies
                                            (replacing that week if it's there) and emailed. "Run Client scorecards
                                            now.cmd" in the kit starts it hidden, after asking before it replaces a week
                                           
  py -3 build_scorecards.py --now --dry-run --email --skip-period   a practice copy: the same, but Weeklies left as it is
  --email-to <address>                      send the summary there instead of to [email] (e.g. to test)

Steps, each logged to logs\\build_log.txt with its full output in logs\\W<nn>_<step>.txt; a failed step stops the run
and the email names it:
  1. wait until the published dashboard model has refreshed today (the morning pull), up to 6 hours;
  2. the week: the dashboard's reporting week, which must be the last complete Monday-Sunday week;
  3. the Off Licence BRANDD report's weekly snapshot (refresh_brandd_offlicence.py --deploy);
  4. inputs: fetch_brandd.py, fetch_placements.py --photos <nn>, fetch_eposfeed.py, dump_frames.py for both channels;
  5. the activation photos: pick_photos.py (a hand-made chosen.txt wins);
  6. both decks built in the staging folder from last week's in Weeklies, and their PDFs (PowerPoint, no window);
  7. checks: audit_weekly_deck.py --dashboard (every Distribution figure against the dashboard; any difference stops
     publishing), check_sources.py and data_checks.py (findings reported, never blocking);
  8. publish: decks and PDFs copied to Weeklies\\W<nn>;
  9. when the week closes a Client period: the period decks (period_deck_update.py: the Impulse master, Grocery, then
     the WHS and RetailerD decks from the master; no Generics deck from 11 November 2026), the XGS Distribution
     Scorecard's period edition (build_xgs_scorecard.py --period, its own build, checks and SOP; XGS isn't weekly, once a month with the periods) and Jordan Lee's XGS Brand Ambassador Scorecard and KPI
     workbook (build_ba_scorecard.py, its own build, checks and SOP; 12 November 2026), with their PDFs, copied to
     Periods\\Period <n>;
  10. the summary saved in logs\\W<nn>_summary.txt (and beside the staged decks) and emailed with the PDFs attached
      (scorecard_settings.toml [email]), each email sent by a process of its own given 15 minutes. Outlook is optional
      (13 November 2026): if it can't send, or doesn't answer, the run still stands, the log says where the summary is,
      and --email-only <nn> emails it once Outlook works.
"""
from __future__ import annotations

import argparse
import datetime as dt
import html
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
import traceback
from pathlib import Path

try:  # this process too may be inspected (pythonw.exe under the task)
    import truststore

    truststore.inject_into_ssl()
except Exception:  # noqa: BLE001
    pass

import requests  # noqa: E402

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import scorecard_config as config  # noqa: E402

TASK_NAME = "Client scorecards build"
NOW_TASK = "Client scorecards run now"   # on demand: Run Client scorecards now.cmd (now_task)
PYTHON = Path(sys.executable).with_name("python.exe")   # steps run in python.exe without a window, under pythonw too
NO_WINDOW = 0x08000000
LOG = config.LOGS / "build_log.txt"
LOCK = config.LOGS / "build.lock"
DECKS = {"Impulse": "Client_Impulse_Scorecard_W{w}", "Grocery": "Client_Grocery_Scorecard_W{w}"}
# The period decks (period_deck_update.py): the Impulse master, Grocery, and the badge decks made from the master
PERIOD_DECKS = ("Impulse", "Grocery")
BADGE_DECKS = ("Impulse-WHS", "Impulse-RetailerD")   # no Generics deck from 11 November 2026 (the product owner)
XGS_DECK = "Client_XGS_Distribution_Scorecard_P{p}"   # the XGS Distribution Scorecard's period edition
BA_DECK = "Client_XGS_Brand_Ambassador_Scorecard_P{p}"   # Jordan Lee's XGS Brand Ambassador Scorecard (12 November 2026)
WORKSPACE_ID = "00000000-0000-0000-0000-000000000000"   # AgencyIRE - Client
MODEL_NAME = "ROI Distribution Model"
PBI = "https://api.powerbi.com/v1.0/myorg"
KEEP_PHOTO_WEEKS = 6
# Outlook turns a call away while another program is using it (RPC_E_CALL_REJECTED, RPC_E_SERVERCALL_RETRYLATER): the
# W45 summary went unsent on 10 November 2026 that way. The email is tried again after these waits (seconds).
OUTLOOK_BUSY = (-2147418111, -2147417846)
OUTLOOK_WAITS = (15, 30, 60, 120, 300)
# An email's PDFs at most: a period's Monday has the two weekly PDFs and six period ones, about 27 MB, more than one email
# should carry (P11's 12 MB went through), so the rest follow in emails of their own (10 November 2026).
EMAIL_ATTACHMENT_MB = 15
# After Send, the email is looked for in Outlook's Outbox every 10 seconds, this many times: still there, Outlook can't
# reach the server (Outlook cannot reach the server) and it goes when Outlook next connects, so the log says so
# rather than "emailed".
OUTBOX_CHECKS = 18
# One email's time limit (email()): Outlook busy is tried again for about nine minutes, then the Outbox looked at for three
EMAIL_MINUTES = 15


class StepFailed(Exception):
    def __init__(self, step: str, detail: str):
        super().__init__(f"{step}: {detail}")
        self.step, self.detail = step, detail


class Build:
    def __init__(self, week: int | None, dry_run: bool, skip_period: bool = False, now: bool = False):
        self.week, self.dry_run, self.skip_period, self.now = week, dry_run, skip_period, now
        self.started = dt.datetime.now()
        self.sections: dict[str, list[str]] = {"Distribution (from the dashboard)": [], "Checks": [], "This week's updates": []}
        self.warnings: list[str] = []
        self.published: list[Path] = []
        self.status = "running"

    def add(self, section: str, line: str) -> None:
        self.sections.setdefault(section, []).append(line)


def log(message: str) -> None:
    line = f"{dt.datetime.now():%Y-%m-%d %H:%M:%S}  {message}"
    if sys.stdout:
        print(line, flush=True)
    config.LOGS.mkdir(exist_ok=True)
    with LOG.open("a", encoding="utf-8") as fh:
        fh.write(line + "\n")


def pbi_headers() -> dict:
    sys.path.insert(0, str(config.TOOLS))
    import auth  # tools\auth.py: the cached sign-in, silently

    return {"Authorization": f"Bearer {auth.get_token()}"}


def step(build: Build, name: str, script: Path, *args, cwd: Path = HERE, timeout: int = 3600,
         env_extra: dict | None = None, fatal: bool = True) -> str:
    env = os.environ.copy()
    env.update({"PYTHONIOENCODING": "utf-8", "SCORECARD_WEEK": str(build.week),
                "PYTHONPATH": os.pathsep.join(p for p in (str(HERE / "_boot"), env.get("PYTHONPATH", "")) if p)})
    env.update(env_extra or {})
    started = time.time()
    log(f"{name}: started")
    try:
        result = subprocess.run([str(PYTHON), str(script), *map(str, args)], cwd=cwd, env=env, capture_output=True, text=True,
                                encoding="utf-8", errors="replace", timeout=timeout, creationflags=NO_WINDOW)
        output, code = (result.stdout or "") + (result.stderr or ""), result.returncode
    except subprocess.TimeoutExpired as expired:
        output, code = f"{expired.stdout or ''}{expired.stderr or ''}\nstopped after {timeout // 60} minutes", -1
    slug = re.sub(r"[^a-z0-9]+", "_", name.lower()).strip("_")
    (config.LOGS / f"W{build.week}_{slug}.txt").write_text(output, encoding="utf-8")
    log(f"{name}: {'done' if code == 0 else f'FAILED (exit {code})'} in {time.time() - started:.0f}s")
    if code != 0:
        tail = " | ".join(line.strip() for line in output.strip().splitlines()[-4:])[-600:]
        if fatal:
            raise StepFailed(name, tail or f"exit {code}")
        build.warnings.append(f"{name} failed: {tail}")
    return output


def last_model_refresh() -> tuple[str, dt.datetime | None]:
    headers = pbi_headers()

    def get(url: str) -> list:
        response = requests.get(url, headers=headers, timeout=60)
        if not response.ok:
            raise RuntimeError(f"Power BI answered HTTP {response.status_code}: {response.text[:160]}")
        return response.json().get("value", [])

    model_id = next(m["id"] for m in get(f"{PBI}/groups/{WORKSPACE_ID}/datasets") if m["name"] == MODEL_NAME)
    runs = get(f"{PBI}/groups/{WORKSPACE_ID}/datasets/{model_id}/refreshes?$top=1")
    if not runs:
        return "never refreshed", None
    end = runs[0].get("endTime")
    return runs[0].get("status", "?"), dt.datetime.fromisoformat(end.replace("Z", "+00:00")).astimezone() if end else None


def refreshed_today() -> dt.datetime | None:
    """When the dashboard model last completed a refresh, if that was today; else None (not today, or not read)."""
    try:
        status, ended = last_model_refresh()
    except Exception:  # noqa: BLE001 - unread counts as not refreshed: the data is then refreshed, the safe way round
        return None
    return ended if status == "Completed" and ended and ended.date() == dt.date.today() else None


def morning_pull() -> str | None:
    """How today's morning pull ended, from its log (e.g. "run 59ae033c failed: OperationalError(...)"); None if it hasn't."""
    path = config.PULL_LOG
    if not path.exists():
        return None
    today = f"{dt.date.today():%Y-%m-%d}"
    ends = [line for line in path.read_text(encoding="utf-8", errors="replace").splitlines()
            if line.startswith(today) and re.search(r"  run \w+ (finished|failed|stopped)", line)]
    return f"{ends[-1][11:16]} {ends[-1][21:].strip()}"[:300] if ends else None


def wait_for_refresh(hours: float) -> None:
    deadline = time.time() + hours * 3600
    while True:
        try:
            status, ended = last_model_refresh()
        except Exception as error:  # noqa: BLE001 - a bad answer from Power BI is checked again, not fatal (9 November 2026)
            status, ended = f"not read ({type(error).__name__}: {str(error)[:200]})", None
        if status == "Completed" and ended and ended.date() == dt.date.today():
            log(f"dashboard model refreshed today, {ended:%H:%M}")
            return
        pull = morning_pull()
        if time.time() > deadline:
            raise StepFailed("Waiting for the dashboard",
                             f"no completed refresh today after {hours:g} hours (last: {status}{f' {ended:%d %b %H:%M}' if ended else ''}); "
                             + (f"the morning pull: {pull}" if pull else "the morning pull hasn't finished (Data\\Pull\\pull_log.txt)"))
        log(f"dashboard not refreshed today yet (last: {status}{f' {ended:%d %b %H:%M}' if ended else ''}"
            f"{f'; morning pull: {pull[:160]}' if pull else ''}); checking again in 5 minutes")
        time.sleep(300)


pid_alive = config.pid_alive


def lock_holder() -> str | None:
    """Where and since when the build holding logs\\build.lock is running ("PC-NAME, since 2026-11-16 07:30"), or
    None. The lock names its PC: the kit's logs folder is shared, and another PC's process can't be checked, so its lock
    counts for 10 hours (the task's limit)."""
    if not LOCK.exists():
        return None
    holder = LOCK.read_text(encoding="utf-8").split()   # pid, date, time and, since 11 November 2026, the PC
    if not holder or not holder[0].isdigit():
        return None
    here = os.environ.get("COMPUTERNAME", "")
    pc = holder[3] if len(holder) > 3 else here
    running = pid_alive(int(holder[0])) if pc.lower() == here.lower() else time.time() - LOCK.stat().st_mtime < 10 * 3600
    return f"{pc}, since {' '.join(holder[1:3])}" if running else None


def lock() -> bool:
    """Take logs\\build.lock; False while another build that is still running holds it (lock_holder)."""
    config.LOGS.mkdir(exist_ok=True)
    if lock_holder():
        return False
    LOCK.write_text(f"{os.getpid()} {dt.datetime.now():%Y-%m-%d %H:%M} {os.environ.get('COMPUTERNAME', '')}", encoding="utf-8")
    return True


def tier_facts(build: Build) -> None:
    """Headline tiers, this week and last, straight from the dashboard."""
    import dashboard_source

    for channel, label in (("Convenience", "Impulse"), ("Grocery", "Grocery")):
        frame = dashboard_source.rows(channel, [build.week - 1, build.week], groups=("distribution_tier_trend",))
        frame = frame[frame["chart_group"].eq("distribution_tier_trend")]
        for fascia, group in frame.groupby(frame["fascia"].fillna("")):
            now = group[group["period"].str.startswith(f"W{build.week} ")].set_index("tier")["value"]
            then = group[group["period"].str.startswith(f"W{build.week - 1} ")].set_index("tier")["value"]
            parts = []
            for tier in ("Tier 1", "Tier 2", "Tier 3"):
                if tier in now:
                    move = f" ({100 * (now[tier] - then[tier]):+.1f})" if tier in then else ""
                    parts.append(f"{tier.replace('Tier ', 'T')} {100 * now[tier]:.1f}{move}")
            build.add("Distribution (from the dashboard)", f"{label} {fascia.title()}".strip() + ": " + ", ".join(parts))


def placement_check(build: Build) -> None:
    data = json.loads((HERE / "placements_weekly.json").read_text(encoding="utf-8"))
    if not data.get("activations", {}).get(f"W{build.week}"):
        build.warnings.append(f"No {data.get('campaign')} installs in W{build.week}: if the campaign has ended, set the new "
                              "one under [activations] in scorecard_settings.toml and rebuild (--week).")


def photo_stores(week: int, files: list[str]) -> str:
    """The stores behind the collage's photo files (photos.csv), e.g. 'RetailerC Fermoy, BANNERQ Daingean, ...'."""
    catalogue = HERE / "activation_photos" / f"W{week}" / "photos.csv"
    stores = {}
    if catalogue.exists():
        import pandas as pd

        stores = dict(pd.read_csv(catalogue)[["file", "store"]].itertuples(index=False))
    def name(store) -> str:
        words = str(store).split(",")[0].strip().title().split()
        return " ".join(w.upper() if w.upper() in ("BANNERQ", "RetailerD", "WHS", "CW", "N7") else w for w in words)

    return ", ".join(name(stores.get(f, f)) for f in files)


def period_closed(build: Build) -> dict | None:
    """The Client period this week closes (its Sunday ends the period), else None."""
    return config.period_ending(build.week)


def wait_for_share(period: dict, minutes: int = 90) -> str | None:
    """Period Space comes from the Shelf Space Model, which the morning pull refreshes after the dashboard (2 November
    2026): wait for a completed refresh after the period's closing Sunday. Returns what to look at if there's none."""
    deadline = time.time() + minutes * 60
    while True:
        status, ended = config.share_refreshed()
        if status == "Completed" and ended and ended.date() > period["end"]:
            log(f"{config.SHARE_MODEL} refreshed {ended:%d %b %H:%M}")
            return None
        if time.time() > deadline:
            return (f"{config.SHARE_MODEL} hasn't refreshed since P{period['number']} ended (last: {status}"
                    f"{f' {ended:%d %b %H:%M}' if ended else ''}), so the period decks weren't built: run "
                    f"tools\\build_share_service_model.py --refresh, then the period decks (the SOP's section 6)")
        log(f"{config.SHARE_MODEL} not refreshed since P{period['number']} ended (last: {status}); checking again in 5 minutes")
        time.sleep(300)


def build_period(build: Build, period: dict) -> None:
    """The period's decks, the Monday it closes, in the staging folder with their PDFs, then copied to Periods\\Period <n>:
    the XGS scorecard's period edition, last period's Impulse master and Grocery deck rolled forward (period_deck_update.py)
    and the WHS and RetailerD decks made from the new master. A failure here doesn't
    stop the weekly decks, and whatever was built is published."""
    target_staging = config.STAGING / "Periods" / f"Period {period['number']}"
    shutil.rmtree(target_staging, ignore_errors=True)
    target_staging.mkdir(parents=True)
    # XGS once a month, with the periods: after the BRANDD snapshot, so its BRANDD pages match
    xgs = build_xgs(build, target_staging / "XGS", period)
    ba = build_ba(build, target_staging / "BA", period)
    decks: list[Path] = []
    waiting = wait_for_share(period)
    if waiting:
        build.warnings.append(waiting)
    else:
        decks = period_decks(build, period, target_staging)
    publish_period(build, period, decks + xgs + ba)


def period_decks(build: Build, period: dict, target_staging: Path) -> list[Path]:
    number = period["number"]
    section = f"Period decks (P{number})"
    staging = {"PERIODS_OUT": str(target_staging.parent)}
    try:
        step(build, f"P{number} POS activations", HERE / "fetch_pos_activations.py")
        output = step(build, f"P{number} decks", HERE / "period_deck_update.py", "impulse", "grocery", env_extra=staging,
                      timeout=3600)
    except StepFailed as failed:
        build.warnings.append(f"P{number} decks not built: {failed.detail}")
        return []
    decks = [target_staging / f"Client-{deck}-P{number}.pptx" for deck in PERIOD_DECKS]
    try:   # the badge decks need the master; if they fail, the master and Grocery still go out
        output += step(build, f"P{number} badge decks", HERE / "period_deck_update.py", "groups", env_extra=staging,
                       timeout=3600)
        decks += [target_staging / f"Client-{deck}-P{number}.pptx" for deck in BADGE_DECKS]
    except StepFailed as failed:
        build.warnings.append(f"P{number} WHS and RetailerD decks not built: {failed.detail}")
    for line in output.splitlines():
        line = line.strip()
        if line.startswith(("Summary:", "Distribution (total", "Coverage (dashboard", "Restated", "Stores audited")):
            build.add(section, line)
        elif line.startswith("! "):
            build.warnings.append(f"P{number}: {line[2:]}")
    step(build, f"P{number} PDFs", HERE / "export_pdf.py", *decks, timeout=3600, fatal=False)
    return decks


def publish_period(build: Build, period: dict, decks: list[Path]) -> None:
    number = period["number"]
    section = f"Period decks (P{number})"
    if not decks:
        return
    if build.dry_run:
        build.add(section, f"built in {config.STAGING / 'Periods' / f'Period {number}'} (dry run)")
        return
    target = config.PERIODS / f"Period {number}"
    target.mkdir(parents=True, exist_ok=True)
    for deck in decks:
        for source in (deck, deck.with_suffix(".pdf")):
            if not source.exists():
                continue
            destination = target / source.name
            try:
                shutil.copy2(source, destination)
            except PermissionError:
                destination = target / f"{source.stem} (rebuilt {dt.datetime.now():%H%M}){source.suffix}"
                shutil.copy2(source, destination)
                build.warnings.append(f"{source.name} was open, so this build is saved as {destination.name}")
            build.published.append(destination)
    build.add(section, f"saved to Periods\\Period {number}: " + ", ".join(d.stem for d in decks if d.exists()))


def prune_photos(week: int) -> None:
    for folder in (HERE / "activation_photos").glob("W*"):
        number = re.fullmatch(r"W(\d+)", folder.name)
        if number and int(number.group(1)) < week - KEEP_PHOTO_WEEKS:
            shutil.rmtree(folder, ignore_errors=True)


def build_week(build: Build, wait_hours: float) -> None:
    # 1-2. which week
    if build.now:
        # Made now, by hand ("Run Client scorecards now.cmd", 12 November 2026): the last complete week, even if it's
        # already in Weeklies (the person chose to replace it, or a practice copy), on the dashboard's data from today's
        # refresh; the data is refreshed first only when the dashboard hasn't refreshed today (it shouldn't have to refresh each time).
        expected = config.last_complete_week_end()
        if expected.isocalendar().year != config.YEAR:
            raise StepFailed("Reporting week", f"W{expected.isocalendar().week} is in {expected.isocalendar().year}; the deck "
                             f"scripts are written for {config.YEAR} (YEAR in scorecard_config.py): check them before building")
        build.week = expected.isocalendar().week
        made = f"Made by hand on {os.environ.get('COMPUTERNAME', '?')} ({os.environ.get('USERNAME', '?')})"
        refreshed = refreshed_today()
        if refreshed:
            build.add("This week's updates", f"{made}, on the dashboard's data refreshed at {refreshed:%H:%M} today")
        else:
            build.add("This week's updates", f"{made}, with the data refreshed first (the dashboard hadn't refreshed today)")
            step(build, "Refresh the data", config.TOOLS / "pull_field_system.py", cwd=config.TOOLS.parent, timeout=5 * 3600)
        end, _ = config.reporting_week()
        if end != expected:
            raise StepFailed("Reporting week", f"the dashboard reports the week ending {end:%d %b}, expected {expected:%d %b}")
    elif build.week is None:
        wait_for_refresh(wait_hours)
        end, refreshed = config.reporting_week()
        expected = config.last_complete_week_end()
        if end != expected:
            raise StepFailed("Reporting week", f"the dashboard reports the week ending {end:%d %b}, expected {expected:%d %b}")
        if end.isocalendar().year != config.YEAR:
            raise StepFailed("Reporting week", f"W{end.isocalendar().week} is in {end.isocalendar().year}; the deck scripts are "
                             f"written for {config.YEAR} (YEAR in scorecard_config.py): check them before building")
        build.week = end.isocalendar().week
        if all((config.WEEKLIES / f"W{build.week}" / f"{name.format(w=build.week)}.pptx").exists() for name in DECKS.values()):
            build.status = "already built"
            log(f"W{build.week} decks are already in Weeklies: nothing to do (rebuild with --week {build.week})")
            return
    log(f"== W{build.week} (WC {config.wc_date(build.week)}){' dry run' if build.dry_run else ''}")
    previous = config.WEEKLIES / f"W{build.week - 1}"
    for name in DECKS.values():
        if not (previous / f"{name.format(w=build.week - 1)}.pptx").exists():
            raise StepFailed("Last week's decks", f"{name.format(w=build.week - 1)}.pptx is not in {previous}")
    # 3-5. inputs
    if build.dry_run:
        build.warnings.append(f"{'Practice copy' if build.now else 'Dry run'}: the BRANDD report kept its current data "
                              "(no snapshot deploy)")
    else:
        step(build, "Off Licence BRANDD snapshot", config.OFFLICENCE_REFRESH, "--deploy", cwd=config.OFFLICENCE_REFRESH.parent,
             timeout=1800)
    step(build, "BRANDD figures", HERE / "fetch_brandd.py")
    step(build, "Placements and photos", HERE / "fetch_placements.py", "--photos", build.week)
    step(build, "Eposfeed", HERE / "fetch_eposfeed.py")
    step(build, "App frames Impulse", HERE / "dump_frames.py", "Convenience", f"W{build.week} {config.YEAR}", timeout=5400)
    step(build, "App frames Grocery", HERE / "dump_frames.py", "Grocery", f"W{build.week} {config.YEAR}", timeout=5400)
    mode = config.photo_mode()
    if mode == "auto":
        notes = step(build, "Activation photos", HERE / "pick_photos.py", build.week, fatal=False)
        if any(line.startswith("kept the existing chosen.txt") for line in notes.splitlines()):
            build.add("This week's updates", "Photos: your chosen.txt")
        elif any(line.startswith("picked:") for line in notes.splitlines()):
            mix = re.search(r"\((\d+) FSDU, (\d+) other displays\)", notes)
            others = f", {mix.group(1)} FSDU and {mix.group(2)} of the campaign's other displays" if mix and int(mix.group(2)) else ""
            build.add("This week's updates", f"Photos: picked by the builder{others} (activation_photos\\W"
                      f"{build.week}\\chosen_by.txt; put 8 names in chosen.txt and rebuild to change them)")
        else:
            found = re.search(r"only (\d+) usable", notes)
            build.warnings.append(f"Photos: only {found.group(1)} new FSDU photo(s) this week, so last week's eight stay on the slide."
                                  if found else "Photos: " + " ".join(notes.split())[:300] + " Last week's photos stay on the slide.")
    else:
        build.add("This week's updates", "Photos: last week's kept (photos mode 'keep')")
    placement_check(build)
    # 6. build in staging, with last week's decks beside them for the checks
    staging = config.STAGING
    for folder in (staging / f"W{build.week}", staging / f"W{build.week - 1}"):
        shutil.rmtree(folder, ignore_errors=True)
        folder.mkdir(parents=True)
    for name in DECKS.values():
        for suffix in (".pptx", ".pdf"):
            source = previous / f"{name.format(w=build.week - 1)}{suffix}"
            if source.exists():
                shutil.copy2(source, staging / f"W{build.week - 1}" / source.name)
    built = step(build, "Build decks", HERE / "weekly_deck_update.py", "impulse", "grocery", env_extra={"DECKS_OUT": str(staging)})
    for line in built.splitlines():
        line = line.strip()
        if line.startswith("Activation photos:"):
            files = [f.strip() for f in line.split(":", 1)[1].split(",") if f.strip()]
            build.add("This week's updates", f"Collage: {photo_stores(build.week, files)}")
        elif line.startswith(("Space note", "Activations (", "Coolers", "Eposfeed")):
            build.add("This week's updates", line)
        elif line.startswith("! ") and not line.startswith("! activation photos: none chosen"):   # the photos step reports that
            build.warnings.append(line[2:])
    decks = [staging / f"W{build.week}" / f"{name.format(w=build.week)}.pptx" for name in DECKS.values()]
    step(build, "PDFs", HERE / "export_pdf.py", *decks, timeout=1800)
    # 7. checks
    audit = step(build, "Dashboard check", HERE / "audit_weekly_deck.py", build.week, "--root", staging, "--dashboard")
    parity = re.findall(r"dashboard parity: (\d+) figures checked, (\d+) differ", audit)
    notes = dict(re.findall(r"== (\w+): (\d+) problem\(s\)", audit))
    for (deck, (checked, differ)) in zip(DECKS, parity):
        build.add("Checks", f"{deck}: {checked} figures against the dashboard, {differ} differ; {notes.get(deck, '?')} layout "
                            f"notes to glance at (audit_w{build.week}\\report.txt)")
    blocked = len(parity) != len(DECKS) or any(int(d) for _, d in parity)
    step(build, "Source checks", HERE / "check_sources.py", build.week, fatal=False)
    step(build, "Data checks", HERE / "data_checks.py", build.week, fatal=False)
    try:
        tier_facts(build)
    except Exception as error:  # noqa: BLE001
        build.warnings.append(f"Headline tiers not read: {error}")
    try:
        closed = None if build.skip_period else period_closed(build)
    except Exception as error:  # noqa: BLE001
        closed = None
        build.warnings.append(f"Period calendar not read: {error}")
    # 8. publish (the period decks follow, whatever happens to the weekly ones)
    try:
        publish_week(build, staging, decks, blocked)
    finally:
        if closed:
            build_period(build, closed)


def publish_week(build: Build, staging: Path, decks: list[Path], blocked: bool) -> None:
    if blocked:
        build.status = "not published: figures differ from the dashboard"
        return
    if build.dry_run:
        build.status = ("practice copy: built and checked, Weeklies left as it is" if build.now
                        else f"dry run: built and checked in {staging / f'W{build.week}'}")
        return
    target = config.WEEKLIES / f"W{build.week}"
    target.mkdir(parents=True, exist_ok=True)
    for deck in decks:
        for source in (deck, deck.with_suffix(".pdf")):
            destination = target / source.name
            try:
                shutil.copy2(source, destination)
            except PermissionError:
                destination = target / f"{source.stem} (rebuilt {dt.datetime.now():%H%M}){source.suffix}"
                shutil.copy2(source, destination)
                build.warnings.append(f"{source.name} was open, so this build is saved as {destination.name}")
            build.published.append(destination)
    build.status = "ready to review"
    prune_photos(build.week)


def build_xgs(build: Build, out: Path, period: dict) -> list[Path]:
    """The XGS Distribution Scorecard's period edition, built by its own script with its own checks and SOP
    (config.XGS_BUILD): every store's latest XGS audit to the period's closing Sunday, against last period. the product owner,
    10 November 2026: "XGS isn't weekly, let's only build once a month with the periods" (it was weekly from 2 November).
    Returns the deck to publish, or nothing: a failure or a draft goes in the email and never stops the other decks."""
    number = period["number"]
    stem = XGS_DECK.format(p=number)
    try:
        shutil.rmtree(out, ignore_errors=True)   # so an earlier run's deck can't stand in for this one's
        out.mkdir(parents=True)
        output = step(build, f"P{number} XGS scorecard", config.XGS_BUILD, "--period", f"{period['year']}-P{number:02d}",
                      "--out", out, cwd=config.XGS_BUILD.parent, timeout=1800, fatal=False)
        record = next(out.glob(f"*{stem}_figures.json"), None)
        if record is None:   # it stopped before the end; step() has put the reason in the email
            return []
        facts = json.loads(record.read_text(encoding="utf-8"))
        deck = out / f"{stem}.pptx"
        if facts.get("draft_reasons"):
            build.warnings.append("XGS scorecard came out as a draft, so it isn't published: " + " ".join(facts["draft_reasons"]))
            return []
        if not (deck.exists() and deck.with_suffix(".pdf").exists()):
            build.warnings.append(f"XGS scorecard: {deck.name} or its PDF wasn't written, so it isn't published")
            return []
    except Exception as error:  # noqa: BLE001
        build.warnings.append(f"XGS scorecard not built: {type(error).__name__}: {error}")
        return []
    checked = re.search(r"BRANDD check: (\d+) badge-weeks", output)
    build.add("Checks", f"P{number} XGS: every figure recounted from the visit rows, BRANDD reproduced from the Off Licence "
                        f"report ({checked.group(1) if checked else '?'} badge-weeks), every slide read back, PDF titles on one line")
    for line in xgs_lines(facts):
        build.add(f"XGS distribution P{number}, every store's latest audit to {period['end']:%a %d %b} (change on P{number - 1})", line)
    empty = re.search(r"(\d+) visits answered 'capturing XGS = Yes' with nothing ticked", output)
    if empty:
        build.warnings.append(f"XGS: {empty.group(1)} visits in P{number} said 'capturing XGS' but ticked nothing, so they "
                              "aren't counted (the XGS check workbook lists them by rep)")
    return [deck]


def build_ba(build: Build, out: Path, period: dict) -> list[Path]:
    """Jordan Lee's XGS Brand Ambassador Scorecard and KPI workbook for the period (config.BA_BUILD, its own checks and
    SOP; "a new period scorecard similar to the other 5 we do for periods, but only based on
    Jordan's XGS activity"). Returns the deck and workbook to publish (the deck's PDF goes with it), or nothing: a failure
    goes in the email and never stops the other decks."""
    number = period["number"]
    deck, workbook = out / f"{BA_DECK.format(p=number)}.pptx", out / f"XGS Audit P{number:02d}.xlsx"
    try:
        shutil.rmtree(out, ignore_errors=True)   # so an earlier run's files can't stand in for this one's
        out.mkdir(parents=True)
        output = step(build, f"P{number} XGS Brand Ambassador scorecard", config.BA_BUILD, "--period", number,
                      "--year", period["year"], "--out", out, cwd=config.BA_BUILD.parent, timeout=1800)
    except StepFailed as failed:   # a check that failed stops it too: nothing unchecked is published
        build.warnings.append(f"P{number} XGS Brand Ambassador scorecard not built: {failed.detail}")
        return []
    if not (deck.exists() and deck.with_suffix(".pdf").exists() and workbook.exists()):
        build.warnings.append(f"P{number} XGS Brand Ambassador scorecard: its files weren't all written, so they aren't published")
        return []
    section = f"XGS Brand Ambassador P{number} (Jordan Lee, against his KPIs)"
    for line in output.splitlines():
        if re.match(rf"P{number} \d{{4}} \(", line):
            build.add(section, line.split(": ", 1)[1].split("; comparison")[0])
        elif line.startswith("  ") and " (target " in line:
            build.add(section, line.strip())
        elif line.startswith("  note: "):
            build.warnings.append(f"XGS Brand Ambassador P{number}: {line.strip()[6:]}")
    build.add("Checks", f"P{number} XGS Brand Ambassador: counts equal the database's own totals; the workbook and deck read back")
    return [deck, workbook]


def xgs_lines(facts: dict) -> list[str]:
    """The email's XGS lines, one per badge: XGS Core, Future Stars and BRANDD, each with its change on last period."""
    def shown(row: dict, name: str) -> str | None:
        value, change = row.get("current"), row.get("change")
        if not isinstance(value, (int, float)) or value != value:   # NaN: not measured in this badge
            return None
        moved = f"{change * 100:+.1f}" if isinstance(change, (int, float)) and change == change else "new"
        return f"{name} {value * 100:.1f}% ({'0.0' if moved in ('+0.0', '-0.0') else moved})"

    badges: dict[str, dict] = {}
    for row in facts["figures"]:
        badges.setdefault(row["badge"], {})[row["line"]] = row
    lines = []
    for badge, rows in badges.items():
        parts = [text for text in (shown(rows.get(line, {}), name) for line, name in (
            ("XGS Core", "XGS Core"), ("Future Stars", "Future Stars"), ("BRANDD (average of 3 flavours)", "BRANDD"))) if text]
        stores = rows.get("XGS Core", {}).get("current_base")
        universe = rows.get("BRANDD (average of 3 flavours)", {}).get("current_base")   # the badge's off-licence stores
        if isinstance(stores, (int, float)) and stores == stores:
            known = isinstance(universe, (int, float)) and universe == universe
            parts.append(f"{int(stores)} of {int(universe)} stores audited" if known else f"{int(stores)} stores audited")
        if parts:
            lines.append(f"{badge}: {', '.join(parts)}")
    return lines


def xgs_only(week: int, dry_run: bool) -> int:
    """Build only the XGS scorecard of the period `week` closes and, unless it's a dry run, publish it to
    Periods\\Period <n>, with no email: to rebuild it alone. The BRANDD report is used as it stands."""
    if not lock():
        log("another build is running (logs\\build.lock); stopping")
        return 1
    build = Build(week, dry_run)
    decks: list[Path] = []
    try:
        period = config.period_ending(week)
        if period is None:
            log(f"W{week} doesn't close a Client period, so there's no XGS scorecard to build (it goes with the periods)")
            return 1
        log(f"== P{period['number']} XGS scorecard only{' (dry run)' if dry_run else ''}")
        decks = build_xgs(build, config.STAGING / "Periods" / f"Period {period['number']}" / "XGS", period)
        publish_period(build, period, decks)
        build.status = ("dry run" if dry_run else "published") if decks else "XGS scorecard not published"
    finally:
        LOCK.unlink(missing_ok=True)
    log(f"finished: {build.status}")
    if sys.stdout:
        print("\n" + summary_text(build)[1])
    return 0 if decks else 1


def summary_text(build: Build) -> tuple[str, str]:
    minutes = (dt.datetime.now() - build.started).total_seconds() / 60
    periods = sorted({s.split("(")[1].rstrip(")") for s in build.sections if s.startswith("Period decks (") and build.sections[s]})
    title = f"Client W{build.week or '?'} scorecards{' and ' + ', '.join(periods) + ' decks' if periods else ''}: {build.status}"
    lines = [title, f"Run {build.started:%a %d %b %H:%M}, {minutes:.0f} minutes"]
    for section, items in build.sections.items():
        if items:
            lines += ["", f"## {section}"] + items
    if build.warnings:
        lines += ["", "## To look at"] + [f"- {w}" for w in build.warnings]
    lines += ["", f"Log: {LOG}"]
    return title, "\n".join(lines)


def summary_file(week: int | None, dry_run: bool = False) -> Path:
    """The run's summary in the kit's logs, which sync to the shared team site, so it can be read without the email: Outlook is
    optional.
    logs\\W<nn>_summary.txt; a dry run's (a practice copy's) W<nn>_summary_dry_run.txt, so it never stands in for the
    week's own."""
    return config.LOGS / f"{f'W{week}_' if week else ''}summary{'_dry_run' if dry_run else ''}.txt"


def in_outbox(outlook, subject: str) -> bool:
    """Whether an email with this subject is still in Outlook's Outbox."""
    try:
        items = outlook.Session.GetDefaultFolder(4).Items   # olFolderOutbox
        return any(str(items.Item(i).Subject) == subject for i in range(1, items.Count + 1))
    except Exception:  # noqa: BLE001 - an item being sent can't be read: it isn't waiting
        return False


def send_summary(subject: str, body: str, files: list[Path], to: str | None = None) -> None:
    """Email the summary with the PDFs attached. PDFs
    beyond EMAIL_ATTACHMENT_MB go in follow-up emails, "(PDFs 2 of 2)", in the order given."""
    pdfs = [p for p in files if p.suffix.lower() == ".pdf" and p.exists()]
    batches: list[list[Path]] = []
    for pdf in pdfs:
        if batches and sum(p.stat().st_size for p in batches[-1] + [pdf]) / 2**20 <= EMAIL_ATTACHMENT_MB:
            batches[-1].append(pdf)
        else:
            batches.append([pdf])
    if len(batches) <= 1:
        email(subject, body, attachments=pdfs, to=to)
        return
    email(subject, f"{body}\n\nThe PDFs come in {len(batches)} emails (each under {EMAIL_ATTACHMENT_MB} MB).",
          attachments=batches[0], to=to)
    for number, batch in enumerate(batches[1:], start=2):
        email(f"{subject} (PDFs {number} of {len(batches)})",
              f"{subject}\nThe rest of the PDFs; the summary is in the first email.", attachments=batch, to=to)


def email(subject: str, body: str, attachments: list[Path] | None = None, to: str | None = None) -> None:
    """The summary through Outlook, to `to` or, without it, the addresses in scorecard_settings.toml [email]. Sent by a
    process of its own (outlook_email, through --send-email) given EMAIL_MINUTES: Outlook waiting on a message doesn't
    answer at all (its "Allow this website to configure ... server settings?" prompt),
    and the run would wait on it for ever. Outlook is optional, so the run then carries on, the summary in the logs."""
    to = to or config.email_to()
    if not to:
        return
    with tempfile.NamedTemporaryFile("w", suffix=".json", delete=False, encoding="utf-8") as fh:
        json.dump({"subject": subject, "body": body, "attachments": [str(p) for p in attachments or []], "to": to}, fh)
        spec = Path(fh.name)
    try:
        result = subprocess.run(email_command(spec), cwd=str(HERE), capture_output=True, text=True, encoding="utf-8",
                                errors="replace", timeout=EMAIL_MINUTES * 60, creationflags=NO_WINDOW,
                                env={**os.environ, "PYTHONIOENCODING": "utf-8"})
    except subprocess.TimeoutExpired:
        raise RuntimeError(f"Outlook didn't answer in {EMAIL_MINUTES} minutes: it may be waiting on a message (open it "
                           "and look) or be down") from None
    finally:
        spec.unlink(missing_ok=True)
    if sys.stdout and result.stdout:
        print(result.stdout, end="", flush=True)
    if result.returncode:
        detail = " ".join((result.stderr or result.stdout or "").split())
        raise RuntimeError(detail[-400:] or f"the email's process stopped (exit {result.returncode})")


def email_command(spec: Path) -> list[str]:
    """The process that sends one email: this script with --send-email, in python.exe without a window."""
    return [str(PYTHON), str(Path(__file__).resolve()), "--send-email", str(spec)]


def outlook_email(subject: str, body: str, attachments: list[Path] | None, to: str) -> None:
    """One email through Outlook (email() runs it in a process of its own): tried again while Outlook is busy, then looked
    for in the Outbox."""
    import pythoncom
    import pywintypes
    import win32com.client

    pythoncom.CoInitialize()
    parts = []
    if attachments:
        parts.append(f"<p style='margin:0 0 2px'>Attached: {html.escape(', '.join(p.name for p in attachments))}</p>")
    for line in body.splitlines()[1:]:
        if line.startswith("## "):
            parts.append(f"<p style='margin:12px 0 2px;font-weight:bold;color:#B5532A'>{html.escape(line[3:])}</p>")
        elif line:
            parts.append(f"<p style='margin:1px 0'>{html.escape(line)}</p>")
    for wait in (*OUTLOOK_WAITS, None):
        try:   # until Send() has gone through, so a retry can't send the email twice
            outlook = win32com.client.Dispatch("Outlook.Application")
            mail = outlook.CreateItem(0)
            mail.To = to
            mail.Subject = subject
            mail.HTMLBody = f"<div style='font-family:Aptos,Calibri,sans-serif;font-size:11pt;color:#2B2A28'>{''.join(parts)}</div>"
            for path in attachments or []:
                mail.Attachments.Add(str(path))
            mail.Send()
            break
        except pywintypes.com_error as error:
            if error.hresult not in OUTLOOK_BUSY or wait is None:
                raise
            log(f"Outlook busy ({error.hresult}); emailing again in {wait} seconds")
            time.sleep(wait)
    try:
        outlook.Session.SendAndReceive(False)
    except Exception:  # noqa: BLE001
        pass
    waiting = False
    for _ in range(OUTBOX_CHECKS):
        time.sleep(10)
        waiting = in_outbox(outlook, subject)
        if not waiting:
            break
    attached = f" with {len(attachments)} PDFs attached" if attachments else ""
    if waiting:
        log(f"summary to {to}{attached} is in Outlook's Outbox, not sent yet: it goes when Outlook next connects "
            "(no need to send it again)")
    else:
        log(f"summary emailed to {to}{attached}")


def install_task() -> None:
    pythonw = Path(sys.executable).with_name("pythonw.exe")
    script = (
        f"$a = New-ScheduledTaskAction -Execute '{pythonw}' -Argument '\"{Path(__file__).resolve()}\"' -WorkingDirectory '{HERE}'; "
        "$t = New-ScheduledTaskTrigger -Weekly -DaysOfWeek Monday -At 07:30; "
        # Priority 4 (normal): Task Scheduler's default 7 runs below normal with low disk priority, which starved the run
        # while the laptop was busy (9 November 2026: 0.4 seconds of work in 8 minutes).
        "$s = New-ScheduledTaskSettingsSet -StartWhenAvailable -DontStopIfGoingOnBatteries -AllowStartIfOnBatteries -Priority 4 "
        "-ExecutionTimeLimit (New-TimeSpan -Hours 10) -MultipleInstances IgnoreNew; "
        f"Register-ScheduledTask -TaskName '{TASK_NAME}' -Action $a -Trigger $t -Settings $s "
        "-Description 'Client weekly scorecards: build, check, publish to Weeklies, email the summary (Scorecard_Builder\\build_scorecards.py)' -Force | Out-Null; "
        f"(Get-ScheduledTask -TaskName '{TASK_NAME}').State"
    )
    result = subprocess.run(["powershell", "-NoProfile", "-Command", script], capture_output=True, text=True)
    print(result.stdout.strip() or result.stderr.strip())


def now_task(extra: list[str], start: bool = True) -> str:
    """The Windows task NOW_TASK (on demand, no schedule) set to run `build_scorecards.py --now <extra>` hidden under this
    account, as the Monday task runs, then started; returns its state ("Running" once started). Run Client scorecards
    now.cmd uses it, so the build goes on in the background after its window is closed (12 November 2026)."""
    pythonw = Path(sys.executable).with_name("pythonw.exe")
    quote = lambda text: str(text).replace("'", "''")  # noqa: E731  (inside PowerShell's single quotes)
    arguments = " ".join([f'"{Path(__file__).resolve()}"', "--now", *extra])
    script = (
        f"$a = New-ScheduledTaskAction -Execute '{quote(pythonw)}' -Argument '{quote(arguments)}' -WorkingDirectory '{quote(HERE)}'; "
        "$s = New-ScheduledTaskSettingsSet -DontStopIfGoingOnBatteries -AllowStartIfOnBatteries -Priority 4 "
        "-ExecutionTimeLimit (New-TimeSpan -Hours 10) -MultipleInstances IgnoreNew; "
        f"Register-ScheduledTask -TaskName '{NOW_TASK}' -Action $a -Settings $s "
        "-Description 'Client scorecards made now, by hand (Run Client scorecards now.cmd; Scorecard_Builder\\build_scorecards.py --now)' -Force | Out-Null; "
        + (f"Start-ScheduledTask -TaskName '{NOW_TASK}'; Start-Sleep -Seconds 5; " if start else "")
        + f"(Get-ScheduledTask -TaskName '{NOW_TASK}').State"
    )
    result = subprocess.run(["powershell", "-NoProfile", "-Command", script], capture_output=True, text=True,
                            creationflags=NO_WINDOW)
    states = result.stdout.strip().splitlines()
    if states:
        return states[-1].strip()
    return "not set up: " + " ".join(result.stderr.split())[:300]


def email_only(week: int) -> int:
    """Send a published week's summary again, with the weekly decks' PDFs and, for a week that closes a period, the period's
    (e.g. after a rebuild, or if the first email went astray). The XGS deck isn't weekly since 10 November 2026: it goes
    with the period decks."""
    folder = config.WEEKLIES / f"W{week}"
    pdfs = [folder / f"{name.format(w=week)}.pdf" for name in DECKS.values()]
    missing = [p.name for p in pdfs if not p.exists()]
    if missing:
        print(f"Not in {folder}: {', '.join(missing)}")
        return 1
    period = config.period_ending(week)
    if period:
        target = config.PERIODS / f"Period {period['number']}"
        pdfs += [target / f"Client-{deck}-P{period['number']}.pdf" for deck in PERIOD_DECKS + BADGE_DECKS]
        pdfs.append(target / f"{XGS_DECK.format(p=period['number'])}.pdf")   # send_summary skips any that isn't there
        pdfs.append(target / f"{BA_DECK.format(p=period['number'])}.pdf")
    # The week's summary in the kit's logs (from 13 November 2026, whichever PC ran the build), else this PC's staged copy
    saved = next((p for p in (summary_file(week), config.STAGING / f"W{week}" / "build_summary.txt") if p.exists()), None)
    body = saved.read_text(encoding="utf-8") if saved else f"Client W{week} scorecards\n"
    body = body.split("\n## Files", 1)[0]   # summaries saved before 2 November listed local paths
    send_summary(body.splitlines()[0], body, pdfs)
    return 0


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--week", type=int, help="build this ISO week now (no waiting for the refresh)")
    parser.add_argument("--dry-run", action="store_true", help="build and check in the staging folder only")
    parser.add_argument("--skip-period", action="store_true",
                        help="weekly decks only, even when the week closes a period (e.g. a weekly rebuild after the period decks are out)")
    parser.add_argument("--email", action="store_true", help="email the summary on a dry run too")
    parser.add_argument("--email-only", type=int, metavar="WEEK", help="email a published week's summary and PDFs again; no build")
    parser.add_argument("--xgs-only", type=int, metavar="WEEK",
                        help="build only the XGS scorecard of the period this week closes and publish it; no email")
    parser.add_argument("--wait-hours", type=float, default=6, help="how long to wait for today's dashboard refresh")
    parser.add_argument("--install-task", action="store_true", help="register the Monday 07:30 Windows task")
    parser.add_argument("--now", action="store_true",
                        help="make last week's scorecards now on this PC: on today's dashboard data (refreshed first if it "
                             "hasn't been today), build, publish (replacing that week) and email; on any PC, whichever "
                             "[runner] names")
    parser.add_argument("--email-to", metavar="ADDRESS", help="send the summary here instead of to [email] to")
    parser.add_argument("--send-email", metavar="SPEC", help=argparse.SUPPRESS)   # one email, in email()'s own process
    args = parser.parse_args()
    if args.send_email:
        spec = json.loads(Path(args.send_email).read_text(encoding="utf-8"))
        outlook_email(spec["subject"], spec["body"], [Path(p) for p in spec["attachments"]], spec["to"])
        return 0
    if args.now and args.week:
        parser.error("--now makes last week's scorecards; give --week or --now, not both")
    if args.install_task:
        install_task()
        return 0
    if args.email_only:
        return email_only(args.email_only)
    if args.xgs_only:
        return xgs_only(args.xgs_only, args.dry_run)
    # The automatic run (no --week) only on the runner's PC; a run with --week or --now always goes ahead.
    if args.week is None and not args.now and not config.is_runner():
        log(f"the automatic build runs on {config.runner()}'s PC ([runner] in {config.SETTINGS_FILE}); nothing to do here")
        return 0
    if not lock():
        log("another build is running (logs\\build.lock); stopping")
        return 1
    build = Build(args.week, args.dry_run, args.skip_period, now=args.now)
    try:
        log(f"run started{' (made now, by hand)' if args.now else ''}{' (dry run)' if args.dry_run else ''}")
        build_week(build, args.wait_hours)
    except StepFailed as failed:
        build.status = f"not built: {failed.step} failed"
        build.warnings.insert(0, f"{failed.step}: {failed.detail}")
        log(f"stopped: {failed}")
    except Exception as error:  # noqa: BLE001
        build.status = "not built: unexpected error"
        build.warnings.insert(0, f"{type(error).__name__}: {error}")
        log("unexpected error:\n" + traceback.format_exc())
    finally:
        LOCK.unlink(missing_ok=True)
    if build.status == "already built":
        return 0
    subject, body = summary_text(build)
    staged_pdfs = []
    if build.week:
        target = config.STAGING / f"W{build.week}"
        target.mkdir(parents=True, exist_ok=True)
        (target / "build_summary.txt").write_text(body, encoding="utf-8")
        staged_pdfs = [target / f"{name.format(w=build.week)}.pdf" for name in DECKS.values()]
    saved = summary_file(build.week, args.dry_run)
    try:
        saved.write_text(body + "\n", encoding="utf-8")
    except OSError as error:
        log(f"summary not saved in the logs: {error!r}")
    log(f"finished: {build.status}")
    if not args.dry_run or args.email:
        if not (args.email_to or config.email_to()):
            log(f"no summary email ([email] to is empty); the summary is in {saved}")
        else:
            try:
                # The published PDFs; on a dry run, the staged ones. A run that stopped early has none to attach.
                send_summary(subject, body, build.published or (staged_pdfs if args.dry_run else []), to=args.email_to)
            except Exception as error:  # noqa: BLE001 - Outlook is optional (13 November 2026): the run stands without it
                log(f"email not sent ({error!r}); the summary is in {saved}" + (
                    f"; build_scorecards.py --email-only {build.week} emails it with the PDFs once Outlook works"
                    if build.published and not args.dry_run else ""))
    if sys.stdout:
        print("\n" + body)
    return 0 if build.status in ("ready to review",) or build.status.startswith(("dry run", "practice copy")) else 1


if __name__ == "__main__":
    sys.exit(main())
