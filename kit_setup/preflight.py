"""Check this PC can run the Client scorecards from the kit: everything the 07:00 pull and 07:30 Monday build need.

Read-only: it refreshes, deploys, builds and emails nothing. Setup runs it last; run it again any time:
    py -3.14 preflight.py       (from Scorecard_Builder\\kit_setup; not "py -3", which picks a newer Python if there is one)
Each line starts OK, FIX (with what to do) or NOTE. Every check runs, even without Python's packages: Field System,
PowerPoint and Excel are then checked through Windows itself (12 and 13 November 2026). Outlook, which emails the summary, is always
checked through Windows (PowerShell) and given 90 seconds, and is optional (13 November 2026): it is OK or a NOTE marked
"(optional)", never a FIX. Its report is also saved in the kit's Scorecard_Builder\\logs\\preflight_<account>.txt.
"""
from __future__ import annotations

import base64
import datetime as dt
import importlib
import json
import os
import shutil
import subprocess
import sys
from pathlib import Path

SETUP = Path(__file__).resolve().parent
BUILDER = SETUP.parent
sys.path.insert(0, str(BUILDER))
import scorecard_config as config  # noqa: E402

sys.path.insert(0, str(config.TOOLS))
# Import name -> package (requirements.txt)
PACKAGES = {"pandas": "pandas", "numpy": "numpy", "pyarrow": "pyarrow", "pyodbc": "pyodbc", "msal": "msal",
            "requests": "requests", "truststore": "truststore", "win32com.client": "pywin32", "pptx": "python-pptx",
            "lxml": "lxml", "PIL": "pillow", "cv2": "opencv-python", "pymupdf": "pymupdf", "openpyxl": "openpyxl"}
WORKSPACE = "00000000-0000-0000-0000-000000000000"   # AgencyIRE - Client: every dataset below is in it
DATASETS = {
    "00000000-0000-0000-0000-000000000000": "ROI Distribution Model (the dashboard)",
    "00000000-0000-0000-0000-000000000000": "ROI Distribution Convenience",
    "00000000-0000-0000-0000-000000000000": "ROI Distribution Grocery",
    "00000000-0000-0000-0000-000000000000": "Client Coverage ROI - PFS",
    "00000000-0000-0000-0000-000000000000": "ROI - Cases Ordered",
    "00000000-0000-0000-0000-000000000000": "ROI Share of Shelf",
    "00000000-0000-0000-0000-000000000000": "ROI KPIs",
    "00000000-0000-0000-0000-000000000000": "Client ROI Journey Plan",
    "00000000-0000-0000-0000-000000000000": "ROI Cooler Audit",
    "00000000-0000-0000-0000-000000000000": "Client ROI Activations PFS",
    "00000000-0000-0000-0000-000000000000": "Client WHS EPOS",
    "00000000-0000-0000-0000-000000000000": "Order Quantity Report",
    "00000000-0000-0000-0000-000000000000": "Client ROI Activations",
    "00000000-0000-0000-0000-000000000000": "Client ROI Availability",
    "00000000-0000-0000-0000-000000000000": "Client_brandd_OffLicence",
}
DATAFLOW = "Example_Distribution_Dataflow"   # placeholder: set to your own dataflow's name
TASKS = ("Client ROI morning pull", "Client scorecards build")
PINNED, ONLINE_ONLY = 0x00080000, 0x00400000   # Windows file attributes: OneDrive "always keep" / not downloaded
PBI = "https://api.powerbi.com/v1.0/myorg"
FABRIC = "https://api.fabric.microsoft.com/v1"
UPLOADED = (2, 3)   # OneDrive's StorageProviderState for a synced file (3: kept on the device), as pull_field_system
REFRESH_ROLES = ("Admin", "Member", "Contributor")   # the morning pull refreshes the dataflow and the models
# Outlook is optional: what happens without it
WITHOUT_OUTLOOK = ("without it the scorecards are still made, checked and saved, and the summary is saved in "
                   "Scorecard_Builder\\logs\\W<nn>_summary.txt instead of emailed; build_scorecards.py --email-only <nn> "
                   "emails it with the PDFs once Outlook works")
OUTLOOK_SECONDS = 90   # Outlook waiting on a message doesn't answer at all (13 November 2026)
counts = {"OK": 0, "FIX": 0, "NOTE": 0}
lines: list[str] = []


def out(text: str = "") -> None:
    print(text, flush=True)
    lines.append(text)


def report(status: str, text: str) -> None:
    counts[status] += 1
    out(f"{status:4} {text}")


def powershell(script: str, timeout: int = 120) -> str:
    """A PowerShell script's output (the checks that work without Python's packages)."""
    return subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", script],
                          capture_output=True, text=True, timeout=timeout,
                          creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0)).stdout.strip()


def have(module: str) -> bool:
    try:
        importlib.import_module(module)
        return True
    except Exception:  # noqa: BLE001
        return False


def check(label: str, function) -> None:
    try:
        function()
    except Exception as error:  # noqa: BLE001 - every check reports, none stops the others
        report("FIX", f"{label}: {type(error).__name__}: {str(error)[:300]}")


def python_and_packages() -> None:
    if sys.version_info < (3, 11):
        report("FIX", f"Python {sys.version.split()[0]}: 3.11 or later is needed (run Set up this PC.cmd)")
        return
    if sys.version_info >= (3, 15):   # requirements.txt's versions have no builds for it (12 November 2026)
        report("FIX", f"Python {sys.version.split()[0]}: the scorecards' packages need Python 3.11 to 3.14. Run Set up this "
                      "PC.cmd, which installs 3.14 beside it, then check with py -3.14 preflight.py")
        return
    missing = []
    for module, package in PACKAGES.items():
        try:
            importlib.import_module(module)
        except Exception:  # noqa: BLE001
            missing.append(package)
    if missing:
        report("FIX", f"Python packages missing: {', '.join(missing)} (run Set up this PC.cmd)")
    else:
        report("OK", f"Python {sys.version.split()[0]} and the {len(PACKAGES)} packages ({sys.executable})")


def kit_place() -> None:
    if config.REPORTING != config.KIT.parent:
        report("NOTE", f"Running the product owner's own copy ({config.HERE}), not the kit")
    if not config.WEEKLIES.is_dir():
        report("FIX", f"Weeklies isn't on this PC ({config.WEEKLIES}): sync Reporting from the shared team site")
        return
    weeks = sorted((int(p.name[1:]), p) for p in config.WEEKLIES.glob("W*") if p.name[1:].isdigit())
    built = [(n, p) for n, p in weeks if all((p / f"Client_{deck}_Scorecard_W{n}.pptx").exists() for deck in ("Impulse", "Grocery"))]
    if not built:
        report("FIX", f"No week in {config.WEEKLIES} has both decks: the build starts from last week's")
        return
    number, folder = built[-1]
    age = (dt.date.today() - config.week_start(number)).days
    report("OK" if age <= 21 else "NOTE", f"Weeklies: W{number} has both decks, the start for W{number + 1} ({folder})")
    attributes = (config.HERE / "build_scorecards.py").stat().st_file_attributes
    if attributes & ONLINE_ONLY:
        report("FIX", "The kit isn't downloaded to this PC (online-only files): run Set up this PC.cmd")
    elif config.REPORTING == config.KIT.parent and not attributes & PINNED:
        report("NOTE", "The kit isn't set to 'Always keep on this device': run Set up this PC.cmd")
    else:
        report("OK", f"The kit's files are on this PC ({config.KIT})")


def settings_and_runner() -> None:
    shared = config.SETTINGS_FILE == config.KIT_SETTINGS
    report("OK" if shared else "NOTE", f"Settings: {config.SETTINGS_FILE}" + ("" if shared else " (the kit's copy isn't there)"))
    runner = config.runner()
    if config.is_runner():
        report("OK", f"This PC ({os.environ.get('USERNAME')}) runs the automatic pull and build ([runner] user = {runner or 'any PC'})")
    else:
        report("NOTE", f"[runner] user = {runner}: this PC's tasks do nothing until it names {os.environ.get('USERNAME')}")
    if config.email_to():
        report("OK", f"The summary email goes to: {config.email_to()}")
    else:
        report("NOTE", "The summary email (optional): [email] to is empty, so nobody is emailed; the summary is saved in "
               "Scorecard_Builder\\logs\\W<nn>_summary.txt")


def pull_folder() -> None:
    folder = config.PULL_FOLDER
    if not (folder / "_manifest.json").exists():
        if config.PULL_LOCATION == "share":
            report("FIX", f"The Pull folder isn't here yet ({folder}): it's in the kit's folder on the shared team site, so let "
                   "OneDrive finish syncing Reporting, then run this again")
        else:
            report("FIX", f"The shared Pull folder isn't here ({folder}): add the product owner's Pull folder to your OneDrive "
                   "(Add shortcut to My files), then run Set up this PC.cmd")
        return
    manifest = folder / "_manifest.json"
    found = powershell("$s = New-Object -ComObject Shell.Application; "
                       f"$s.NameSpace('{manifest.parent}').ParseName('{manifest.name}').ExtendedProperty('System.StorageProviderState')")
    state = int(found) if found.isdigit() else -1
    taken = dt.datetime.fromtimestamp(manifest.stat().st_mtime)
    where = "on the shared team site" if config.PULL_LOCATION == "share" else "the product owner's OneDrive"
    report("OK" if state in UPLOADED else "FIX", f"Pull folder ({where}) {folder}: last pull {taken:%a %d %b %H:%M}; OneDrive "
           + ("in sync" if state in UPLOADED else f"not in sync (state {state}): is OneDrive running and signed in?"))


def can_write() -> None:
    """The run writes its logs and saved inputs in the kit, and the pull writes its folder: this account needs edit rights."""
    for folder in (config.LOGS, config.PULL_FOLDER):
        if not folder.is_dir():
            continue
        probe = folder / f".preflight_{os.environ.get('USERNAME', 'user')}.tmp"
        probe.write_text("ok", encoding="utf-8")
        probe.unlink()
        report("OK", f"Can write to {folder}")


def field_system() -> None:
    if not have("pyodbc"):
        # Without the packages: the same database, through Windows' own SQL client, as this Windows account
        server, database = "sql-server.example.com", "dbFieldSystemReport_Snapshot"
        found = powershell(
            "$c = New-Object System.Data.SqlClient.SqlConnection('Server=" + server + ";Database=" + database
            + ";Integrated Security=True;TrustServerCertificate=True;ApplicationIntent=ReadOnly;Connect Timeout=30'); "
            "try { $c.Open(); $q = $c.CreateCommand(); $q.CommandText = 'SELECT DB_NAME()'; 'OK|' + $q.ExecuteScalar() } "
            "catch { 'FAIL|' + $_.Exception.InnerException.Message + ' ' + $_.Exception.Message } finally { $c.Close() }; "
            "'DRIVER|' + ((Get-OdbcDriver -Platform '64-bit' -ErrorAction SilentlyContinue | Where-Object { $_.Name -like "
            "'ODBC Driver 1* for SQL Server' -or $_.Name -eq 'SQL Server' } | Select-Object -ExpandProperty Name) -join ', ')")
        result = dict(line.split("|", 1) for line in found.splitlines() if "|" in line)
        if "OK" in result:
            report("OK", f"Field System: {result['OK']} on {server} (your Windows sign-in; checked without Python's packages)")
        else:
            report("FIX", f"Field System: can't open {database} on {server} as {os.environ.get('USERNAME')}: "
                   f"{result.get('FAIL', found)[:250]}. On the company network or VPN? If so, ask IT for read access")
        drivers = [d.strip() for d in result.get("DRIVER", "").split(",") if d.strip()]
        microsoft = [d for d in drivers if d != "SQL Server"]
        report("OK" if drivers else "FIX", "SQL Server ODBC driver (the build's connection): " + (
            ", ".join(microsoft) if microsoft else "Windows' own SQL Server driver, which needs nothing installed (the build "
            "restores its dates)" if drivers else "none found, not even Windows' own: ask IT"))
        return
    import extract_field_system as rm

    driver = rm.driver()
    conn = rm.connect()
    try:
        name = conn.cursor().execute("SELECT DB_NAME()").fetchone()[0]
    finally:
        conn.close()
    how = (driver if driver != "SQL Server" else "Windows' own SQL Server driver, which needs nothing installed; the build "
           "restores its dates, so the data is as Driver 18's")
    report("OK", f"Field System: {name} on {rm.SERVER} ({how}, your Windows sign-in)")


def power_bi() -> None:
    if not (have("msal") and have("requests")):
        report("FIX", "Power BI: can't be checked until Python's packages are installed (Set up this PC.cmd, step 1)")
        return
    import auth
    import requests

    try:
        token = auth.get_token()
    except Exception as error:  # noqa: BLE001
        report("FIX", f"Power BI sign-in: none saved on this PC ({str(error)[:120]}): run Set up this PC.cmd")
        return
    headers = {"Authorization": f"Bearer {token}"}
    claims = json.loads(base64.urlsafe_b64decode(token.split(".")[1] + "==="))
    me = (claims.get("upn") or claims.get("unique_name") or "").lower()
    members = requests.get(f"{PBI}/groups/{WORKSPACE}/users", headers=headers, timeout=60)
    role = next((u.get("groupUserAccessRight") for u in (members.json().get("value", []) if members.ok else [])
                 if (u.get("emailAddress") or u.get("identifier") or "").lower() == me), None)
    if role in REFRESH_ROLES:
        report("OK", f"Power BI: {me} is {role} in AgencyIRE - Client (the morning pull's refreshes need Contributor or above)")
    elif role:
        report("FIX", f"Power BI: {me} is {role} in AgencyIRE - Client: the morning pull refreshes the dataflow and models, "
               "which needs Contributor or above (a workspace admin, the product owner, can change it)")
    else:
        report("NOTE", f"Power BI: {me}'s role in AgencyIRE - Client isn't listed for this account ({members.status_code}); "
               "the dataset checks below show what it can read")
    failed = []
    for dataset, name in DATASETS.items():
        r = requests.post(f"{PBI}/groups/{WORKSPACE}/datasets/{dataset}/executeQueries", headers=headers, timeout=120,
                          json={"queries": [{"query": 'EVALUATE ROW("ok", 1)'}]})
        if r.status_code != 200:
            failed.append(f"{name} ({r.status_code})")
    if failed:
        report("FIX", f"Power BI: can't query {', '.join(failed)}: ask a AgencyIRE - Client admin for access")
    else:
        report("OK", f"Power BI: signed in silently; all {len(DATASETS)} datasets the build reads answer")
    flows = requests.get(f"{PBI}/groups/{WORKSPACE}/dataflows", headers=headers, timeout=60)
    flow_list = flows.json().get("value", []) if flows.status_code == 200 else []
    dataflow = next((f for f in flow_list if f["name"] == DATAFLOW), None)
    if dataflow is None:
        report("FIX", f"Dataflow {DATAFLOW}: not visible ({flows.status_code})")
    else:
        import build_rules_dataflow as rules

        definition = requests.get(f"{PBI}/groups/{WORKSPACE}/dataflows/{dataflow['objectId']}", headers=headers, timeout=120)
        reads = rules.location_of(*rules.deployed_pull(definition.json()["pbi:mashup"]["document"])) if definition.ok else None
        report("OK" if reads == config.PULL_LOCATION else "FIX", f"Dataflow {DATAFLOW}: reads the pull from {reads or 'unknown'}"
               + (", as [pull] location says" if reads == config.PULL_LOCATION else
                  f", but [pull] location is {config.PULL_LOCATION}: the product owner runs tools\\pull_location.py"))
    model = requests.get(f"{FABRIC}/workspaces/{WORKSPACE}/semanticModels/00000000-0000-0000-0000-000000000000",
                         headers=headers, timeout=60)
    report("OK" if model.status_code == 200 else "FIX", "Fabric API (the BRANDD report's weekly update): "
           + ("answers" if model.status_code == 200 else f"{model.status_code} {model.text[:150]}"))


def fonts() -> None:
    """Mulish, the decks' font: PowerPoint makes the PDFs with the fonts on the PC (setup installs it for the account)."""
    folders = [Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts",
               Path(os.environ.get("LOCALAPPDATA", "")) / "Microsoft" / "Windows" / "Fonts"]
    have = {p.name.lower() for folder in folders if folder.exists() for p in folder.iterdir()}
    missing = [f.name for f in sorted((SETUP / "fonts").glob("*.ttf")) if f.name.lower() not in have]
    report("FIX" if missing else "OK", "Mulish, the decks' font: " + (f"{len(missing)} of its files missing (e.g. {missing[0]}): "
           "run Set up this PC.cmd, which installs it" if missing else "on this PC"))


def powerpoint() -> None:
    if not have("win32com.client"):
        version = powershell("$p = New-Object -ComObject PowerPoint.Application; $v = $p.Version; "
                             "if ($p.Presentations.Count -eq 0) { $p.Quit() }; $v")
        report("OK" if version else "FIX", f"PowerPoint {version} (makes the PDFs, no window; checked without Python's "
               "packages)" if version else "PowerPoint: not found on this PC (it makes the PDFs)")
        return
    import pythoncom
    import win32com.client
    pythoncom.CoInitialize()
    try:
        win32com.client.GetActiveObject("PowerPoint.Application")
        was_running = True
    except pythoncom.com_error:
        was_running = False
    app = win32com.client.Dispatch("PowerPoint.Application")
    version = app.Version
    if not was_running and app.Presentations.Count == 0:
        app.Quit()
    report("OK", f"PowerPoint {version} (makes the PDFs, no window)")


def excel() -> None:
    """Excel saves the formulas' results in Jordan Lee's XGS Brand Ambassador KPI workbook at a period's end (13 November
    2026), so a preview shows its %s and red/green; checked hidden, in an instance of its own."""
    if not have("win32com.client"):
        version = powershell("$x = New-Object -ComObject Excel.Application; $v = $x.Version; $x.Quit(); $v")
        report("OK" if version else "FIX", f"Excel {version} (saves the XGS Brand Ambassador workbook's results; checked "
               "without Python's packages)" if version else "Excel: not found on this PC (it saves the XGS Brand Ambassador "
               "workbook's results at a period's end)")
        return
    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()
    app = win32com.client.DispatchEx("Excel.Application")
    try:
        version = app.Version
    finally:
        app.Quit()
    report("OK", f"Excel {version} (saves the XGS Brand Ambassador workbook's results, no window)")


def outlook() -> None:
    """Outlook sends the summary email. Optional (13 November 2026), so OK or a NOTE, never a FIX: down, not set up or
    waiting on a message, the scorecards are still made and saved."""
    try:
        sender, unresolved = outlook_state()
    except subprocess.TimeoutExpired:
        report("NOTE", f"Outlook (optional): didn't answer in {OUTLOOK_SECONDS} seconds: it may be waiting on a message "
               f"(open Outlook and look) or be down; {WITHOUT_OUTLOOK}")
        return
    except Exception as error:  # noqa: BLE001 - Outlook unavailable or not set up
        report("NOTE", f"Outlook (optional): can't be used on this PC now ({type(error).__name__}: {str(error)[:200]}); "
               + WITHOUT_OUTLOOK)
        return
    if sender is None:
        report("NOTE", f"Outlook (optional): not found or not set up on this PC; {WITHOUT_OUTLOOK}")
    elif unresolved:
        report("NOTE", f"Outlook (optional): sends as {sender}, but can't find {', '.join(unresolved)} ([email] to in "
               f"scorecard_settings.toml); until it can, {WITHOUT_OUTLOOK}")
    else:
        report("OK", f"Outlook: sends as {sender}; every recipient found")


def outlook_state() -> tuple[str | None, list[str]]:
    """Outlook's sending account (None when it isn't there or set up) and the [email] addresses it can't find. Through
    PowerShell, which needs no Python packages, given OUTLOOK_SECONDS: Outlook waiting on a message doesn't answer at all,
    and the check would wait for ever (13 November 2026)."""
    addresses = [a.strip() for a in (config.email_to() or "").split(";") if a.strip()]
    found = powershell("try { $n = (New-Object -ComObject Outlook.Application -ErrorAction Stop).GetNamespace('MAPI'); "
                       "'SENDER|' + $(if ($n.Accounts.Count) { $n.Accounts.Item(1).SmtpAddress } else { '?' }); "
                       + "".join(f"$r = $n.CreateRecipient('{a}'); if (-not $r.Resolve()) {{ 'MISSING|{a}' }}; " for a in addresses)
                       + "} catch { 'ERROR|' + $_.Exception.Message }", timeout=OUTLOOK_SECONDS)
    error = next((line.split("|", 1)[1] for line in found.splitlines() if line.startswith("ERROR|")), None)
    if error:
        raise RuntimeError(" ".join(error.split()))
    sender = next((line.split("|", 1)[1] for line in found.splitlines() if line.startswith("SENDER|")), None)
    unresolved = [line.split("|", 1)[1] for line in found.splitlines() if line.startswith("MISSING|")]
    return sender, unresolved


def tasks() -> None:
    kit = str(config.KIT).lower()
    for name in TASKS:
        result = subprocess.run(["powershell", "-NoProfile", "-Command",
                                 f"$t = Get-ScheduledTask -TaskName '{name}' -ErrorAction SilentlyContinue; "
                                 "if ($t) { $i = $t | Get-ScheduledTaskInfo; "
                                 "'{0}|{1:ddd dd MMM HH:mm}|{2} {3}' -f $t.State, $i.NextRunTime, $t.Actions[0].Execute, $t.Actions[0].Arguments }"],
                                capture_output=True, text=True)
        line = result.stdout.strip()
        if not line:
            report("FIX", f"Task '{name}' isn't registered for {os.environ.get('USERNAME')}: run Set up this PC.cmd")
            continue
        state, next_run, action = line.split("|", 2)
        where = "the kit" if kit in action.lower() else f"another copy ({action[:160]})"
        report("OK" if state != "Disabled" else "FIX", f"Task '{name}': {state}, next {next_run}, runs {where}")


def disk() -> None:
    config.STAGING.mkdir(parents=True, exist_ok=True)
    probe = config.STAGING / ".preflight"
    probe.write_text("ok", encoding="utf-8")
    probe.unlink()
    free = shutil.disk_usage(config.STAGING).free / 1e9
    report("OK" if free >= 3 else "FIX", f"Build folder {config.STAGING}: {free:.0f} GB free" + ("" if free >= 3 else " (3 GB needed)"))


def main() -> int:
    out(f"Client scorecards preflight: {os.environ.get('USERNAME')} on {os.environ.get('COMPUTERNAME')}, "
        f"{dt.datetime.now():%a %d %b %Y %H:%M}, Python {sys.version.split()[0]}\n")
    check("Python", python_and_packages)
    check("Kit", kit_place)
    check("Settings", settings_and_runner)
    check("Pull folder", pull_folder)
    check("Writing to the kit and the Pull folder (edit rights on the shared team site needed)", can_write)
    check("Field System (company network or VPN needed)", field_system)
    check("Power BI", power_bi)
    check("PowerPoint", powerpoint)
    check("Excel", excel)
    check("Fonts", fonts)
    check("Outlook", outlook)
    check("Tasks", tasks)
    check("Build folder", disk)
    out(f"\n{counts['OK']} OK, {counts['FIX']} to fix, {counts['NOTE']} notes")
    try:   # the kit's logs folder syncs to the shared team site, so the product owner can read the last check from any PC
        config.LOGS.mkdir(parents=True, exist_ok=True)
        (config.LOGS / f"preflight_{os.environ.get('USERNAME', 'user')}.txt").write_text("\n".join(lines) + "\n", encoding="utf-8")
    except OSError:
        pass
    return 1 if counts["FIX"] else 0


if __name__ == "__main__":
    sys.exit(main())
