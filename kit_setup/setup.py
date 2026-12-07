"""Set this PC up to run the Client scorecards from the kit ("Set up this PC.cmd" runs this). Safe to run again.

1. installs the Python packages the scorecards use (requirements.txt: the versions on the product owner's laptop);
2. installs Mulish, the decks' font, for your account if this PC hasn't got it (fonts\\, SIL Open Font Licence):
   PowerPoint makes the PDFs with it, and without it would put another font in every slide;
3. keeps the kit on this PC (OneDrive "Always keep on this device"), so the 07:00 and 07:30 tasks never wait for a download;
4. finds the Pull folder: while [pull] location is "share", its copy beside the kit on the shared team site; otherwise
   the product owner's Data\\Pull, added to your OneDrive as a shortcut, saved in %LOCALAPPDATA%\\ClientScorecards\\machine.toml;
5. signs you in to Power BI once, if this PC has no saved sign-in (a code to enter at microsoft.com/devicelogin);
6. registers two Windows tasks for your account: the morning pull (daily 07:00) and the Monday build (07:30), which do
   their work only on the PC [runner] names;
7. puts "Run Client scorecards now" on your desktop: it makes the scorecards there and then, on this PC, any time
   (optional: the same command is in the kit's folder);
8. runs preflight.py, which checks everything the Monday run needs.

Every step runs, whatever an earlier one did, and the checks always run ("the whole audit
needs to run to see what he needs for set up"). It ends with everything the PC still needs, then the optional things it
hasn't got: the desktop shortcut, and Outlook, which emails the summary (without Outlook
the scorecards are still made and saved, and the summary is saved in the kit's logs). It saves the whole report
in the kit's Scorecard_Builder\\logs\\setup_<account>.txt, which syncs to the shared team site (this PC's
%LOCALAPPDATA%\\ClientScorecards if the kit can't be written to). A sign-in code is left out of the saved copy.
"""
from __future__ import annotations

import datetime as dt
import importlib.util
import os
import re
import subprocess
import sys
from pathlib import Path

SETUP = Path(__file__).resolve().parent
BUILDER = SETUP.parent
KIT = BUILDER.parent
TOOLS = KIT / "ROI Distribution Model" / "tools"
APP = KIT / "streamlit-semantic-dashboard"
USER = os.environ.get("USERNAME", "")
LOG_NAME = f"setup_{USER or 'user'}.txt"
problems: list[str] = []
optional: list[str] = []   # optional steps not done: listed at the end, but not as things the PC still needs


def say(text: str = "") -> None:
    print(text, flush=True)


class Tee:
    """What setup prints goes to the window and to the log; a sign-in code goes to the window only."""

    def __init__(self, stream, log):
        self.stream, self.log = stream, log

    def write(self, text: str) -> int:
        self.stream.write(text)
        self.log.write(re.sub(r"(enter the code )\S+", r"\1(shown on screen only)", text))
        self.log.flush()
        return len(text)

    def flush(self) -> None:
        self.stream.flush()

    def __getattr__(self, name):
        return getattr(self.stream, name)


def open_log():
    """The report's file: the kit's logs folder, which syncs to the shared team site, else this PC's own folder."""
    for folder in (BUILDER / "logs", Path(os.environ.get("LOCALAPPDATA") or Path.home()) / "ClientScorecards"):
        try:
            folder.mkdir(parents=True, exist_ok=True)
            path = folder / LOG_NAME
            return path, path.open("w", encoding="utf-8")
        except OSError:
            continue
    return None, None


def run(args: list[str], **kwargs) -> tuple[int, list[str]]:
    """A command, its output shown and logged line by line as it comes."""
    process = subprocess.Popen(args, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True, encoding="utf-8",
                               errors="replace", env={**os.environ, "PYTHONIOENCODING": "utf-8"}, **kwargs)
    lines = []
    for line in process.stdout:
        print(line, end="", flush=True)
        lines.append(line.rstrip())
    return process.wait(), lines


def step(title: str, function, optional_hint: str = "") -> None:
    """One setup step; if it can't finish, say why and go on to the next. A step given `optional_hint` is optional: if it
    can't finish, it's listed at the end with the hint, not as something the PC still needs."""
    say(title)
    try:
        function()
    except SystemExit as stop:
        problem(title, str(stop), optional_hint)
    except Exception as error:  # noqa: BLE001 - every step runs, whatever an earlier one did
        problem(title, f"{type(error).__name__}: {str(error)[:300]}", optional_hint)


def problem(title: str, text: str, optional_hint: str = "") -> None:
    text = " ".join(text.split()) or "stopped"
    name = title.split('. ', 1)[-1].split(' (')[0]
    if optional_hint:
        optional.append(f"{name}: {text.rstrip('.')}. {optional_hint}")
        say(f"   NOT DONE (optional): {text}")
    else:
        problems.append(f"{name}: {text}")
        say(f"   NOT DONE: {text}")


def packages() -> None:
    code, _ = run([sys.executable, "-m", "pip", "install", "--disable-pip-version-check",
                   "-r", str(SETUP / "requirements.txt")])
    if code:
        raise SystemExit("pip couldn't install them: see its messages above (on the company network or VPN?)")
    say("   done")


def font_folders() -> list[Path]:
    """The PC's fonts folder and this account's (where a font goes without administrator rights)."""
    return [Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts",
            Path(os.environ.get("LOCALAPPDATA", "")) / "Microsoft" / "Windows" / "Fonts"]


def install_fonts() -> None:
    """Mulish, the decks' font (12 November 2026: the decks use it on every slide, and PowerPoint makes the PDFs with the
    fonts on the PC): each of the kit's Mulish files this PC hasn't got is copied to the account's fonts folder and
    registered for the account, which needs no administrator rights."""
    import ctypes
    import shutil
    import winreg

    from PIL import ImageFont

    have = {p.name.lower() for folder in font_folders() if folder.exists() for p in folder.iterdir()}
    target = font_folders()[1]
    added = []
    with winreg.CreateKey(winreg.HKEY_CURRENT_USER, r"Software\Microsoft\Windows NT\CurrentVersion\Fonts") as key:
        for font in sorted((SETUP / "fonts").glob("*.ttf")):
            if font.name.lower() in have:
                continue
            target.mkdir(parents=True, exist_ok=True)
            installed = target / font.name
            shutil.copy2(font, installed)
            family, style = ImageFont.truetype(str(installed), 12).getname()
            winreg.SetValueEx(key, f"{family} {style} (TrueType)", 0, winreg.REG_SZ, str(installed))
            ctypes.windll.gdi32.AddFontResourceW(str(installed))
            added.append(font.stem)
    if added:
        ctypes.windll.user32.SendMessageTimeoutW(0xFFFF, 0x001D, 0, 0, 0x0002, 1000, None)   # WM_FONTCHANGE, to every window
        say(f"   Mulish, the decks' font: installed for {USER} ({len(added)} files). If PowerPoint is open, close it once.")
    else:
        say("   Mulish, the decks' font: already on this PC")


def keep_on_pc() -> None:
    sys.path.insert(0, str(BUILDER))
    import scorecard_config as config

    if not config.WEEKLIES.is_dir() or config.REPORTING != KIT.parent:
        raise SystemExit(f"   The kit must be in Reporting, beside Weeklies ({KIT.parent / 'Weeklies'} isn't there): "
                         "on the shared team site select Documents > General > Vendor > Reporting and choose "
                         "'Add shortcut to My files' (or Sync), then run setup from that copy of the kit.")
    for args in (["attrib", "+P", "-U", str(KIT)], ["attrib", "+P", "-U", "/S", "/D", str(KIT / "*")]):
        subprocess.run(args, capture_output=True, text=True)
    say(f"   {KIT}")


def pull_folder() -> None:
    sys.path.insert(0, str(BUILDER))
    import scorecard_config as config

    if config.PULL_LOCATION == "share":
        # The pull's copy on the shared team site, beside the kit, while the product owner is away (11 November 2026)
        if not (config.PULL_FOLDER / "_manifest.json").exists():
            raise SystemExit(f"   Not here yet: {config.PULL_FOLDER}. It's in the kit's folder on the shared team site: wait for "
                             "OneDrive to finish syncing Reporting, then run setup again.")
        say(f"   {config.PULL_FOLDER} (on the shared team site, beside the kit)")
        return
    if config.PULL_FOLDER.is_dir() and (config.PULL_FOLDER / "_manifest.json").exists():
        say(f"   {config.PULL_FOLDER}")
        return
    roots = dict.fromkeys(Path(os.environ[v]) for v in ("OneDriveCommercial", "OneDrive") if os.environ.get(v))
    found = []
    for root in roots:
        for pattern in ("Pull", "*/Pull", "*/*/Pull", "*/*/*/Pull", "*/*/*/*/Pull", "*/*/*/*/*/Pull"):
            found += [p for p in root.glob(pattern) if (p / "_manifest.json").exists() and (p / "pull_log.txt").exists()]
    found = list(dict.fromkeys(found))
    if not found:
        raise SystemExit("   Not found. the product owner shares his Pull folder with you; open it in OneDrive on the web (Shared), "
                         "choose 'Add shortcut to My files', wait a minute for it to appear in File Explorer, then run setup again.")
    if len(found) > 1:
        for number, path in enumerate(found, 1):
            say(f"   {number}. {path}")
        choice = found[int(input("   Which is the product owner's Pull folder (number)? ").strip()) - 1]
    else:
        choice = found[0]
    config.MACHINE_FILE.parent.mkdir(parents=True, exist_ok=True)
    config.MACHINE_FILE.write_text(
        f"# This PC's own settings for the Client scorecards, written by the kit's setup on {dt.date.today():%d %B %Y}.\n"
        "# The shared Pull folder (the product owner's Data\\Pull: the dashboard's dataflow reads it), as this PC sees it.\n"
        f"pull_folder = '{choice}'\n", encoding="utf-8")
    say(f"   {choice} (saved in {config.MACHINE_FILE})")


def sign_in() -> None:
    sys.path.insert(0, str(TOOLS))
    import auth  # tools\auth.py: the silent sign-in every scorecard step uses

    try:
        auth.get_token()
        say("   already signed in on this PC")
        return
    except FileNotFoundError:
        reason = "none saved yet"
    except Exception as error:  # noqa: BLE001 - no account in the cache, or a sign-in that has expired
        reason = "none saved yet" if "No cached account" in str(error) else f"the saved one didn't work: {error}"
    say(f"   This PC has no working Power BI sign-in for {USER} ({reason}), so you sign in once now; after that the")
    say("   scorecards sign in silently. Open the page below in your browser, enter the code and sign in as yourself.")
    sys.path.insert(0, str(APP))
    spec = importlib.util.spec_from_file_location("app_auth", APP / "auth.py")
    app_auth = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(app_auth)
    app_auth.get_token(allow_interactive=True)
    auth.get_token()
    say("   signed in")


def task_action(name: str) -> str | None:
    """What an existing Windows task of this account runs, or None when there is no such task."""
    result = subprocess.run(["powershell", "-NoProfile", "-Command",
                             f"(Get-ScheduledTask -TaskName '{name}' -ErrorAction SilentlyContinue).Actions | "
                             "ForEach-Object { $_.Execute + ' ' + $_.Arguments }"], capture_output=True, text=True)
    return result.stdout.strip() or None


def tasks() -> None:
    failed = []
    for script, name in ((TOOLS / "pull_field_system.py", "Client ROI morning pull"),
                         (BUILDER / "build_scorecards.py", "Client scorecards build")):
        current = task_action(name)
        # A task that runs another copy (the product owner's own) is his to change, not the kit's
        if current and str(KIT).lower() not in current.lower():
            say(f"   {name}: kept, it runs another copy ({current[:200]})")
            continue
        result = subprocess.run([sys.executable, str(script), "--install-task"], capture_output=True, text=True,
                                encoding="utf-8", errors="replace", cwd=str(script.parent),
                                env={**os.environ, "PYTHONIOENCODING": "utf-8"})
        say(f"   {name}: {(result.stdout or result.stderr).strip()[-300:]}")
        if result.returncode:
            failed.append(name)
    if failed:
        raise SystemExit(f"not registered: {', '.join(failed)} (see above)")


def shortcut(folder: Path | None = None) -> None:
    """"Run Client scorecards now" on the desktop (or in `folder`), made by Windows' own WScript.Shell through PowerShell.
    Not through pywin32: step 1 installs it, and this Python can't import it until it starts again (13 November 2026, a
    first setup on a new PC: "No module named 'pywintypes'")."""
    target = KIT / "Run Client scorecards now.cmd"
    if not target.exists():
        raise SystemExit(f"{target.name} isn't in the kit's folder ({KIT})")
    quote = lambda text: str(text).replace("'", "''")  # noqa: E731  (inside PowerShell's single quotes)
    # The kit's run-now command (12 November 2026): asks before replacing a week in Weeklies, then makes the scorecards in
    # the background and emails them, on this PC whichever PC runs the Monday task
    description = "Makes the Client scorecards now: refreshes the data, makes last week's decks and emails the PDFs"
    where = f"'{quote(folder)}'" if folder else "$s.SpecialFolders('Desktop')"
    script = ("$s = New-Object -ComObject WScript.Shell; "
              f"$p = Join-Path ({where}) 'Run Client scorecards now.lnk'; $l = $s.CreateShortcut($p); "
              f"$l.TargetPath = '{quote(target)}'; $l.Arguments = ''; $l.WorkingDirectory = '{quote(KIT)}'; "
              f"$l.WindowStyle = 1; $l.Description = '{quote(description)}'; $l.Save(); "
              "if (Test-Path -LiteralPath $p) { $p } else { throw \"not saved: $p\" }")
    result = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", script],
                            capture_output=True, text=True, errors="replace", timeout=120)
    made = result.stdout.strip().splitlines()
    if result.returncode or not made:
        raise SystemExit(" ".join((result.stderr or result.stdout or "PowerShell gave no answer").split())[:300])
    say(f"   {made[-1]}")


def main() -> int:
    log_path, log = open_log()
    if log:
        sys.stdout, sys.stderr = Tee(sys.__stdout__, log), Tee(sys.__stderr__, log)
    say(f"Client scorecards setup: {USER} on {os.environ.get('COMPUTERNAME')}, {dt.datetime.now():%a %d %b %Y %H:%M}; "
        f"Python {sys.version.split()[0]} ({sys.executable})")
    say(f"Kit: {KIT}\n")
    step("1. Python packages (a few minutes the first time)", packages)
    step("2. Mulish, the decks' font", install_fonts)
    step("3. Keeping the kit on this PC", keep_on_pc)
    step("4. The Pull folder", pull_folder)
    step("5. Power BI sign-in", sign_in)
    step("6. The Windows tasks (your account; they run hidden)", tasks)
    step("7. Desktop shortcut (optional)", shortcut,
         optional_hint="Not needed: \"Run Client scorecards now\" in the kit's folder does the same")
    say("\n8. Checking everything\n")
    _, lines = run([sys.executable, str(SETUP / "preflight.py")])
    fixes = [line[4:].strip() for line in lines if line.startswith("FIX")]
    # Outlook is optional (13 November 2026): preflight gives it a NOTE marked "(optional)", never a FIX
    optional_checks = [line[4:].strip() for line in lines if line.startswith("NOTE") and "(optional)" in line]
    say("\n" + "=" * 100)
    if problems or fixes:
        say(f"This PC still needs {len(problems) + len(fixes)} thing(s) doing:")
        for text in problems + fixes:
            say(f"  - {text}")
        say("\nDo what you can, then run Set up this PC.cmd again: it is safe to run as often as needed.")
    else:
        say("All set: everything the scorecards need is done and checked.")
        where = ("in the kit's folder" if any(text.startswith("Desktop shortcut") for text in optional)
                 else "on the desktop (or in the kit's folder)")
        say(f'To make the scorecards now, any time: double-click "Run Client scorecards now" {where}.')
    if optional or optional_checks:
        say("\nOptional, so not needed (the scorecards are made, checked and saved without them):")
        for text in optional + optional_checks:
            say(f"  - {text}")
    if log_path:
        shared = log_path.is_relative_to(KIT)
        say(f"\nThis report is saved in {log_path}" + (" (in the kit, so the product owner can read it on the shared team site)." if shared
                                                       else " (the kit couldn't be written to)."))
    return 1 if problems or fixes else 0


if __name__ == "__main__":
    sys.exit(main())
