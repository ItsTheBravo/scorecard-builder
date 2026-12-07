"""Copy the Scorecard Builder, and everything it runs, into the kit on the shared team site, so another PC can run the scorecards.

Why: the morning pull and the Monday build ran only on the product owner's laptop. The kit lets another PC run them, first a colleague's while the product owner is on leave from 16 November 2026 ("find some way to get a colleague to be
able to run this himself").

The kit, BI Team - Documents > General > Vendor > Reporting > Scorecard Builder, mirrors the product owner's folders, so every
script finds the others beside it (scorecard_config.py):
  Scorecard_Builder\\                                 the build: code, the face model, saved inputs, kit_setup\\
  ROI Distribution Model\\tools\\  the morning pull and the Power BI and Field System helpers
  streamlit-semantic-dashboard\\                      the app's code, journey plans and week locks (no tests, caches or exports)
  XGS\\                                               auth.py, the XGS scorecard, the BRANDD refresh and the BRANDD report's project
  Set up this PC.cmd, Run Client scorecards now.cmd, READ ME FIRST.txt   from Scorecard_Builder\\kit_setup

What is copied when:
  code and assets  every run, when the product owner's file differs. A kit file changed since it was copied (newer than the product owner's)
                   is left alone and listed, so a fix made in the kit is never lost: --take-back brings it here first.
  saved inputs     the JSONs and sources\\ beside the build, from whichever copy runs the build: from here while
                   the product owner's PC is the runner ([runner] in the settings), never once another PC is.
  settings         scorecard_settings.toml once, when the kit has none. Every PC then reads the kit's
                   (scorecard_config.SETTINGS_FILE), so the settings are changed there.

Usage:  py -3 make_kit.py              refresh the kit
        py -3 make_kit.py --check      list what would change; copy nothing
        py -3 make_kit.py --take-back  the other way, when the product owner is back: kit code that is newer, and the saved inputs
"""
from __future__ import annotations

import argparse
import os
import shutil
import sys
from dataclasses import dataclass
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import scorecard_config as config  # noqa: E402

KIT = config.REPORTING / "Scorecard Builder"
SKIP = {"__pycache__", ".pytest_cache", ".cache", ".git", "tests"}   # folders never copied, at any depth
TOLERANCE = 2   # seconds: copies and OneDrive round modified times
# SharePoint writes its own properties into the Office files it stores and keeps their modified time (11 November 2026:
# the kit's journey plan grew 3,350 bytes), so for these the modified time alone says whether two copies differ.
OFFICE = {".xlsx", ".xlsm", ".docx", ".pptx"}


@dataclass(frozen=True)
class Part:
    source: Path
    target: str                       # its folder in the kit
    code: tuple[str, ...] = ()        # glob patterns under source; "x/**/*" for a whole folder
    state: tuple[str, ...] = ()
    settings: tuple[str, ...] = ()


PARTS = (
    Part(HERE, "Scorecard_Builder", code=("*.py", "_boot/*", "models/*", "kit_setup/*", "kit_setup/fonts/*"),
         state=("*.json", "sources/*"), settings=("scorecard_settings.toml",)),
    Part(config.TOOLS, "ROI Distribution Model/tools",
         code=("*.py", "*.ps1", "*.js", "sql/*", "direct/**/*")),
    Part(config.APP, "streamlit-semantic-dashboard",
         code=("*.py", "requirements.txt", "reference_data/*", "journey-plans/**/*", "distribution-week-locks/*")),
    Part(config.XGS, "XGS", code=("auth.py",)),
    Part(config.XGS / "XGS_Distribution_Scorecard", "XGS/XGS_Distribution_Scorecard", code=("*.py", "assets/**/*")),
    Part(config.XGS / "XGS_BA_Scorecard", "XGS/XGS_BA_Scorecard", code=("*.py", "assets/*")),
    Part(config.XGS / "Client_brandd_OffLicence_refresh", "XGS/Client_brandd_OffLicence_refresh",
         code=("*.py", "*.ps1", "service_parts/**/*")),
    Part(config.XGS / "Client_brandd_OffLicence", "XGS/Client_brandd_OffLicence", code=("**/*",)),
)
# At the kit's top, where whoever sets up a PC looks first
ROOT_FILES = ("Set up this PC.cmd", "Run Client scorecards now.cmd", "READ ME FIRST.txt")


def files(root: Path, patterns: tuple[str, ...]) -> dict[str, Path]:
    found = {}
    for pattern in patterns:
        for path in root.glob(pattern):
            rel = path.relative_to(root)
            if path.is_file() and path.suffix != ".pyc" and not SKIP.intersection(rel.parts[:-1]):
                found[rel.as_posix()] = path
    return found


def same(a: Path, b: Path) -> bool:
    sa, sb = a.stat(), b.stat()
    if abs(sa.st_mtime - sb.st_mtime) > TOLERANCE:
        return False
    return a.suffix.lower() in OFFICE or sa.st_size == sb.st_size


def newer(a: Path, b: Path) -> bool:
    return a.stat().st_mtime > b.stat().st_mtime + TOLERANCE


def plan_refresh() -> tuple[list[tuple[Path, Path, str]], list[str], str]:
    """(copies as source, target, why), kit files left alone, and the note on saved inputs."""
    runner = config.runner()
    here_runs = runner is None or runner.lower() == os.environ.get("USERNAME", "").lower()
    copies, kept = [], []
    for part in PARTS:
        target_root = KIT / part.target
        for rel, source in files(part.source, part.code).items():
            target = target_root / rel
            if not target.exists():
                copies.append((source, target, "new"))
            elif same(source, target):
                continue
            elif newer(target, source):
                kept.append(f"{part.target}/{rel}")
            else:
                copies.append((source, target, "updated"))
        if here_runs:
            for rel, source in files(part.source, part.state).items():
                target = target_root / rel
                if not target.exists() or newer(source, target):
                    copies.append((source, target, "saved input"))
        for rel, source in files(part.source, part.settings).items():
            target = target_root / rel
            if not target.exists():
                copies.append((source, target, "settings (first copy)"))
    for name in ROOT_FILES:
        source, target = HERE / "kit_setup" / name, KIT / name
        if source.exists() and (not target.exists() or not same(source, target)):
            copies.append((source, target, "new" if not target.exists() else "updated"))
    note = ("saved inputs: copied when newer (this PC is the runner)" if here_runs
            else f"saved inputs: left alone ({runner}'s PC runs the build; --take-back brings them here)")
    return copies, kept, note


def plan_take_back() -> list[tuple[Path, Path, str]]:
    copies = []
    for part in PARTS:
        kit_root = KIT / part.target
        if not kit_root.exists():
            continue
        for rel, kit_file in files(kit_root, part.code).items():
            mine = part.source / rel
            if mine.exists() and newer(kit_file, mine):
                copies.append((kit_file, mine, "code changed in the kit"))
        for rel, kit_file in files(kit_root, part.state).items():
            mine = part.source / rel
            if not mine.exists() or newer(kit_file, mine):
                copies.append((kit_file, mine, "saved input"))
    return copies


def copy(copies: list[tuple[Path, Path, str]], check: bool) -> None:
    for source, target, why in copies:
        print(f"  {why:22} {target}")
        if not check:
            target.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(source, target)


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--check", action="store_true", help="list what would change; copy nothing")
    parser.add_argument("--take-back", action="store_true", help="copy kit code that is newer, and the saved inputs, back here")
    args = parser.parse_args()
    if not config.REPORTING.exists():
        print(f"Reporting isn't on this PC ({config.REPORTING}): sync it first.")
        return 1
    if HERE.parent == KIT:
        print("This is the kit's own copy: run make_kit.py from the product owner's Scorecard_Builder.")
        return 1
    if args.take_back:
        copies = plan_take_back()
        print(f"Take back from {KIT}: {len(copies)} file(s){' (check only)' if args.check else ''}")
        copy(copies, args.check)
        if not args.check:
            print(f"Done. When this PC runs the scorecards again, set [runner] user in {config.SETTINGS_FILE}.")
        return 0
    copies, kept, note = plan_refresh()
    print(f"Kit: {KIT}\n{len(copies)} file(s) to copy{' (check only)' if args.check else ''}; {note}")
    copy(copies, args.check)
    if kept:
        print(f"\nChanged in the kit since it was copied, so left alone ({len(kept)}): run --take-back first, then this again")
        for rel in kept:
            print(f"  {rel}")
    size = sum(p.stat().st_size for p in KIT.rglob("*") if p.is_file()) / 1e6 if KIT.exists() else 0
    print(f"\nKit size: {size:.1f} MB")
    return 2 if kept else 0


if __name__ == "__main__":
    sys.exit(main())
