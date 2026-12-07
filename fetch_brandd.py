"""BRANDD by group and week from the Off Licence dashboard (Client_brandd_OffLicence), for the weekly and period decks.

Basis: every off-licence store in the group is in the base; a flavour counts when it was on
shelf at the store's latest BRANDD check by the end of the week. Stores never checked (reps answering "No" to "Are you
capturing BRANDD distribution?") count as not stocked. Only complete weeks are written.
Groups: the retailer groups and wholesalers named in the settings, plus combined groups for the period badge decks. Each group lists
a badge once, and a store has one badge, so no group counts a store twice.

Usage: py -3 fetch_brandd.py [--desktop]
  writes decks/brandd_series.json: group -> "W41" -> universe, LEMON, GRAPEFRUIT, PEACH (%), brand (their mean), and
  that week's checks: checked (stores with a BRANDD check), gained / lost (stores whose check had the flavour on shelf
  when their previous check didn't, and the reverse; a store's first check counts against "not stocked").
  --desktop reads the PBIP open in Power BI Desktop instead of the published model.
"""
from __future__ import annotations

import json
import re
import subprocess
import sys
from datetime import date
from pathlib import Path

import pandas as pd
import requests

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
from scorecard_config import TOOLS  # noqa: E402

sys.path.insert(0, str(TOOLS))
from auth import get_token  # noqa: E402

DATASET = "00000000-0000-0000-0000-000000000000"   # Client_brandd_OffLicence (AgencyIRE - Client)
PBIP = "Client_brandd_OffLicence.pbip"
YEAR = 2026
RetailerD = ("BANNERJ", "BANNERG", "BANNERM", "BANNERK", "BANNERQ", "BANNERO")   # "Bannero is RetailerD"; Fresh isn't
GROUPS = {"WHS": ("RETAILERC", "RETAILERB"), "RetailerD": RetailerD, "RETAILERC": ("RETAILERC",),
          "RETAILERB": ("RETAILERB",), "RETAILER_A": ("RETAILER_A",), "RETAILER_E": ("RETAILER_E",),
          # the period badge decks' sections (period_sections.deck_sections; )
          "WHS ALL": ("RETAILERC", "RETAILERB", "BANNERF"), "RetailerD ALL": RetailerD + ("FRESH",),
          "BANNERJ": ("BANNERJ",), "BANNERF": ("BANNERF",)}
assert all(len(set(badges)) == len(badges) for badges in GROUPS.values()), "a group lists a badge twice"
FLAVOURS = ("LEMON", "GRAPEFRUIT", "PEACH")   # the order of the flags in Stores[Check History]


def weekly_checks(histories) -> dict[str, dict]:
    """Per ISO week: stores with a BRANDD check, and stores gaining / losing each flavour against their previous check.
    Stores[Check History] holds every check as yyyymmdd + three flags (Lemon, Grapefruit, Peach), joined by '|'."""
    out: dict[str, dict] = {}
    for history in histories:
        if not isinstance(history, str) or not history.strip():
            continue
        entries = sorted((int(item[:8]), item[-3:]) for item in history.split("|") if len(item) >= 11)
        weeks: dict[int, list] = {}
        for day, flags in entries:
            iso = date(day // 10000, day // 100 % 100, day % 100).isocalendar()
            if iso.year == YEAR:
                weeks.setdefault(iso.week, []).append((day, flags))
        for week, inside in weeks.items():
            monday = date.fromisocalendar(YEAR, week, 1)
            start = monday.year * 10000 + monday.month * 100 + monday.day
            before = [flags for day, flags in entries if day < start]
            was, now = (before[-1] if before else "000"), max(inside)[1]
            slot = out.setdefault(f"W{week}", {"checked": 0, "gained": dict.fromkeys(FLAVOURS, 0), "lost": dict.fromkeys(FLAVOURS, 0)})
            slot["checked"] += 1
            for i, flavour in enumerate(FLAVOURS):
                slot["gained"][flavour] += now[i] == "1" and was[i] != "1"
                slot["lost"][flavour] += now[i] != "1" and was[i] == "1"
    return out


def published(query: str) -> pd.DataFrame:
    response = requests.post(f"https://api.powerbi.com/v1.0/myorg/datasets/{DATASET}/executeQueries",
                             headers={"Authorization": f"Bearer {get_token()}", "Content-Type": "application/json"},
                             json={"queries": [{"query": query}], "serializerSettings": {"includeNulls": True}}, timeout=300)
    response.raise_for_status()
    return pd.DataFrame(response.json()["results"][0]["tables"][0]["rows"])


def desktop() -> callable:
    from reconcile_with_streamlit import dax
    script = (f"$d = Get-CimInstance Win32_Process -Filter \"Name='PBIDesktop.exe'\" | Where-Object {{ $_.CommandLine -like '*{PBIP}*' }} | Select-Object -First 1;"
              "$m = Get-CimInstance Win32_Process -Filter \"Name='msmdsrv.exe'\" | Where-Object { $_.ParentProcessId -eq $d.ProcessId } | Select-Object -First 1;"
              "(Get-NetTCPConnection -OwningProcess $m.ProcessId -State Listen | Select-Object -First 1).LocalPort")
    port = subprocess.run(["powershell", "-NoProfile", "-Command", script], capture_output=True, text=True).stdout.strip()
    if not port:
        raise SystemExit(f"Open {PBIP} in Power BI Desktop first.")
    return lambda query: dax(int(port.splitlines()[-1]), query)


def main() -> int:
    run = desktop() if "--desktop" in sys.argv[1:] else published
    stores = run("EVALUATE SELECTCOLUMNS ( Stores, \"Badge\", Stores[Badge], \"History\", Stores[Check History] )")
    stores.columns = ["Badge", "History"]
    series: dict[str, dict] = {}
    for group, badges in GROUPS.items():
        scope = "TREATAS ( { " + ", ".join(json.dumps(b) for b in badges) + " }, Stores[Badge] )"
        universe = run(f"EVALUATE ROW ( \"OL\", CALCULATE ( [Off-Licence Stores], {scope} ) )")
        weeks = run(f"EVALUATE CALCULATETABLE ( SUMMARIZECOLUMNS ( 'Weekly Stocking'[Week], \"L\", [Lemon Weekly %], "
                    f"\"G\", [Grapefruit Weekly %], \"P\", [Peach Weekly %] ), {scope} )")
        weeks.columns = ["Week", "L", "G", "P"]
        size = int(pd.to_numeric(universe.iloc[0, 0]))
        checks = weekly_checks(stores.loc[stores.Badge.isin(badges), "History"])
        none = {"checked": 0, "gained": dict.fromkeys(FLAVOURS, 0), "lost": dict.fromkeys(FLAVOURS, 0)}
        series[group] = {}
        for row in weeks.itertuples():
            match = re.fullmatch(rf"W(\d\d) {YEAR}", str(row.Week).strip())   # "(to date)" weeks are incomplete
            if not match:
                continue
            flavours = {name: round(100 * float(value), 2) for name, value in zip(FLAVOURS, (row.L, row.G, row.P))}
            week = f"W{int(match.group(1))}"
            series[group][week] = {"universe": size, **flavours, "brand": round(sum(flavours.values()) / 3, 2), **checks.get(week, none)}
        series[group] = dict(sorted(series[group].items(), key=lambda item: int(item[0][1:])))
        latest = next(reversed(series[group]))
        entry = series[group][latest]
        print(f"{group:9} {size:4} stores | {latest}: " + " / ".join(f"{entry[f]:.1f}" for f in FLAVOURS)
              + f" | {entry['checked']} checked, gained / lost " + ", ".join(f"{f.title()} +{entry['gained'][f]}/-{entry['lost'][f]}" for f in FLAVOURS))
    (HERE / "brandd_series.json").write_text(json.dumps(series, indent=1), encoding="utf-8")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
