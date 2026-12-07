"""POS Activations since last period's cut-off, for the period Impulse deck.

P9's slide (87 Grocery stacker, 37 Grocery FSDU, 99 FSDU, 147 LAMA, 224 stacker; 594) is the Energy campaign
(Branda Energy, Zero Energy, Branda Zero) from its start on 17 Jul to 16 Sep in the legacy activations feed
(Client ROI Activations); that window reproduces it today as 87 / 39 / 104 / 146 / 224. Each period adds:
  * the legacy feed in the window (it stops at the Field System go-live, 18 Sep);
  * Field System POS Placement (ROI) records marked New in the window, Energy items (ENE codes, which include the Energy
    Halloween FSDUs and stacker), counting the number installed.
The window runs from the day after the last period's deck cut-off to the period's closing Sunday, from the dashboard's
Client calendar (30 October 2026). P10's ran from 17 Sep (P9's deck stopped at 16 Sep, not at P9's end).
Grocery or Impulse: stackers by the item (Grocery / Impulse stacker), or by the store when the item doesn't say (the
Christmas stackers, 9 November 2026), FSDUs by the store (RetailerA / RetailerE = Grocery). The Christmas WOW and pallet skirt
are WOWs, a box of their own from P11.

Usage: py -3 fetch_pos_activations.py   (writes pos_activations.json for the period SCORECARD_WEEK closes)
"""
from __future__ import annotations

import dataclasses
import datetime as dt
import json
import sys
from pathlib import Path

import pandas as pd
import requests

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import scorecard_config as config  # noqa: E402

TOOLS, APP = config.TOOLS, config.APP
sys.path.insert(0, str(TOOLS))
from auth import get_token  # noqa: E402

LEGACY_DATASET = "00000000-0000-0000-0000-000000000000"   # Client ROI Activations
LEGACY_END = dt.date(2026, 9, 18)   # the legacy feed stops at the Field System go-live
ENERGY_TYPES = ("ENERGY", "ZERO ENERGY", "BRANDA ZERO")
_PERIOD = config.period_ending(config.week())
if _PERIOD is None:
    raise SystemExit(f"W{config.week()} doesn't close a Client period: set SCORECARD_WEEK to a period's last week")
# P9's deck stopped at 16 Sep (three days into P10); every later deck stops at its period's closing Sunday.
_CUTOFF = dt.date(2026, 9, 16) if _PERIOD["number"] == 10 and config.YEAR == 2026 else _PERIOD["prev_end"]
SINCE, THROUGH = (_CUTOFF + dt.timedelta(days=1)).isoformat(), _PERIOD["end"].isoformat()
CATEGORIES = ("GROCERY STACKER", "GROCERY FSDU", "FSDU", "LAMA", "STACKER", "WOW")
GROCERY_BADGES = ("RETAILER_A", "RETAILER_E")


def legacy() -> dict[str, int]:
    """The legacy feed's installs in the window: none after its last day (18 Sep 2026). Its model has since been
    restructured (no d_Reps table on 2 November 2026), so a window starting earlier reuses the figures saved for the same
    window in pos_activations.json."""
    since, through = dt.date.fromisoformat(SINCE), dt.date.fromisoformat(THROUGH)
    if since > LEGACY_END:
        return dict.fromkeys(CATEGORIES, 0)
    saved = HERE / "pos_activations.json"
    if saved.exists():
        previous = json.loads(saved.read_text(encoding="utf-8"))
        if (previous.get("since"), previous.get("through")) == (SINCE, THROUGH):
            return previous["legacy"]
    headers = {"Authorization": f"Bearer {get_token()}", "Content-Type": "application/json"}
    query = f"""EVALUATE SUMMARIZECOLUMNS ( d_Reps[Team], d_Features[Feature],
        FILTER ( ALL ( d_Calendar[Date] ), d_Calendar[Date] >= DATE ( {since.year}, {since.month}, {since.day} ) && d_Calendar[Date] <= DATE ( {through.year}, {through.month}, {through.day} ) ),
        TREATAS ( {{ {", ".join(json.dumps(t) for t in ENERGY_TYPES)} }}, d_Features[Type] ), "Acts", [Activations] )"""
    response = requests.post(f"https://api.powerbi.com/v1.0/myorg/datasets/{LEGACY_DATASET}/executeQueries", headers=headers,
                             json={"queries": [{"query": query}]}, timeout=300)
    response.raise_for_status()
    out = dict.fromkeys(CATEGORIES, 0)
    for row in response.json()["results"][0]["tables"][0]["rows"]:
        team, feature, count = row["d_Reps[Team]"], row["d_Features[Feature]"], int(row["[Acts]"] or 0)
        name = f"GROCERY {feature}" if team == "GROCERY" else feature
        if name not in out:
            raise ValueError(f"legacy activation outside the slide's categories: {team} {feature} ({count})")
        out[name] += count
    return out


def field_system() -> pd.DataFrame:
    sys.path.insert(0, str(APP))
    import sql_source
    config = dataclasses.replace(sql_source.SqlSourceConfig.from_env(), query_timeout_seconds=400)
    rows = sql_source._query_frame(f"""
SELECT c.[Id], ca.[OMNIISG2__Item_Name__c] AS Item, c.[POS_New_Maintained__c] AS New_Maintained,
       c.[POS_No_Installed__c] AS Installed, CAST(v.[OMNIISG1__Start_Date_Time__c] AS DATE) AS Visit_Date,
       v.[OMNIISG1__Store__c] AS Store_ID, UPPER(TRIM(s.[Name])) AS Store, UPPER(TRIM(s.[Badge__c])) AS Badge
FROM [dbo].[OMNIISG2__Compliance__c] c
JOIN [dbo].[OMNIISG2__ComplianceAllocation__c] ca ON ca.[Id] = c.[OMNIISG2__ComplianceAllocation__c]
LEFT JOIN [dbo].[OMNIISG1__Visit__c] v ON v.[Id] = c.[OMNIISG2__Visit__c]
LEFT JOIN [dbo].[OMNIISG1__Store__c] s ON s.[Id] = v.[OMNIISG1__Store__c]
WHERE c.[IsDeleted] = 0 AND ca.[IsDeleted] = 0 AND ca.[OMNIISG2__RecordTypeName__c] = 'POS Placement (ROI)'
  AND ca.[OMNIISG2__Item_Name__c] LIKE 'ENE%' AND c.[POS_New_Maintained__c] = 'New'
  AND v.[OMNIISG1__Start_Date_Time__c] >= '{SINCE.replace("-", "")}' AND v.[OMNIISG1__Start_Date_Time__c] < DATEADD(day, 1, '{THROUGH.replace("-", "")}')
""", config)
    rows["Installed"] = pd.to_numeric(rows["Installed"], errors="coerce").fillna(0).astype(int)

    def category(row) -> str:
        item = row.Item.upper()
        # The Christmas WOW and pallet skirt count as WOWs, in a box of their own.
        if "WOW" in item or "PALLET SKIRT" in item:
            return "WOW"
        if "STACKER" in item:
            if "GROCER" in item:
                return "GROCERY STACKER"
            if "IMPULSE" in item:
                return "STACKER"
            # a stacker whose name doesn't say (the Christmas ones): by the store, as FSDUs
            return "GROCERY STACKER" if row.Badge in GROCERY_BADGES else "STACKER"
        if "FSDU" in item:
            return "GROCERY FSDU" if row.Badge in GROCERY_BADGES else "FSDU"
        if "LAMA" in item:
            return "LAMA"
        raise ValueError(f"Field System Energy item outside the slide's categories: {row.Item}")

    rows["Category"] = [category(r) for r in rows.itertuples()]
    rows["Halloween"] = rows["Item"].str.upper().str.contains("HALLOWEEN")
    return rows


def main() -> int:
    old = legacy()
    rm = field_system()
    by = lambda frame: {c: int(frame.loc[frame.Category.eq(c), "Installed"].sum()) for c in CATEGORIES}  # noqa: E731
    result = {"since": SINCE, "through": THROUGH, "legacy": old, "field_system": by(rm),
              "field_system_halloween": by(rm[rm.Halloween]),
              "field_system_by_item": {k: int(v) for k, v in rm.groupby("Item")["Installed"].sum().items()},
              "field_system_rows": int(len(rm)), "field_system_first": str(rm.Visit_Date.min()), "field_system_last": str(rm.Visit_Date.max())}
    result["added"] = {c: old.get(c, 0) + result["field_system"][c] for c in CATEGORIES}   # WOW is newer than saved windows
    (HERE / "pos_activations.json").write_text(json.dumps(result, indent=1), encoding="utf-8")
    print(json.dumps(result, indent=1))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
