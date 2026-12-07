"""Weekly placements from Field System for the Impulse weekly deck: the activation campaign's installs and new secondary coolers.

  * Activations: "POS Placement (ROI)" records marked New on completed visits, units installed (POS_No_Installed__c), by
    ISO week of the visit, for the campaign's item codes in scorecard_settings.toml [activations]: Energy Christmas from W45
    (ENE022 FSDU; ENE023 and ENE024 stackers; ENE025, ENE027 and ENE028 LAMA, WOW & Skirt). Before
    it, Energy Halloween (ENE017 FSDU 30x30, ENE018 FSDU 3 Shelf (RetailerA), ENE019 Stacker Impulse).
  * Coolers: visits answering Yes to "Are you placing a new Client cooler?" (Q0000000124), by the type agreed (Q0000000126,
    brand prefix dropped: "Energy - Slim 105" -> "Slim 105"), by ISO week. This reproduced W39 -> W40 (776 -> 781) exactly.
    Coolers registered in the asset tracker are not new placements (reps registering existing coolers since the go-live).

Usage: py -3 fetch_placements.py [--photos <week>]
  writes decks/placements_weekly.json; with --photos, that week's install photos of the campaign (full size, every type)
  go to decks/activation_photos/W<week>/ with photos.csv (store, date, type) to choose the slide's eight from.
"""
from __future__ import annotations

import dataclasses
import hashlib
import json
import sys
from pathlib import Path

import pandas as pd
import requests

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import scorecard_config as config  # noqa: E402

sys.path.insert(0, str(config.APP))
import sql_source  # noqa: E402

YEAR = config.YEAR
SINCE = "20260921"   # Field System go-live
PROJECTS = ("a0OPz00000u5v73MAA", "a0OTu00000Som1LMAR", "a0OTu00000SpE5dMAF", "a0OTu00000SuSzBMAV")
# The campaign and its POS item codes (code -> slide type), from scorecard_settings.toml.
CAMPAIGN, ITEMS = config.activation_campaign()
VISITS = f"""v.[IsDeleted] = 0 AND v.[OMNIISG1__Visit_Status__c] = 'Complete' AND v.[OMNIISG1__Start_Date_Time__c] >= '{SINCE}'
  AND v.[OMNIISG1__Project__c] IN ({", ".join(f"'{p}'" for p in PROJECTS)})
  AND UPPER(s.[Name]) NOT LIKE '%TRAINING STORE%' AND UPPER(s.[Name]) NOT LIKE '%TEST STORE%'"""


def query(sql: str) -> pd.DataFrame:
    config = dataclasses.replace(sql_source.SqlSourceConfig.from_env(), query_timeout_seconds=400)
    return sql_source._query_frame(sql, config)


def iso_week(dates: pd.Series) -> pd.Series:
    dates = pd.to_datetime(dates)
    iso = dates.dt.isocalendar()
    return ("W" + iso.week.astype(int).astype(str)).where(iso.year.eq(YEAR))


def activations() -> pd.DataFrame:
    rows = query(f"""
SELECT c.[Id] AS Compliance_ID, LEFT(ca.[OMNIISG2__Item_Name__c], 6) AS Code, TRY_CAST(c.[POS_No_Installed__c] AS float) AS Installed,
       CAST(v.[OMNIISG1__Start_Date_Time__c] AS DATE) AS Visit_Date, UPPER(TRIM(s.[Name])) AS Store, UPPER(TRIM(s.[Badge__c])) AS Badge
FROM [dbo].[OMNIISG2__Compliance__c] c
JOIN [dbo].[OMNIISG2__ComplianceAllocation__c] ca ON ca.[Id] = c.[OMNIISG2__ComplianceAllocation__c]
JOIN [dbo].[OMNIISG1__Visit__c] v ON v.[Id] = c.[OMNIISG2__Visit__c]
JOIN [dbo].[OMNIISG1__Store__c] s ON s.[Id] = v.[OMNIISG1__Store__c]
WHERE c.[IsDeleted] = 0 AND ca.[IsDeleted] = 0 AND ca.[OMNIISG2__RecordTypeName__c] = 'POS Placement (ROI)'
  AND LEFT(ca.[OMNIISG2__Item_Name__c], 6) IN ({", ".join(f"'{code}'" for code in ITEMS)})
  AND c.[POS_New_Maintained__c] = 'New' AND TRY_CAST(c.[POS_No_Installed__c] AS float) > 0 AND {VISITS}""")
    rows["Type"] = rows["Code"].map(ITEMS)
    rows["Week"] = iso_week(rows["Visit_Date"])
    return rows


def coolers() -> pd.DataFrame:
    answers = query(f"""
SELECT v.[Id] AS Visit_ID, CAST(v.[OMNIISG1__Start_Date_Time__c] AS DATE) AS Visit_Date, q.[Name] AS Question,
       COALESCE(NULLIF(a.[OMNIISG1__Multi_Select_Answers__c], ''), a.[OMNIISG1__Answer__c]) AS Answer
FROM [dbo].[OMNIISG1__Answer__c] a
JOIN [dbo].[OMNIISG1__Question_Allocation__c] qa ON qa.[Id] = a.[OMNIISG1__Question_Allocation__c]
JOIN [dbo].[OMNIISG1__Question__c] q ON q.[Id] = qa.[OMNIISG1__Question__c]
JOIN [dbo].[OMNIISG1__Visit__c] v ON v.[Id] = a.[OMNIISG1__Visit__c]
JOIN [dbo].[OMNIISG1__Store__c] s ON s.[Id] = v.[OMNIISG1__Store__c]
WHERE a.[IsDeleted] = 0 AND q.[Name] IN ('Q0000000124', 'Q0000000126') AND {VISITS}""")
    placed = set(answers.loc[answers.Question.eq("Q0000000124") & answers.Answer.fillna("").str.strip().str.upper().eq("YES"), "Visit_ID"])
    types = answers[answers.Question.eq("Q0000000126") & answers.Visit_ID.isin(placed)].copy()
    types["Type"] = types["Answer"].fillna("Not given").str.split(" - ").str[-1].str.strip()
    missing = placed - set(types["Visit_ID"])
    if missing:
        types = pd.concat([types, answers[answers.Visit_ID.isin(missing)].drop_duplicates("Visit_ID").assign(Type="Not given")])
    types["Week"] = iso_week(types["Visit_Date"])
    return types


def download_photos(week: int, rows: pd.DataFrame) -> Path:
    """The week's install photos of the campaign, with their type: FSDUs, and its other displays too (stackers, LAMA...)
    for pick_photos to fall back on when there are fewer usable FSDU photos than slots (9 November 2026: Energy
    Christmas's first week had 5 FSDUs and 127 other installs)."""
    folder = HERE / "activation_photos" / f"W{week}"
    folder.mkdir(parents=True, exist_ok=True)
    fsdu = rows[rows["Week"].eq(f"W{week}")]
    ids = ", ".join(f"'{i}'" for i in fsdu["Compliance_ID"])
    photos = query(f"""SELECT p.[OMNIISG2__Compliance_Record__c] AS Compliance_ID, p.[OMNIISG1__Full_Image_Link__c] AS Link
                       FROM [dbo].[OMNIISG1__Photo_Attachment__c] p
                       WHERE p.[IsDeleted] = 0 AND p.[OMNIISG2__Compliance_Record__c] IN ({ids})""") if ids else pd.DataFrame(columns=["Compliance_ID", "Link"])
    photos = photos.merge(fsdu[["Compliance_ID", "Store", "Badge", "Visit_Date", "Type"]], on="Compliance_ID")
    saved = []
    for row in photos.itertuples():
        if not str(row.Link).startswith("https://") or ".blob.core.windows.net/" not in str(row.Link):
            continue
        path = folder / f"{hashlib.sha256(str(row.Link).encode()).hexdigest()[:16]}.jpg"
        if not path.exists():
            try:
                response = requests.get(row.Link, timeout=60)
                response.raise_for_status()
            except requests.RequestException:
                continue
            path.write_bytes(response.content)
        saved.append({"file": path.name, "store": row.Store, "badge": row.Badge, "date": str(row.Visit_Date), "type": row.Type})
    pd.DataFrame(saved, columns=["file", "store", "badge", "date", "type"]).to_csv(folder / "photos.csv", index=False)
    print(f"W{week}: {len(saved)} install photos in {folder} ({sum(str(s['type']).startswith('FSDU') for s in saved)} FSDU)")
    return folder


def main() -> int:
    acts, cools = activations(), coolers()
    weekly = lambda frame, value: {week: {kind: int(n) for kind, n in group.groupby("Type")[value].sum().items()}  # noqa: E731
                                   for week, group in frame.dropna(subset=["Week"]).groupby("Week")}
    data = {"campaign": CAMPAIGN, "activation_types": list(dict.fromkeys(ITEMS.values())),
            "activations": weekly(acts, "Installed"),
            "coolers": weekly(cools.assign(One=1), "One")}
    (HERE / "placements_weekly.json").write_text(json.dumps(data, indent=1), encoding="utf-8")
    for name in ("activations", "coolers"):
        print(name, json.dumps(data[name]))
    if "--photos" in sys.argv:
        download_photos(int(sys.argv[sys.argv.index("--photos") + 1]), acts)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
