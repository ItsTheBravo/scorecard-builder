"""Pre-flight for the weekly decks: are the sources refreshed, complete for the week, and unchanged in shape?

  * Data Team dataflows (DF_Availability, DF_Master_Surveys): refresh history, definition time, and the queries that
    changed since the saved copy (decks/sources/<name>_mashup.pq; the current copy is saved alongside for next time);
  * the Power BI datasets the decks and the scorecard rules read: last refreshes;
  * the Client Availability model: tables / columns against the saved snapshot, latest visit date;
  * Field System: completed visits and availability captures per day for this week and last.

Usage: py -3 check_sources.py <week>      e.g. py -3 check_sources.py 42
"""
from __future__ import annotations

import json
import re
import sys
from datetime import date, timedelta
from pathlib import Path

import pandas as pd
import requests

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
from scorecard_config import APP  # noqa: E402

sys.path.insert(0, str(APP))
import auth  # noqa: E402  (all Power BI calls go through auth.get_token: silent, cached sign-in)
import data_layer as dl  # noqa: E402

sys.path.insert(0, str(HERE))
from fetch_placements import PROJECTS, query  # noqa: E402

API = "https://api.powerbi.com/v1.0/myorg"
WORKSPACE = "00000000-0000-0000-0000-000000000000"
SAVED = HERE / "sources"
LEGACY_MASHUPS = HERE.parent / "offlicence"   # copies saved on 13 Oct 2026, before this check existed
# By object id: the Data Team renamed DF_Availability to DF_ROI_Availability between 13 and 19 Oct 2026 (same id).
DATAFLOWS = {"DF_Availability": "00000000-0000-0000-0000-000000000000", "DF_Master_Surveys": "00000000-0000-0000-0000-000000000000",
             "DF_ROI_Activations": "00000000-0000-0000-0000-000000000000"}
DATASETS = {
    "Client Availability": "00000000-0000-0000-0000-000000000000",
    "Client_brandd_OffLicence": "00000000-0000-0000-0000-000000000000",
    "Order Quantity Report": "00000000-0000-0000-0000-000000000000",
    "Coverage": dl.DEFAULT_COVERAGE_DATASET_ID,
    "Cases": dl.DEFAULT_CASES_DATASET_ID,
    "Share of Shelf": dl.DEFAULT_SHARE_DATASET_ID,
    "Journey Plan": dl.DEFAULT_JOURNEY_PLAN_DATASET_ID,
    "Coolers": dl.DEFAULT_COOLER_DATASET_ID,
}
YEAR = 2026

pd.set_option("display.width", 250)
pd.set_option("display.max_colwidth", 120)
pd.set_option("display.max_rows", 300)


def headers() -> dict:
    return {"Authorization": "Bearer " + auth.get_token(allow_interactive=False)["access_token"]}


def get(path: str):
    response = requests.get(f"{API}{path}", headers=headers(), timeout=120)
    response.raise_for_status()
    return response.json()


def queries(document: str) -> dict[str, str]:
    """The mashup's shared queries by name (text normalised so line endings don't count as changes)."""
    text = document.replace("#(lf)", "\n").replace("\r\n", "\n")
    parts = re.split(r"(?m)^shared\s+", text)
    out = {}
    for part in parts[1:]:
        name = re.match(r'(#"[^"]+"|[^\s=]+)', part).group(1)
        out[name] = re.sub(r"\s+", " ", part).strip()
    return out


def dataflows() -> None:
    SAVED.mkdir(exist_ok=True)
    flows = {flow["objectId"]: flow for flow in get(f"/groups/{WORKSPACE}/dataflows")["value"]}
    for name, object_id in DATAFLOWS.items():
        flow = flows.get(object_id)
        if not flow:
            print(f"!! {name} ({object_id}): not found in the workspace")
            continue
        definition = get(f"/groups/{WORKSPACE}/dataflows/{object_id}")
        tx = pd.DataFrame(get(f"/groups/{WORKSPACE}/dataflows/{object_id}/transactions?$top=8").get("value", []))
        renamed = f" (now named {flow['name']})" if flow["name"] != name else ""
        print(f"\n=== {name}{renamed}: definition modified {definition.get('modifiedTime')}")
        if not tx.empty:
            print(tx[[c for c in ("refreshType", "startTime", "endTime", "status") if c in tx]].to_string(index=False))
        document = (definition.get("pbi:mashup") or {}).get("document", "")
        current = queries(document)
        saved_path = SAVED / f"{name}_mashup.pq"
        previous_path = saved_path if saved_path.exists() else LEGACY_MASHUPS / f"{name}_mashup.pq"
        if previous_path.exists():
            previous = queries(previous_path.read_text(encoding="utf-8-sig"))
            added = sorted(set(current) - set(previous))
            removed = sorted(set(previous) - set(current))
            changed = sorted(q for q in set(current) & set(previous) if current[q] != previous[q])
            stamp = date.fromtimestamp(previous_path.stat().st_mtime)
            print(f"queries vs the copy saved {stamp}: added {added or '-'} | removed {removed or '-'} | changed {changed or '-'}")
        else:
            print("no saved copy to compare with")
        saved_path.write_text(document.replace("#(lf)", "\n"), encoding="utf-8")
        entities = [entity.get("name") for entity in definition.get("entities", [])]
        columns = {entity.get("name"): [a.get("name") for a in entity.get("attributes", [])] for entity in definition.get("entities", [])}
        schema_path = SAVED / f"{name}_schema.json"
        if schema_path.exists():
            old = json.loads(schema_path.read_text(encoding="utf-8"))
            for entity in sorted(set(old) | set(columns)):
                lost = sorted(set(old.get(entity, [])) - set(columns.get(entity, [])))
                new = sorted(set(columns.get(entity, [])) - set(old.get(entity, [])))
                if lost or new or entity not in columns or entity not in old:
                    print(f"  schema {entity}: lost {lost or '-'} | new {new or '-'}"
                          + (" | ENTITY REMOVED" if entity not in columns else "") + (" | ENTITY ADDED" if entity not in old else ""))
        print("entities:", entities)
        schema_path.write_text(json.dumps(columns, indent=1), encoding="utf-8")


def datasets() -> None:
    print("\n=== Dataset refreshes (latest 3)")
    names = {d["id"]: d["name"] for d in get(f"/groups/{WORKSPACE}/datasets")["value"]}
    for label, dataset in DATASETS.items():
        if dataset not in names:
            print(f"  {label:24} {dataset}: not in the Client workspace")
            continue
        try:
            refreshes = get(f"/groups/{WORKSPACE}/datasets/{dataset}/refreshes?$top=3").get("value", [])
        except requests.HTTPError as error:
            print(f"  {label:24} refresh history unavailable ({error.response.status_code})")
            continue
        for item in refreshes:
            detail = ""
            if item.get("status") == "Failed":
                detail = str(item.get("serviceExceptionJson", ""))[:160]
            print(f"  {label:24} {item.get('refreshType', ''):10} {str(item.get('startTime'))[:19]} -> "
                  f"{str(item.get('endTime'))[:19]} {item.get('status')} {detail}")


def availability_model() -> None:
    """Columns and row counts of the Client Availability model (read access is enough for COLUMNSTATISTICS)."""
    token = auth.get_token(allow_interactive=False)["access_token"]
    frame = dl.execute_dax_query(access_token=token, workspace_id=WORKSPACE, dataset_id=DATASETS["Client Availability"],
                                 dax_query="EVALUATE COLUMNSTATISTICS ()", verify_ssl=True)
    frame.columns = [str(c).split("[")[-1].rstrip("]") for c in frame.columns]
    frame = frame[~frame["Column Name"].astype(str).str.startswith("RowNumber")]
    columns = {t: sorted(g["Column Name"].astype(str)) for t, g in frame.groupby("Table Name")}
    print("\n=== Client Availability model")
    snapshot = SAVED / "client_availability_columns.json"
    if snapshot.exists():
        old = json.loads(snapshot.read_text(encoding="utf-8"))
        same = True
        for table in sorted(set(old) | set(columns)):
            lost = sorted(set(old.get(table, [])) - set(columns.get(table, [])))
            new = sorted(set(columns.get(table, [])) - set(old.get(table, [])))
            if lost or new:
                same = False
                print(f"  {table}: lost {lost or '-'} | new {new or '-'}")
        print("  columns unchanged since the saved snapshot" if same else "  ^ column changes since the saved snapshot")
    else:
        print("  (first snapshot saved; nothing to compare with yet)")
    snapshot.write_text(json.dumps(columns, indent=1), encoding="utf-8")
    dates = frame[frame["Column Name"].astype(str).str.contains("Date", case=False)]
    print(dates[["Table Name", "Column Name", "Min", "Max", "Cardinality"]].to_string(index=False))


def field_system(week: int) -> None:
    monday = date.fromisocalendar(YEAR, week - 1, 1)
    end = monday + timedelta(days=14)
    projects = ", ".join(f"'{p}'" for p in PROJECTS)
    visits = query(f"""
SELECT CAST(v.[OMNIISG1__Start_Date_Time__c] AS DATE) AS Day, v.[OMNIISG1__Visit_Status__c] AS Status, COUNT(*) AS Visits,
       COUNT(DISTINCT v.[OMNIISG1__Store__c]) AS Stores
FROM [dbo].[OMNIISG1__Visit__c] v
WHERE v.[IsDeleted] = 0 AND v.[OMNIISG1__Project__c] IN ({projects})
  AND v.[OMNIISG1__Start_Date_Time__c] >= '{monday:%Y%m%d}' AND v.[OMNIISG1__Start_Date_Time__c] < '{end:%Y%m%d}'
GROUP BY CAST(v.[OMNIISG1__Start_Date_Time__c] AS DATE), v.[OMNIISG1__Visit_Status__c]""")
    visits["Day"] = pd.to_datetime(visits["Day"])
    visits["Week"] = "W" + visits["Day"].dt.isocalendar().week.astype(str)
    print(f"\n=== Field System visits W{week - 1}-W{week} (Client projects)")
    table = visits.pivot_table(index=["Week", "Day"], columns="Status", values="Visits", aggfunc="sum", fill_value=0)
    print(table.to_string())
    print(visits.pivot_table(index="Week", columns="Status", values="Visits", aggfunc="sum", fill_value=0).to_string())
    latest = query("SELECT MAX(v.[LastModifiedDate]) AS LastModified, MAX(v.[OMNIISG1__Start_Date_Time__c]) AS LastStart "
                   "FROM [dbo].[OMNIISG1__Visit__c] v WHERE v.[IsDeleted] = 0")
    print("snapshot freshness:", latest.to_dict("records")[0])


def main() -> int:
    week = int(sys.argv[1]) if len(sys.argv) > 1 else date.today().isocalendar().week - 1
    dataflows()
    datasets()
    availability_model()
    field_system(week)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
