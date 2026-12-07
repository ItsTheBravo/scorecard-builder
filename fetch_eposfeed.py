"""Save Eposfeed weekly order quantities (2025 and 2026) for the Eposfeed slide of the weekly Impulse deck.

Source: the 'Eposfeed Report' Power BI dataset (SharePoint list on biteam2; refreshed 06:00 Monday to Friday). Eposfeed
numbers its weeks from the first Monday of January, so its week label runs one behind the deck's ISO week (Eposfeed W40
= week commencing 5 Oct 2026 = deck W41); the slide keeps Eposfeed's own labels, as it always has.

Usage: py -3 fetch_eposfeed.py      (writes decks/eposfeed_weekly.json)
"""
from __future__ import annotations

import json
import sys
from datetime import datetime
from pathlib import Path

import requests

sys.path.insert(0, str(Path(__file__).resolve().parent))
from scorecard_config import APP  # noqa: E402

sys.path.insert(0, str(APP))
import auth  # noqa: E402  (all Power BI calls go through auth.get_token: silent, cached sign-in)

DATASET = "00000000-0000-0000-0000-000000000000"
OUT = Path(__file__).resolve().parent / "eposfeed_weekly.json"
# The column was renamed with a trailing space in October 2026; look the name up rather than hard-coding it.
QUERY = """EVALUATE SUMMARIZECOLUMNS ( 'Fact_Orders'[Year], 'Fact_Orders'[Week #], 'Fact_Orders'[{week_commencing}],
    "Qty", SUM ( 'Fact_Orders'[Quantity] ), "Orders", DISTINCTCOUNT ( 'Fact_Orders'[Order Id] ) )"""


def run(token: str, query: str) -> list[dict]:
    response = requests.post(f"https://api.powerbi.com/v1.0/myorg/datasets/{DATASET}/executeQueries",
                             headers={"Authorization": f"Bearer {token}"},
                             json={"queries": [{"query": query}], "serializerSettings": {"includeNulls": True}},
                             timeout=300)
    response.raise_for_status()
    rows = response.json()["results"][0]["tables"][0].get("rows", [])
    return [{key.split("[")[-1].rstrip("]"): value for key, value in row.items()} for row in rows]


def main() -> None:
    token = auth.get_token(allow_interactive=False)["access_token"]
    columns = [row["Column Name"] for row in run(token, "EVALUATE COLUMNSTATISTICS ()") if row["Table Name"] == "Fact_Orders"]
    week_commencing = next(name for name in columns if name.strip().lower() == "week commencing")
    weeks = []
    for row in run(token, QUERY.format(week_commencing=week_commencing)):
        weeks.append({"year": int(row["Year"]), "week": row["Week #"], "week_commencing": str(row[week_commencing])[:10],
                      "qty": int(row["Qty"] or 0), "orders": int(row["Orders"] or 0)})
    weeks.sort(key=lambda w: (w["year"], w["week"]))
    latest = max(w["week_commencing"] for w in weeks)
    OUT.write_text(json.dumps({"fetched": datetime.now().isoformat(timespec="minutes"), "latest_week_commencing": latest,
                               "weeks": weeks}, indent=1), encoding="utf-8")
    print(f"saved {OUT.name}: {len(weeks)} weeks, latest week commencing {latest}")


if __name__ == "__main__":
    main()
