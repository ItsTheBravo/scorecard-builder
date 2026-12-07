"""Week-on-week data checks behind the weekly decks, from the product owner's dashboard (open and refreshed in Power BI Desktop).

  * store bases: stores audited in the Latest As Of scope, Field System vs PFS (carried) stores, by channel / fascia;
  * the biggest SKU moves, with the stores behind them, so a move caused by a smaller base isn't read as a real change;
  * coverage as the dashboard counts it (completed calls in 4 weeks), and secondary coolers in store.

Usage: py -3 data_checks.py <week>      e.g. py -3 data_checks.py 42   (writes decks/audit_w<week>/data_checks.txt)
"""
from __future__ import annotations

import sys
from pathlib import Path

import pandas as pd

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
from dashboard_source import SCOPE, TEAMS, dax, desktop_port  # noqa: E402

YEAR = 2026
MOVE_THRESHOLD = 5.0   # points
lines: list[str] = []


def say(text: str = "") -> None:
    lines.append(text)
    print(text)


def query(port: int, by: str, filters: str, measures: dict[str, str]) -> pd.DataFrame:
    named = ", ".join(f"\"{name}\", {expr}" for name, expr in measures.items())
    frame = dax(port, f"EVALUATE SUMMARIZECOLUMNS ( {by}, {filters}, {named} )")
    frame.columns = [c.split("[")[-1].rstrip("]") for c in frame.columns]
    for name in measures:
        frame[name] = pd.to_numeric(frame[name], errors="coerce")
    return frame


def main() -> int:
    week = int(sys.argv[1])
    weeks = [week - 2, week - 1, week]
    keys = ", ".join(str(YEAR * 100 + w) for w in weeks)
    port = desktop_port()
    say(f"Data checks W{week} (dashboard, Latest As Of scope)\n")
    for channel, (team, badges) in TEAMS.items():
        for badge in badges:
            base = (f"TREATAS ( {{ {keys} }}, 'dim_Calendar'[WeeknYear] ), TREATAS ( {{ \"{team}\" }}, 'dim_Visits'[Channel] ), {SCOPE}"
                    + (f", TREATAS ( {{ \"{badge}\" }}, 'dim_Visits'[Badge] )" if badge else ""))
            name = badge or team
            bases = query(port, "'dim_Calendar'[WeeknYear]", base,
                          {"Audited": "[# Stores Audited]", "RM": "[# Stores RM]", "PFS": "[# Stores on PFS]"})
            say(f"== {name}: stores in the base by week")
            say(bases.sort_values("WeeknYear").to_string(index=False))
            skus = query(port, "'dim_Calendar'[WeeknYear], 'dim_Products'[Products]", base,
                         {"Pct": "[% Availability]", "Stores": "[# Stores Audited]", "Stocked": "[# Stores Available In]"})
            skus["W"] = skus["WeeknYear"].astype(int) % 100
            wide = skus.pivot_table(index="Products", columns="W", values=["Pct", "Stores", "Stocked"], aggfunc="first")
            cur, prev = week, week - 1
            if ("Pct", cur) not in wide or ("Pct", prev) not in wide:
                say("  (no SKU rows for both weeks)\n")
                continue
            moves = pd.DataFrame({
                "prev %": (wide[("Pct", prev)] * 100).round(1), "now %": (wide[("Pct", cur)] * 100).round(1),
                "change": ((wide[("Pct", cur)] - wide[("Pct", prev)]) * 100).round(1),
                "stores prev": wide[("Stores", prev)], "stores now": wide[("Stores", cur)],
                "stocked prev": wide[("Stocked", prev)], "stocked now": wide[("Stocked", cur)],
            }).dropna(subset=["change"])
            big = moves[moves["change"].abs() >= MOVE_THRESHOLD].sort_values("change")
            up, down = (moves["change"] > 0).sum(), (moves["change"] < 0).sum()
            say(f"  SKUs: {up} up / {(moves['change'] == 0).sum()} flat / {down} down; moves of {MOVE_THRESHOLD:.0f}+ pts:")
            say(big.to_string() if not big.empty else "  none")
            new = sorted(set(skus.loc[skus["W"].eq(cur), "Products"]) - set(skus.loc[skus["W"].eq(prev), "Products"]))
            gone = sorted(set(skus.loc[skus["W"].eq(prev), "Products"]) - set(skus.loc[skus["W"].eq(cur), "Products"]))
            if new or gone:
                say(f"  products new this week: {new or '-'} | gone this week: {gone or '-'}")
            say()
    cover = query(port, "'dim_Calendar'[WeeknYear]",
                  f"TREATAS ( {{ {keys} }}, 'dim_Calendar'[WeeknYear] ), TREATAS ( {{ \"IMPULSE\" }}, 'dim_Channel'[Channel] )",
                  {"Plan": "[# Coverage Plan Stores (4 Weeks)]", "Visited": "[# Coverage Stores Visited (4 Weeks)]",
                   "Visits": "[# Coverage Visits (4 Weeks)]"})
    cover["Coverage %"] = (100 * cover["Visited"] / cover["Plan"]).round(1)
    say("== Impulse coverage as the dashboard counts it (completed calls, 4 weeks)")
    say(cover.sort_values("WeeknYear").to_string(index=False))
    coolers = query(port, "'dim_Calendar'[WeeknYear]", f"TREATAS ( {{ {keys} }}, 'dim_Calendar'[WeeknYear] )",
                    {"Secondary": "[# Secondary Coolers In Store]", "Stores": "[# Stores With A Cooler]"})
    say("\n== Coolers in store (dashboard)")
    say(coolers.sort_values("WeeknYear").to_string(index=False))
    out = HERE / f"audit_w{week}"
    out.mkdir(exist_ok=True)
    (out / "data_checks.txt").write_text("\n".join(lines), encoding="utf-8")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
