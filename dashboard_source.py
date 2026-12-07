"""Distribution figures straight from the product owner's dashboard, as the tidy rows the deck updaters read.

Agreed 12 October 2026: every Distribution figure in the weekly and period decks matches the dashboard exactly
(ROI Distribution Model, open in Power BI Desktop): tiers, SKUs, brands, regions, RetailerA and RetailerE.
Same measures and filters as its Availability page: % Availability with Visit Scope = 'Latest As Of' (the headline gauge),
% Availability (Deck Brand) for brands, Section = Drink Now for tiers and regions. Last week is the dashboard's own last
week (all stores, as its WoW label), not a same-store restatement. Refresh the dashboard before running.

Since 27 October 2026 tiers are cumulative (TIER_GROUPS, as the dashboard's dim_TierGroup: Tier 2 = Tier 1 + 2 products,
Tier 3 = all three) and Grocery counts a product only where the store ranges it (fact_Availability[In Range], the Grocery
ranging file). Regions stay Tier 1 only.

Coverage comes from the dashboard too from 13 November 2026 (coverage(); the product owner, after the dashboard audit,
finding R043): its Coverage page's measures, the agreed rule of 7 October 2026 (journey-plan stores with a completed call
in the 4 weeks to the week's Sunday).
"""
from __future__ import annotations

import sys
from pathlib import Path

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parent))
from scorecard_config import TOOLS  # noqa: E402

sys.path.insert(0, str(TOOLS))
from reconcile_with_streamlit import dax, desktop_port  # noqa: E402

GROUPS = ("distribution_tier_trend", "distribution_sku", "distribution_brand", "distribution_region_snapshot")
SCOPE = "TREATAS ( { \"Latest As Of\" }, 'Visit Scope'[Scope] )"
DRINK_NOW = "TREATAS ( { \"Drink Now\" }, 'dim_Products'[Section] )"
TEAMS = {"Convenience": ("IMPULSE", [None]), "Grocery": ("GROCERY", ["RETAILER_A", "RETAILER_E"])}
# Cumulative tiers (agreed 27 October 2026), as the dashboard's dim_TierGroup filters dim_Products[Tier]: filtered here
# directly, so the figures don't depend on that calculated table having been built.
TIER_GROUPS = {"Tier 1": ("Tier 1",), "Tier 2": ("Tier 1", "Tier 2"), "Tier 3": ("Tier 1", "Tier 2", "Tier 3")}


def _query(port: int, by: str, filters: str, measure: str = "[% Availability]") -> pd.DataFrame:
    frame = dax(port, f"EVALUATE SUMMARIZECOLUMNS ( {by}, {filters}, \"Pct\", {measure} )")
    frame["Pct"] = pd.to_numeric(frame["Pct"], errors="coerce")
    return frame.dropna(subset=["Pct"])


def rows(channel: str, periods: list[int], *, by_period: bool = False, year: int = 2026,
         groups: tuple[str, ...] = GROUPS) -> pd.DataFrame:
    """Rows for ISO weeks (e.g. [40, 41]) or, with by_period, Client periods (e.g. [9, 10]); values are fractions.
    Brand and region rows carry the earlier period as lfl_prev_value, as the decks' tables expect. groups: which chart
    groups to read (default all)."""
    port = desktop_port()
    team, badges = TEAMS[channel]
    column = "'dim_Calendar'[Client PeriodnYear]" if by_period else "'dim_Calendar'[WeeknYear]"
    key = column.split("[")[1][:-1]
    keys = ", ".join(str(year * 100 + p) for p in periods)
    label = (lambda value: f"P{int(value) % 100} {year}") if by_period else (lambda value: f"W{int(value) % 100} {year}")
    out: list[dict] = []
    for badge in badges:
        base = f"TREATAS ( {{ {keys} }}, {column} ), TREATAS ( {{ \"{team}\" }}, 'dim_Visits'[Channel] ), {SCOPE}"
        if badge:
            base += f", TREATAS ( {{ \"{badge}\" }}, 'dim_Visits'[Badge] )"
        if "distribution_tier_trend" in groups:
            for tier, members in TIER_GROUPS.items():
                listed = ", ".join(f"\"{m}\"" for m in members)
                tiers = _query(port, column, f"{base}, {DRINK_NOW}, TREATAS ( {{ {listed} }}, 'dim_Products'[Tier] )")
                out += [{"chart_group": "distribution_tier_trend", "tier": tier, "fascia": badge, "period": label(r[key]),
                         "value": r["Pct"]} for r in tiers.to_dict("records")]
        if "distribution_sku" in groups:
            skus = _query(port, f"{column}, 'dim_Products'[Products]", base)
            out += [{"chart_group": "distribution_sku", "sku": r["Products"], "fascia": badge, "period": label(r[key]),
                     "value": r["Pct"]} for r in skus.to_dict("records")]
        if badge is None and "distribution_brand" in groups:
            brands = _query(port, f"{column}, 'dim_Products'[Brand]", base, "[% Availability (Deck Brand)]")
            out += _with_previous(brands, "distribution_brand", "product", "Brand", column, label, periods, year)
        if badge is None and "distribution_region_snapshot" in groups:
            regions = _query(port, f"{column}, 'dim_Visits'[REGION]",
                             f"{base}, {DRINK_NOW}, TREATAS ( {{ \"Tier 1\" }}, 'dim_Products'[Tier] )")
            out += _with_previous(regions, "distribution_region_snapshot", "region", "REGION", column, label, periods, year)
    frame = pd.DataFrame(out)
    if "lfl_prev_value" not in frame:
        frame["lfl_prev_value"] = float("nan")
    frame["source"] = "dashboard"
    return frame


def tier_product_counts(channel: str, week: int, year: int = 2026) -> dict[str, int]:
    """Products with a figure this week in each cumulative tier group (Drink Now, whole channel): the counts the tier charts'
    labels quote, e.g. Impulse W43 Tier 1 14, Tier 2 25, Tier 3 31."""
    port = desktop_port()
    team, _ = TEAMS[channel]
    counts = {}
    for tier, members in TIER_GROUPS.items():
        listed = ", ".join(f"\"{m}\"" for m in members)
        frame = _query(port, "'dim_Products'[Products]",
                       f"TREATAS ( {{ {year * 100 + week} }}, 'dim_Calendar'[WeeknYear] ), TREATAS ( {{ \"{team}\" }}, 'dim_Visits'[Channel] ), "
                       f"{SCOPE}, {DRINK_NOW}, TREATAS ( {{ {listed} }}, 'dim_Products'[Tier] )")
        counts[tier] = len(frame)
    return counts


# The Coverage page's measures: the stores visited, the plan's stores and the visits (store-days) in the 4 weeks.
COVERAGE = {"Visited": "[# Coverage Stores Visited (4 Weeks)]", "Plan": "[# Coverage Plan Stores (4 Weeks)]",
            "Visits": "[# Coverage Visits (4 Weeks)]"}


def coverage(channel: str, weeks: list[int], year: int = 2026) -> dict[tuple[int, str | None], tuple[int, int, int]]:
    """Coverage as the dashboard's Coverage page counts it ([% Coverage (Scorecard)]): for each ISO week, the journey-plan
    stores with a completed call in the 4 weeks to its Sunday, the plan's stores and the visits (store-days), as
    (visited, plan, visits). The plan is the dashboard's reporting period's, so an earlier week is restated on it.

    Until W45 2026 the decks took coverage from the app's frames, which had kept P10's journey plan, left out calls by
    reps whose Field System account has since closed, and matched calls on the PFS ref first (P11 Impulse: 1,079 / 1,327
    against the dashboard's 1,102 / 1,318; after the dashboard audit, R043).
    Keys: (week, None) for Impulse; (week, "RETAILER_A") and (week, "RETAILER_E") for Grocery."""
    port = desktop_port()
    team, badges = TEAMS[channel]
    by = "'dim_Calendar'[WeeknYear]" + (", 'dim_Stores'[Badge]" if badges[0] else "")
    keys = ", ".join(str(year * 100 + w) for w in weeks)
    named = ", ".join(f"\"{name}\", {measure}" for name, measure in COVERAGE.items())
    frame = dax(port, f"EVALUATE SUMMARIZECOLUMNS ( {by}, TREATAS ( {{ {keys} }}, 'dim_Calendar'[WeeknYear] ), "
                      f"TREATAS ( {{ \"{team}\" }}, 'dim_Channel'[Channel] ), {named} )")
    out: dict[tuple[int, str | None], tuple[int, int, int]] = {}
    for row in frame.to_dict("records"):
        badge = str(row.get("Badge", "")).strip().upper() or None
        if badge not in badges:
            continue
        values = [pd.to_numeric(row[name], errors="coerce") for name in COVERAGE]
        if not any(pd.isna(value) for value in values):
            out[(int(row["WeeknYear"]) % 100, badge)] = tuple(int(value) for value in values)
    missing = [f"W{week}" + (f" {badge}" if badge else "") for week in weeks for badge in badges if (week, badge) not in out]
    if missing:
        raise ValueError(f"The dashboard has no {channel} coverage for {', '.join(missing)}")
    return out


def _with_previous(frame, group, name_column, source_column, column, label, periods, year) -> list[dict]:
    key = column.split("[")[1][:-1]
    values = {(r[source_column], int(r[key]) % 100): r["Pct"] for r in frame.to_dict("records")}
    current, previous = periods[-1], periods[-2] if len(periods) > 1 else None
    out = []
    for (name, period), value in values.items():
        row = {"chart_group": group, name_column: name, "period": label(year * 100 + period), "value": value,
               "lfl_prev_value": values.get((name, previous), float("nan")) if period == current else float("nan")}
        out.append(row)
    return out


def merge(frame: pd.DataFrame, channel: str, periods: list[int], *, by_period: bool = False) -> pd.DataFrame:
    """The app frame with every Distribution group replaced by the dashboard's figures."""
    keep = frame[~frame["chart_group"].isin(GROUPS)]
    return pd.concat([keep, rows(channel, periods, by_period=by_period)], ignore_index=True)
