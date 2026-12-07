"""Roll last period's scorecards forward one period (Impulse and Grocery), without the app or Power BI Desktop.

The period, its labels, cover dates and last period's end come from the dashboard's Client calendar for the period the
reporting week closes (SCORECARD_WEEK, or the dashboard's reporting week): nothing is typed in per period (2 November 2026).
Built for P10 = W38-W41 first; the rules agreed for it (12 October 2026) carry on:
  * Distribution (tiers, products, brands, fascias, RetailerA / RetailerE): the product owner's dashboard, period view, exactly
    (dashboard_source.py); its period figure is the as-of position at the end of the period (= W41).
  * Change is against last period on today's rules (; P10 had compared with P9 as published,
    12 October 2026). Every tier figure is recomputed from the dashboard, and so is the whole of Grocery's product and
    Distribution trends, 2025 included, because ranging changes every Grocery product figure and year on year has to stay
    like for like. Impulse products, Space, Cases, Coverage, BRANDD and POS keep their published history (RetailerD's BRANDD too,
    though Bannero joins it from P12: below).
  * Period Headlines (slide 3, hidden) summarises the fascia headline slides: the fascia with the highest Core Range T1
    and its tiers, Tier 3's change by fascia, the biggest NPD rise and Space's change by fascia (P10 had left it as P9's).
  * The Distribution By Period tables average the launched products only: a chart's 0 before a launch stays out of SPLY and
    last period, as P9's own tables did (P10's RetailerA Brandb SPLY had counted Pineapple & Passion Fruit's 0).
  * The Distribution By Period tables are the averages of each brand's product charts (P9's own method), with SPLY
    from the charts' same period last year; year on year stays in the period decks.
  * Space and Cases: the period's figures (Cases from the dashboard; Space from the published Shelf Space Model
    model through the REST API since 30 October 2026, which must have refreshed after the period's closing Sunday; it
    refreshes in the service after the dashboard each morning since 2 November 2026; before, the Share of Shelf dashboard
    open in Desktop). Coverage: journey-plan stores with a completed call in the 4 weeks to
    the period's last week (88.2% Impulse, as agreed for W41), from the dashboard's Coverage page since P12 (the product owner
    after the dashboard audit; to P11 the app's weekly frame for that week, which had kept P10's
    journey plan and left out calls by reps whose Field System account has since closed). P12, the first period on the
    dashboard's coverage, compares with P11 recomputed the same way (like for like); later periods with last period as
    published (COVERAGE_FROM_PERIOD).
  * Tiers are cumulative since 27 October 2026 (dashboard_source.TIER_GROUPS, as the dashboard's dim_TierGroup: Tier 2 = Tier 1 + 2 products, Tier 3 = all
    three) and Grocery counts a product only where the store ranges it (the dashboard's In Range rule).
  * BRANDD (Impulse by fascia, the Impulse table's WHS / RetailerD rows, and Grocery's RetailerA / RetailerE): the Off Licence dashboard
    (Client_brandd_OffLicence) at the period's last week, via fetch_brandd.py. Every off-licence store is in the base;
    stores never checked count as not stocked. The table rows compare with last period's end on
    the same basis.
  * RetailerD is Bannerj, Bannerm, Bannerk, Bannerg, BANNERQ and Bannero ("Bannero is RetailerD", ; from 30 October 2026
    it had left Bannero out, as P11's master did). Its headline compares with last period recomputed on that basis. Its BRANDD
    slide keeps every earlier period as published, so it counts Bannero from P12 on ("Keep past periods as published; Bannero
    from P12", ); P12's period-on-period changes there compare like for like, with P11 counted
    with Bannero, and the slide says "RetailerD includes Bannero from P12" (BRANDD_REGROUPED; "Note
    plus like-for-like change"). The BRANDD (RetailerD) table row compares with last period on today's figures, as the table's
    BRANDD rows always do, so with Bannero in both.
  * Call completion and the reasons calls weren't made: the dashboard's Coverage page, "Calls by outcome" for the 4 weeks
    to the period end. Grocery's total Distribution box: the period's Tier 1 for RetailerA and RetailerE together.
  * POS Activations: last period's slide plus the Energy activations since its cut-off (fetch_pos_activations.py). From P11
    a WOW box (the Christmas WOW and pallet skirt) sits above TOTAL.
  * Impulse is a master wrap-up in P10's total layout, then badge decks made from it,
    regrouped on 11 November 2026: WHS (All WHS incl. Bannerf, RetailerB, RetailerC, Bannerf) and RetailerD (All RetailerD: RetailerD,
    Bannero included, and Fresh; then Bannerj); no Generics deck. Each section has its own divider, table, every product
    chart and a BRANDD slide, read from the dashboard back to P1 2025 every period (period_sections.py). P11's first build
    split the master itself by badge (9 November 2026); it was rebuilt this way before it was sent.

Usage: py -3 period_deck_update.py [impulse] [grocery] [groups]   (writes Periods/Period <n>/Client-Impulse-P<n>.pptx,
       Client-Grocery-P<n>.pptx and, from the Impulse master, Client-Impulse-{WHS,RetailerD}-P<n>.pptx; or under
       PERIODS_OUT). build_scorecards.py runs it the Monday a period closes.
"""
from __future__ import annotations

import copy
import functools
import json
import os
import re
import subprocess
import sys
from pathlib import Path

import pandas as pd
from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR
from pptx.util import Pt

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import dashboard_source as ds  # noqa: E402
import scorecard_config as config  # noqa: E402
import weekly_deck_update as u  # noqa: E402

# The period is the one the reporting week closes (u.WEEK, i.e. SCORECARD_WEEK or the dashboard's reporting week), worked
# out from the dashboard's Client calendar (30 October 2026: nothing typed in per period). Last period's decks are read from
# Periods; the new ones are written there too, or to PERIODS_OUT (the builder's staging folder).
_PERIOD = config.period_ending(u.WEEK)
if _PERIOD is None:
    raise SystemExit(f"W{u.WEEK} doesn't close a Client period: set SCORECARD_WEEK to a period's last week")
PERIODS = config.PERIODS
OUT_ROOT = Path(os.environ.get("PERIODS_OUT", PERIODS))
PERIOD, PREV = _PERIOD["number"], _PERIOD["number"] - 1
_YY = config.YEAR % 100
LABEL, PREV_LABEL, SPLY_LABEL = f"P{PERIOD} {_YY}", f"P{PREV} {_YY}", f"P{PERIOD} {_YY - 1}"
COVER_DATES = f"WC {_PERIOD['start']:%d/%m/%Y} – WC {_PERIOD['end']:%d/%m/%Y}"   # P10: "WC 14/09/2026 – WC 11/10/2026"
IMPULSE_PALETTE = ("00C864", "DC3232", "7F7F7F")   # the P9 decks' own period-on-period colours
GROCERY_PALETTE = ("00C864", "D91F26", "7F7F7F")
TBC = "TBC"

BRANDD_GROUPS, BRANDD_FLAVOURS = ("WHS", "RetailerD"), ("LEMON", "GRAPEFRUIT", "PEACH")
PREV_PERIOD_END_WEEK = _PERIOD["prev_end_week"]   # P10: 37 (P9 = W34-W37)
POS_CATEGORIES = ("GROCERY STACKER", "GROCERY FSDU", "FSDU", "LAMA", "STACKER", "WOW")   # WOW from P11 (9 November 2026)
# Bannero is RetailerD. RetailerD's Space takes the RetailerD and
# BANNERO buying groups: the dashboard and the Shelf Space Model kept Bannero as a group of its own from 30 October (Share of
# Shelf from 2 November) until 13 November 2026, when they put it in RetailerD too. A store has one buying group, so Bannero counts
# once either way. The RetailerD headline compares with last period recomputed on the same basis, every figure; the other
# fascias' tiers are recomputed (RESTATED_HEADLINES, ) and their other figures compare with last
# period as published.
FASCIAS = {"RetailerD": ("'dim_Visits'[Badge]", ("BANNERJ", "BANNERM", "BANNERK", "BANNERG", "BANNERQ", "BANNERO"), "'dim_Stores'[Buying Group]",
                   ("RetailerD", "BANNERO")),
           "RetailerB": ("'dim_Visits'[Badge]", ("RETAILERB",), "'dim_Stores'[Badge]", ("RETAILERB",)),
           "RetailerC": ("'dim_Visits'[Badge]", ("RETAILERC",), "'dim_Stores'[Badge]", ("RETAILERC",))}
RECOMPUTE_PREVIOUS = {"RetailerD"}
# BRANDD slides of the master drawn on today's grouping for every period, from the Off Licence figures at each period's last
# week (period_sections' drawn slides). None: RetailerD's keeps its earlier periods as published and counts Bannero from P12
# ("Keep past periods as published; Bannero from P12"), as every fascia's BRANDD slide keeps its.
RESTATED_BRANDD: set[str] = set()
# A fascia whose BRANDD grouping changed, with its earlier periods kept as published: the (year, period) the change starts and
# the note its slide carries from then on. That period's period-on-period changes compare like for like, with last period's
# end on the new grouping (the Off Licence figures, as the Distribution By Period table's BRANDD rows), not with the published
# point. RetailerD takes in Bannero from P12 2026.
BRANDD_REGROUPED = {"RetailerD": ((2026, 12), "RetailerD includes Bannero from P12")}
REGROUP_NOTE_NAME = "Regroup Note"
RESTATED_HEADLINES = ("Core Range T1", "Core Range T2", "Core Range T3")
NPD_NAMES = {"Mandarin": "Branda Zero Mandarin", "Brandb P&PF": "Brandb Pineapple & Passion Fruit",
             "BrandX 4-can avg": "BrandX 4-can average"}
HEADLINES_PALETTE = ("6BD22D", "E4051F", "A9B4C2")   # Period Headlines' (slide 3) own colours
BRAND_X_CANS = ("BRAND_X KIWI GUAVA 355ML", "BRAND_X MANGO LEMONADE 355ML", "BRAND_X RASPBERRY PEACH 355ML",
                "BRAND_X STRAWBERRY WATERMELON 355ML")

# The period decks label products by short names; (brand from the slide title, label key) -> dashboard product.
PRODUCTS = {
    ("ENERGY", "ORIGINAL380ML"): "BRANDA ENERGY ORIGINAL 380ML",
    ("ENERGY", "ORIGINAL500ML"): "BRANDA ENERGY ORIGINAL 500ML (PMP/NON FLASHED)",
    ("ENERGY", "ORIGINAL330ML"): "BRANDA ENERGY ORIGINAL CAN 330ML (PMP/NON FLASHED)",
    ("ENERGY", "ORANGE380ML"): "BRANDA ENERGY ORANGE 380ML",
    ("ENERGY", "ORANGE500ML"): "BRANDA ENERGY ORANGE 500ML (PMP/NON FLASHED)",
    ("ENERGY", "ENERGYCHERRY500ML"): "BRANDA ENERGY CHERRY 500ML",
    ("SPORT", "ORANGE750ML"): "BRANDA SPORT ORANGE 750ML PMP €2.50",
    ("SPORT", "ORANGE500ML"): "BRANDA SPORT ORANGE 500ML (PMP/NON FLASHED)",
    ("SPORT", "ORANGESPARKLING500ML"): "BRANDA SPORT ORANGE CARBONATED SPARKLING 500ML",
    ("SPORT", "COOLMINT500ML"): "BRANDA SPORT COOL MINT 500ML NON FLASHED",
    ("SPORT", "RASPBERRY500ML"): "BRANDA SPORT RASBERRY 500ML (PMP/NON FLASHED)",
    ("SPORT", "FRUITPUNCH750ML"): "BRANDA SPORT FRUIT PUNCH 750ML PMP €2.50",
    ("SPORT", "RASPBERRY750ML"): "BRANDA SPORT RASPBERRY 750ML PMP €2.50",
    ("SPORT", "BRANDC"): "BRANDC 420ML",
    ("BRANDB", "BRANDB500MLBC"): "BRANDB BLACKCURRANT 500ML",
    ("BRANDB", "BRANDB500ML"): "BRANDB BLACKCURRANT 500ML",
    ("BRANDB", "TETRABRANDB250MLBC"): "BRANDB BLACKCURRANT TETRA CARTON 250ML",
    ("BRANDB", "TETRABRANDB250ML"): "BRANDB BLACKCURRANT TETRA CARTON 250ML",
    ("BRANDB", "BRANDBSUMMERFRUITS500ML"): "BRANDB SUMMER FRUITS 500ML",
    ("BRANDB", "BRANDBPINEAPPLEPASSIONFRUIT500ML"): "BRANDB PINEAPPLE & PASSION FRUIT 500ML",
    ("BRANDB", "BRANDBLIGHT500ML"): "BRANDB LIGHT BLACKCURRANT 500ML",
    ("BRANDB", "BRANDBBLACKCURRANTNAS850ML"): "BRANDB BLACKCURRANT NAS 850ML",
    ("BRANDB", "BRANDB850ML"): "BRANDB BLACKCURRANT 850ML",
    ("ALERT", "ALERTORIGINAL"): "BRANDA ALERT ORIGINAL CAN 500ML",
    ("ALERT", "ALERTBLUERUSH500ML"): "BRANDA ALERT BLUE RUSH CAN 500ML",
    ("ALERT", "ALERTBLUERUSH330ML"): "BRANDA ALERT BLUE RUSH CAN 500ML",  # only the 500ml can is audited
    ("ZERO", "ZEROMANDRIN500ML"): "BRANDA ZERO MANDRIN 500ML",
    ("ZERO", "ZEROPINK500ML"): "BRANDA ZERO PINK 500ML (PMP/NON FLASHED)",
    ("ZERO", "ZEROORIGINAL500ML"): "BRANDA ZERO ORIGINAL 500ML (PMP/NON FLASHED)",
    ("ZERO", "ZERO330MLPMPONLY"): "BRANDA ZERO ORIGINAL CAN PMP €1.50 330ML",
    ("BRAND_X", "BRAND_XKIWIGUAVA355ML"): "BRAND_X KIWI GUAVA 355ML",
    ("BRAND_X", "BRAND_XMANGOLEMONADE355ML"): "BRAND_X MANGO LEMONADE 355ML",
    ("BRAND_X", "BRAND_XRASPBERRYPEACH355ML"): "BRAND_X RASPBERRY PEACH 355ML",
    ("BRAND_X", "BRAND_XPEACHRASPBERRY355ML"): "BRAND_X RASPBERRY PEACH 355ML",
    ("BRAND_X", "BRAND_XSTRAWBERRYWATERMELON355ML"): "BRAND_X STRAWBERRY WATERMELON 355ML",
    ("4PACKS", "ORIGINAL4PACK"): "BRANDA ENERGY ORIGINAL 4PK 380ML PMP €5.00",
    ("4PACKS", "ORANGE4PACK"): "BRANDA ENERGY ORANGE 4PK 380ML PMP €5.00",
    ("4PACKS", "ZERO4PACK"): "BRANDA ZERO ORIGINAL 4PK 380ML PMP €5.00",
    ("BRANDD", "BRANDDLEMON"): "BRANDD LEMON 330ML",
    ("BRANDD", "BRANDDGRAPEFRUIT"): "BRANDD GRAPEFRUIT 330ML",
    ("BRANDD", "BRANDDPEACH"): "BRANDD PEACH 330ML",
}

log: list[str] = []


# --- helpers ----------------------------------------------------------------------------------------------------------

def texts(slide) -> list[str]:
    return [" ".join(s.text_frame.text.split()) for s in slide.shapes if s.has_text_frame and s.text_frame.text.strip()]


def slide_brand(slide) -> tuple[str, str | None]:
    """(title, brand) from the slide's top-most text that names a brand (labels sit lower, e.g. 'Zero 4 Pack')."""
    shapes = sorted((s for s in slide.shapes if s.has_text_frame and s.text_frame.text.strip()), key=lambda s: s.top)
    for shape in shapes:
        title = " ".join(shape.text_frame.text.split())
        if brand_of(title):
            return title, brand_of(title)
    return (" ".join(shapes[0].text_frame.text.split()) if shapes else ""), None


def brand_of(title: str) -> str | None:
    up = title.upper()
    if up.startswith("BRANDD"):
        return "BRANDD"
    if "4 PACK" in up:
        return "4PACKS"
    word = re.match(r"[A-Z]+", up)
    return word.group(0) if word and word.group(0) in {"ENERGY", "SPORT", "BRANDB", "ALERT", "ZERO", "BRAND_X"} else None


def layout(slide):
    """(chart, label, callout) by position, as weekly_deck_update.chart_layout, for period-on-period callouts."""
    shapes = [s for s in slide.shapes if s.has_text_frame]
    callouts = [s for s in shapes if "period-on-period" in s.text_frame.text or s.name.startswith(("WoW", "PoP"))]
    labels = [s for s in shapes if s.text_frame.text.strip() and s not in callouts
              and not s.text_frame.text.strip().startswith(u.ARROWS)]
    out = []
    for chart in (s for s in slide.shapes if s.has_chart):
        above = [s for s in labels if 0 <= chart.top - s.top <= int(0.75 * u.INCH) and s.left < chart.left + chart.width]
        label = min(above, key=lambda s: chart.top - s.top) if above else None
        anchor = label.top if label is not None else chart.top - int(0.4 * u.INCH)
        near = [s for s in callouts if abs(s.top - anchor) <= int(0.35 * u.INCH)]
        out.append((chart, label, min(near, key=lambda s: abs(s.top - anchor)) if near else None))
    return out


def signed(delta: float, unit: str = "%") -> str:
    """'+1.2%', '-0.4%', and a flat change as '0.0%' (as the P9 decks write it)."""
    return f"{delta:+.1f}{unit}" if delta else f"0.0{unit}"


def shown_change(current: float, previous: float) -> float:
    """Change against P9 / last year as published: between the figures as shown (one decimal), so each slide adds up."""
    return u.change(u.r1(current), u.r1(previous))


def pop_text(current: float, previous: float, palette) -> tuple[str, str]:
    up, down, flat = palette
    delta = shown_change(current, previous)
    if delta >= 0.1:
        return f"▲ +{delta:.1f}% period-on-period", up
    if delta <= -0.1:
        return f"▼ {delta:.1f}% period-on-period", down
    return "▬ 0.0% period-on-period", flat


def colour(palette, delta: float) -> str:
    up, down, flat = palette
    return up if delta > 0 else down if delta < 0 else flat


def append_period(chart, label: str, value: float, before: str | None = None, fill: float | None = None) -> tuple[list, list]:
    """Add (or replace) one period at the end of a period trend chart; every earlier period stays as published.
    `fill` puts a value at `before` when that period is missing (a chart that was never updated)."""
    plot = chart.plots[0]
    cats = [str(c) for c in plot.categories]
    # one value per category: a value past the last one (P10's Zero 4 Pack, misplaced in P10's build from P9's trailing
    # gap) would put every later point a period late (10 November 2026)
    vals = list(plot.series[0].values)[:len(cats)]
    vals += [None] * (len(cats) - len(vals))
    if before and fill is not None and before not in cats:
        cats.append(before)
        vals.append(u.r1(fill))
    if label in cats:
        vals[cats.index(label)] = u.r1(value)
    else:
        cats.append(label)
        vals.append(u.r1(value))
    u.replace_chart(chart, cats, vals)
    return cats, vals


def set_point(chart, series_match, category: str, value: float, quiet: bool = False) -> None:
    """One point on a bar chart: through its data sheet when embedded, else (the Space Trend chart is linked to an
    external workbook) straight into the chart's cached values, which is what the slide shows."""
    cats = [str(c) for c in chart.plots[0].categories]
    values = [[v for v in s.values] for p in chart.plots for s in p.series]
    names = [str(s.name) for p in chart.plots for s in p.series]
    target = next(i for i, n in enumerate(names) if series_match(n))
    values[target][cats.index(category)] = value
    link = chart._chartSpace.find(f"{u.CHART_NS}externalData")
    linked = link is not None and chart.part.rels[link.get(u.qn("r:id"))].is_external
    if not linked:
        u.rewrite_series(chart, cats, values)
        label_like_previous([s for p in chart.plots for s in p.series][target]._element, cats.index(category), value)
        return
    ser = [s for p in chart.plots for s in p.series][target]._element
    cache = ser.find(f"{u.CHART_NS}val/{u.CHART_NS}numRef/{u.CHART_NS}numCache")
    idx = str(cats.index(category))
    point = next((pt for pt in cache.findall(f"{u.CHART_NS}pt") if pt.get("idx") == idx), None)
    if point is None:
        point = etree.SubElement(cache, f"{u.CHART_NS}pt")
        point.set("idx", idx)
        etree.SubElement(point, f"{u.CHART_NS}v")
        later = [pt for pt in cache.findall(f"{u.CHART_NS}pt") if int(pt.get("idx")) > int(idx)]
        if later:
            later[0].addprevious(point)
    point.find(f"{u.CHART_NS}v").text = repr(value)
    label_like_previous(ser, int(idx), value)
    if not quiet:
        log.append(f"    (linked chart: {category} written to the slide's cached values; its external workbook is not updated)")


def label_like_previous(ser, index: int, value: float) -> None:
    """These bar charts label each bar separately and hide the future ones: show the new bar's label exactly like the
    previous bar's (same position and style), with its own value where the label is typed."""
    labels = ser.find(f"{u.CHART_NS}dLbls")
    if labels is None:
        return
    by_index = {d.find(f"{u.CHART_NS}idx").get("val"): d for d in labels.findall(f"{u.CHART_NS}dLbl")}
    current, previous = by_index.get(str(index)), by_index.get(str(index - 1))
    if previous is None or previous.find(f"{u.CHART_NS}delete") is not None:
        return
    if current is not None and current.find(f"{u.CHART_NS}delete") is None:
        return
    clone = copy.deepcopy(previous)
    clone.find(f"{u.CHART_NS}idx").set("val", str(index))
    for text in clone.iter(u.qn("a:t")):
        if re.search(r"\d", text.text or ""):
            decimals = len(re.search(r"\.(\d+)", text.text).group(1)) if "." in (text.text or "") else 0
            text.text = f"{100 * value:.{decimals}f}%" if "%" in text.text else f"{value:.{decimals}f}"
    if current is not None:
        current.addprevious(clone)
        labels.remove(current)
    else:
        previous.addnext(clone)


def set_cell(cell, text: str, color: str | None = None) -> None:
    u.set_paragraph(cell.text_frame.paragraphs[0], text, color)


def pct(value: float, decimals: int = 1) -> str:
    return f"{u.r1(value):.1f}%" if decimals == 1 else f"{round(value, decimals):.{decimals}f}%"


# --- data -------------------------------------------------------------------------------------------------------------

def dashboard_values(channel: str) -> pd.DataFrame:
    rows = ds.rows(channel, [PREV, PERIOD], by_period=True)
    rows["pct"] = 100 * rows["value"]
    rows["fascia"] = rows["fascia"].where(rows["fascia"].notna(), None)
    return rows


def trend_history(channel: str) -> pd.DataFrame:
    """Every period of last year and of this year to date, products and tiers, on today's rules: the restated trends
    (2 November 2026)."""
    groups = ("distribution_tier_trend", "distribution_sku")
    rows = pd.concat([ds.rows(channel, list(range(1, 14)), by_period=True, year=config.YEAR - 1, groups=groups),
                      ds.rows(channel, list(range(1, PERIOD + 1)), by_period=True, year=config.YEAR, groups=groups)],
                     ignore_index=True)
    rows["pct"] = 100 * rows["value"]
    rows["fascia"] = rows["fascia"].where(rows["fascia"].notna(), None)
    return rows


def deck_period(category: str) -> str | None:
    """A chart's period label as the dashboard writes it: "P10 26" -> "P10 2026"."""
    match = re.fullmatch(r"P(\d+) (\d\d)", category.strip())
    return f"P{int(match.group(1))} 20{match.group(2)}" if match else None


def tier_value(rows: pd.DataFrame, tier: str, fascia: str | None, period: str) -> float | None:
    hit = rows[rows.chart_group.eq("distribution_tier_trend") & rows.tier.eq(tier) & rows.period.eq(period)]
    hit = hit[hit.fascia.isna()] if fascia is None else hit[hit.fascia.eq(fascia)]
    return float(hit["pct"].iloc[0]) if len(hit) else None


def product_value(rows: pd.DataFrame, product: str, fascia: str | None, period: str | None = None) -> float | None:
    """The dashboard's figure for a product (in a fascia) in a period, e.g. "P10 2026" (default: this period)."""
    hit = rows[rows.chart_group.eq("distribution_sku") & rows.period.eq(period or f"P{PERIOD} {config.YEAR}")
               & rows.sku.map(u.key).eq(u.key(product))]
    hit = hit[hit.fascia.isna()] if fascia is None else hit[hit.fascia.eq(fascia)]
    return float(hit["pct"].iloc[0]) if len(hit) else None


SHARE = "share"   # query()/scalar() target: the published Share of Shelf model, the period Space figures' source


@functools.lru_cache(maxsize=1)
def share_port() -> str:
    """The period Space figures' source since 27 October 2026: the published Shelf Space Model, read through
    the REST API (30 October 2026; before, the Share of Shelf dashboard open in Power BI Desktop). It must have refreshed
    after the period's closing Sunday (its calendar ends at the last completed visit, which can be the Friday before)."""
    status, ended = config.share_refreshed()
    if status != "Completed" or ended is None or ended.date() <= _PERIOD["end"]:
        raise SystemExit(f"{config.SHARE_MODEL}'s last refresh ({status}{f', {ended:%d %b %H:%M}' if ended else ''}) isn't after "
                         f"P{PERIOD}'s end ({_PERIOD['end']:%d %b}). It refreshes after the dashboard each morning; refresh it "
                         "(tools\\build_share_service_model.py --refresh), then build the period decks again.")
    return SHARE


def _dax(port, query_text: str) -> pd.DataFrame:
    return config.share_dax(query_text) if port == SHARE else ds.dax(port, query_text)


def query(by: str, filters: str, measure: str, port=None, period: int | None = None) -> pd.DataFrame:
    port = port or ds.desktop_port()
    frame = _dax(port, f"EVALUATE SUMMARIZECOLUMNS ( {by}, TREATAS ( {{ {config.YEAR}{period or PERIOD:02d} }}, 'dim_Calendar'[Client PeriodnYear] ), "
                       f"{filters}, \"V\", {measure} )")
    frame["V"] = 100 * pd.to_numeric(frame["V"], errors="coerce")
    return frame


def scalar(filters: str, measure: str, port=None, period: int | None = None) -> float:
    port = port or ds.desktop_port()
    frame = _dax(port, f"EVALUATE ROW ( \"V\", CALCULATE ( {measure}, TREATAS ( {{ {config.YEAR}{period or PERIOD:02d} }}, "
                       f"'dim_Calendar'[Client PeriodnYear] ), {filters} ) )")
    return float(pd.to_numeric(frame["V"], errors="coerce").iloc[0])


# Coverage comes from the dashboard from this period (after the dashboard audit, R043:
# P11's master took 81.3%, 1,079 / 1,327, from the app's frame, where the dashboard has 83.6%, 1,102 / 1,318). This period
# compares with last period recomputed from the dashboard, like for like, as the tiers did when their rules changed
# (2 November 2026); later periods compare with last period as published, as before.
COVERAGE_FROM_PERIOD = 12


def coverage_counts(channel: str, week: int | None = None) -> dict[str, tuple[int, int]]:
    """Journey-plan stores with a completed call in the 4 weeks to `week` (the period's last week unless given), and the
    plan's stores, as the dashboard's Coverage page counts them (dashboard_source.coverage), the rule P10's figures were
    worked out by hand with (agreed for W41). Keys: fascia (RETAILER_A, RETAILER_E, CONVENIENCE) and TOTAL."""
    week = week or u.WEEK
    figures = ds.coverage(channel, [week])
    out = {(badge or "CONVENIENCE"): (visited, plan) for (_, badge), (visited, plan, _) in figures.items()}
    out["TOTAL"] = (sum(v[0] for v in out.values()), sum(v[1] for v in out.values()))
    log.append(f"  Coverage (dashboard, 4 weeks to W{week}): " + ", ".join(f"{k} {a}/{b}" for k, (a, b) in out.items()))
    return out


def previous_coverage(channel: str, published: float, key: str = "TOTAL") -> float:
    """Last period's coverage for this period's change: as published, except in the first period on the dashboard's
    coverage (COVERAGE_FROM_PERIOD), which recomputes it from the dashboard at last period's last week."""
    if PERIOD != COVERAGE_FROM_PERIOD:
        return published
    visited, plan = coverage_counts(channel, PREV_PERIOD_END_WEEK)[key]
    restated = 100 * visited / plan
    log.append(f"  Restated {PREV_LABEL} {channel} coverage from the dashboard (like for like): {restated:.2f}% "
               f"({visited:,} / {plan:,}); published {published:.2f}%")
    return restated


def treat(column: str, values) -> str:
    return f"TREATAS ( {{ {', '.join(json.dumps(v) for v in values)} }}, {column} )"


def call_outcomes(channel: str) -> dict:
    """The dashboard's Coverage page, "Calls by outcome": calls in the 4 weeks to the period's last week, by outcome.
    Line Sort 100 = completed, 200 = not made with a reason (201-299 the reasons), 300 = not made, no reason given."""
    port = ds.desktop_port()
    channel_filter = treat("'dim_Channel'[Channel]", [channel])
    week_filter = treat("'dim_Calendar'[Week & Year]", [f"W{u.WEEK} 2026"])
    frame = ds.dax(port, "EVALUATE SUMMARIZECOLUMNS ( 'dim_CallBreakdown'[Line Sort], 'dim_CallBreakdown'[Line], "
                         f"{channel_filter}, {week_filter}, \"Calls\", [# Calls (Breakdown Line)] )")
    frame.columns = [c.split("[")[-1].rstrip("]") for c in frame.columns]
    frame["Calls"] = pd.to_numeric(frame["Calls"], errors="coerce").fillna(0).astype(int)
    frame["Line Sort"] = pd.to_numeric(frame["Line Sort"]).astype(int)
    frame["Line"] = frame["Line"].astype(str).str.strip()   # the dashboard indents the reasons under their group
    count = dict(zip(frame["Line Sort"], frame["Calls"]))
    reasons = frame[frame["Line Sort"].between(201, 299)].sort_values(["Calls", "Line Sort"], ascending=[False, True])
    out = {"completed": count.get(100, 0), "reason": count.get(200, 0), "no_reason": count.get(300, 0),
           "reasons": list(zip(reasons["Line"], reasons["Calls"]))}
    out["total"] = out["completed"] + out["reason"] + out["no_reason"]
    if out["total"] == 0 or sum(n for _, n in out["reasons"]) != out["reason"]:
        raise ValueError(f"call outcomes for {channel} don't add up: {out}")
    log.append(f"  Calls ({channel}, 4 weeks to W{u.WEEK}): {out['total']:,} | completed {out['completed']:,} | reason given "
               f"{out['reason']:,} | no reason {out['no_reason']:,} | " + ", ".join(f"{k} {n}" for k, n in out["reasons"]))
    return out


IMPULSE_VISITS = treat("'dim_Visits'[Channel]", ["IMPULSE"])
LATEST_AS_OF = treat("'Visit Scope'[Scope]", ["Latest As Of"])
DRINK_NOW = treat("'dim_Products'[Section]", ["Drink Now"])
IMPULSE_CHANNEL = treat("'dim_Channel'[Channel]", ["IMPULSE"])
GROCERY_CHANNEL = treat("'dim_Channel'[Channel]", ["GROCERY"])


# --- shared slide updates ----------------------------------------------------------------------------------------------

def restate_points(chart, history: pd.DataFrame, product: str, fascia: str | None) -> tuple[dict[str, float], list[str]]:
    """Every period already on a product chart, recomputed from the dashboard on today's rules (2 November 2026). Returns
    the published values that changed (label -> published) and the periods with a published figure but no dashboard one,
    which keep theirs (a launch's earlier periods, shown as 0, have neither and stay 0)."""
    plot = chart.plots[0]
    cats = [str(c) for c in plot.categories]
    vals = list(plot.series[0].values)
    changed, kept = {}, []
    for i, cat in enumerate(cats):
        period = deck_period(cat)
        value = product_value(history, product, fascia, period) if period else None
        if value is None:
            if vals[i]:
                kept.append(cat)
        elif vals[i] is None or u.r1(value) != u.r1(vals[i]):
            changed[cat] = vals[i]
            vals[i] = u.r1(value)
    u.replace_chart(chart, cats, vals)
    return changed, kept


def update_product_charts(slide, rows, fascia, palette, brandd=None, fills=None, history=None) -> dict[str, list[tuple[str, float]]]:
    """This period on every product chart of a slide; returns brand -> [(product, value)] for the tables. `fills`: published
    values for charts that were never given last period's point. `history` (Grocery): restate every earlier period first."""
    title, brand = slide_brand(slide)
    found: dict[str, list] = {}
    for chart, label, callout in layout(slide):
        cats = [str(c) for c in chart.chart.plots[0].categories]
        if not cats or not re.match(r"P\d+ \d\d", cats[-1]):
            continue
        name = " ".join(label.text_frame.text.split()) if label is not None else ""
        product = PRODUCTS.get((brand, u.key(name)))
        stray = list(chart.chart.plots[0].series[0].values)[len(cats):]
        if stray:
            log.append(f"  ! '{name}' ({title[:24]}) had {len(stray)} value(s) past its last category ({stray}): dropped, so "
                       f"{LABEL} sits under its own label")
        if brandd is not None:
            group = next(g for g in ("RETAILERC", "RETAILERB", "RetailerD", "RETAILER_A", "RETAILER_E") if g.lower() in title.lower())
            flavour = next(f for f in ("LEMON", "GRAPEFRUIT", "PEACH") if f.lower() in name.lower())
            value = brandd[group][f"W{u.WEEK}"][flavour]
        else:
            value = product_value(rows, product, fascia) if product else None
        if value is None:
            log.append(f"  ! no {LABEL} figure for '{name}' ({brand}, {fascia or 'Impulse'}): chart left as published")
            continue
        restated = ""
        if history is not None and brandd is None:
            changed, kept = restate_points(chart.chart, history, product, fascia)
            restated = f" | restated {len(changed)} of {len(cats)} periods ({PREV_LABEL} published {changed.get(PREV_LABEL, 'same')})"
            if kept:
                log.append(f"  ! '{name}' ({fascia}): no dashboard figure for {', '.join(kept)}: kept as published")
        published = dict(zip(cats, chart.chart.plots[0].series[0].values))
        fill = None
        if PREV_LABEL not in published and fills and (brand, u.key(name)) in fills:  # e.g. Zero 4 Pack, never updated to P9
            fill = fills[(brand, u.key(name))]
            log.append(f"  ! '{name}' had no {PREV_LABEL} point: {fill} added, the value the published {PREV_LABEL} table implies")
        cats, vals = append_period(chart.chart, LABEL, value, PREV_LABEL, fill)
        previous = dict(zip(cats, vals)).get(PREV_LABEL)
        if callout is not None and previous is not None:
            message, color = pop_text(value, previous, palette)
            u.set_lines(callout, [message], [color])
        found.setdefault(brand, []).append((name, value))
        log.append(f"  {fascia or '':6} {title[:24]:24} | {name[:34]:34} {PREV_LABEL} {previous} -> {LABEL} {u.r1(value)}{restated}")
    return found


def implied_fills(prs, published: dict[str, float]) -> dict[tuple[str, str], float]:
    """For a brand with exactly one chart lacking its P9 point: the value the published P9 table average implies
    (table x charts - the other charts' P9), so P9 stays as published."""
    groups: dict[str, list] = {}
    for slide in prs.slides:
        _, brand = slide_brand(slide)
        for chart, label, _ in layout(slide):
            cats = [str(c) for c in chart.chart.plots[0].categories]
            if not cats or not re.match(r"P\d+ \d\d", cats[-1]):
                continue
            points = dict(zip(cats, chart.chart.plots[0].series[0].values))
            name = " ".join(label.text_frame.text.split()) if label is not None else ""
            groups.setdefault(brand, []).append((u.key(name), points.get(PREV_LABEL)))
    fills = {}
    for brand, items in groups.items():
        missing = [k for k, v in items if v is None]
        row = published.get({"4PACKS": "4 PACKS"}.get(brand, brand or ""))
        if len(missing) == 1 and row is not None and row == row:
            fills[(brand, missing[0])] = round(row * len(items) - sum(v for _, v in items if v is not None), 1)
    return fills


def chart_points(prs, fascia_of_slide) -> dict[tuple, dict[str, list]]:
    """(fascia, brand) -> period label -> chart values, for the Distribution By Period tables."""
    out: dict[tuple, dict[str, list]] = {}
    for n, slide in enumerate(prs.slides, 1):
        _, brand = slide_brand(slide)
        if brand is None:
            continue
        for chart, _, _ in layout(slide):
            plot = chart.chart.plots[0]
            for cat, val in zip((str(c) for c in plot.categories), plot.series[0].values):
                if val is not None:
                    out.setdefault((fascia_of_slide(n), brand), {}).setdefault(cat, []).append(val)
    return out


def update_table(table, points, fascia, palette, percent: bool, restated: bool = False) -> list[tuple[str, float, float]]:
    """Category | this period | SPLY | % Diff YoY | last period | % Diff PoP, from the brand charts' averages. Last period is
    as published, or with `restated` (Grocery, 2 November 2026) the average of the charts' restated points."""
    brand_rows = {"BRAND_X": "BRAND_X", "ENERGY": "ENERGY", "BRANDB": "BRANDB", "SPORT": "SPORT", "ZERO": "ZERO",
                  "4 PACKS": "4PACKS", "BRANDD": "BRANDD"}
    moves = []
    for row in list(table.rows)[1:]:
        cells = list(row.cells)
        name = cells[0].text.strip()
        brand = brand_rows.get(name.upper())
        series = points.get((fascia, brand), {})
        now = series.get(LABEL)
        if fascia is None and (brand == "BRANDD" or name.upper().startswith("BRANDD")):
            continue   # brandd_rows()
        if brand is None or not now:
            for cell in cells[1:]:
                set_cell(cell, TBC, palette[2])
            log.append(f"  ! table row '{name}' ({fascia or 'Impulse'}): {TBC}")
            continue
        current = sum(now) / len(now)
        published = float(re.sub(r"[^0-9.\-]", "", cells[1].text) or "nan")
        # Launched products only: the charts show 0 for the periods before a launch, which P9's own tables left out of
        # their averages (RetailerA Brandb's P9 SPLY 76.1% = Brandb 500ml, Light and Tetra, not Pineapple & Passion Fruit's 0).
        before = [v for v in series.get(PREV_LABEL, []) if v]
        previous = sum(before) / len(before) if restated and before else published
        sply = [v for v in series.get(SPLY_LABEL, []) if v]
        last_year = sum(sply) / len(sply) if sply else None
        yoy = shown_change(current, last_year) if last_year else None
        pop = shown_change(current, previous)
        fmt = (lambda v: f"{u.r1(v):.1f}%") if percent else (lambda v: f"{u.r1(v):.1f}")
        set_cell(cells[1], fmt(current))
        set_cell(cells[2], fmt(last_year) if last_year else ("New" if percent else "—"))
        if yoy is None:
            set_cell(cells[3], "n/a" if percent else "—")
        else:
            set_cell(cells[3], f"{yoy:+.1f}" if percent else f"{yoy:+.1f}%", colour(palette, yoy))
        set_cell(cells[4], fmt(previous))
        set_cell(cells[5], f"{pop:+.1f}" if percent else f"{u.arrow(pop)} {pop:+.1f}%", colour(palette, pop))
        moves.append((name, current, pop))
        log.append(f"  table {fascia or 'Impulse'} {name}: {LABEL} {u.r1(current)} | SPLY {u.r1(last_year) if last_year else '-'} | "
                   f"{PREV_LABEL} {u.r1(previous)}{f' (published {published})' if restated else ''} | PoP {pop:+.1f}")
    return moves


def brandd_rows(table, brandd: dict, palette) -> None:
    """The Impulse table's BRANDD row becomes "BRANDD (WHS)" and "BRANDD (RetailerD)", as in the weeklies (weekly_deck_update.brandd_row):
    the mean of the three flavours at the period end, at one decimal, against last period's
    end (PREV_PERIOD_END_WEEK) on the same off-licence basis (P9's published 78.2 was a different measure). Until P11 the
    flavours were rounded to whole numbers first, which put P10's WHS at 48.0 where the weeklies' rule gives 47.9.
    No 2025 figures. The table keeps its height. A table already split (from P10 on) has its two rows updated in place."""
    rows = list(table.rows)
    height = sum(r.height for r in rows)
    labels = [r.cells[0].text.strip().upper() for r in rows]
    if "BRANDD" in labels:
        first = rows[labels.index("BRANDD")]
        first._tr.addnext(copy.deepcopy(first._tr))
        rows = list(table.rows)
        index = next(i for i, r in enumerate(rows) if r._tr is first._tr)
        targets = rows[index:index + 2]
    else:
        targets = [rows[labels.index(f"BRANDD ({g})")] for g in BRANDD_GROUPS]
    for group, row in zip(BRANDD_GROUPS, targets):
        now, prev = (brandd_mean(brandd, group, w) for w in (u.WEEK, PREV_PERIOD_END_WEEK))
        d = shown_change(now, prev)
        cells = list(row.cells)
        for cell, text in zip(cells, (f"BRANDD ({group})", f"{u.r1(now):.1f}", "—", "—", f"{u.r1(prev):.1f}")):
            set_cell(cell, text)
        set_cell(cells[5], f"{u.arrow(d)} {d:+.1f}%", colour(palette, d))
        log.append(f"  table Impulse BRANDD ({group}): {LABEL} {u.r1(now)} (W{u.WEEK}) | {PREV_LABEL} {u.r1(prev)} "
                   f"(W{PREV_PERIOD_END_WEEK}, off-licence basis) | PoP {d:+.1f}")
    for row in rows:
        row.height = height // len(rows)


def brandd_mean(brandd: dict, group: str, week: int) -> float:
    """A group's BRANDD figure for a week: the mean of its three flavours (fetch_brandd.py's series), as the weeklies."""
    return sum(brandd[group][f"W{week}"][f] for f in BRANDD_FLAVOURS) / len(BRANDD_FLAVOURS)


def like_for_like_callouts(slide, brandd: dict, group: str, palette) -> None:
    """The period a fascia's BRANDD grouping changes (BRANDD_REGROUPED): each flavour's period-on-period change against last
    period's end on the new grouping, the Off Licence figures at PREV_PERIOD_END_WEEK (as the table's BRANDD rows), not the
    published point before it, which counted the old grouping. The chart's points stay as they are."""
    data = brandd[group]
    if f"W{PREV_PERIOD_END_WEEK}" not in data:
        raise SystemExit(f"BRANDD {group}: brandd_series.json has no W{PREV_PERIOD_END_WEEK}, so {LABEL}'s period-on-period "
                         f"changes can't be measured against {PREV_LABEL} on the new grouping")
    for chart, label, callout in layout(slide):
        cats = [str(c) for c in chart.chart.plots[0].categories]
        if label is None or callout is None or not cats or not re.match(r"P\d+ \d\d", cats[-1]):
            continue
        flavour = next(f for f in BRANDD_FLAVOURS if f.lower() in label.text_frame.text.lower())
        now, before = data[f"W{u.WEEK}"][flavour], data[f"W{PREV_PERIOD_END_WEEK}"][flavour]
        message, color = pop_text(now, before, palette)
        u.set_lines(callout, [message], [color])
        points = dict(zip(cats, chart.chart.plots[0].series[0].values))
        log.append(f"  BRANDD {group} {flavour.title()}: {LABEL} {u.r1(now)} against {PREV_LABEL} {u.r1(before)} on the new "
                   f"grouping, not the published {points.get(PREV_LABEL)}: {message}")


def regroup_note(slide, text: str) -> None:
    """A note beside the slide's title saying where its grouping changes, in the master's own note style (Impulse
    Headlines' note: Mulish, A9B4C2), once: later periods' decks roll it forward with the slide."""
    if any(s.name == REGROUP_NOTE_NAME for s in slide.shapes):
        return
    box = slide.shapes.add_textbox(3050000, 960000, 3600000, 300000)   # right of "BRANDD RetailerD", on the title's line
    box.name = REGROUP_NOTE_NAME
    frame = box.text_frame
    frame.word_wrap = False
    frame.vertical_anchor = MSO_ANCHOR.BOTTOM
    run = frame.paragraphs[0].add_run()
    run.text = text
    run.font.name, run.font.size, run.font.bold = "Mulish", Pt(11), False
    run.font.color.rgb = RGBColor.from_string("A9B4C2")
    log.append(f"  {slide_brand(slide)[0]} note: '{text}'")


def update_brandd_fascia(slide, title: str, rows, brandd: dict, palette) -> None:
    """A fascia's BRANDD slide of the master: this period's points and period-on-period changes, then its grouping rules
    (RESTATED_BRANDD, BRANDD_REGROUPED)."""
    import period_sections as sections
    update_product_charts(slide, rows, None, palette, brandd)
    regrouped = next((g for g in RESTATED_BRANDD if g.lower() in title.lower()), None)
    if regrouped:   # every period on today's grouping, with its callouts (period_sections' drawn BRANDD slides)
        sections._brandd_from_series(sys.modules[__name__], slide, regrouped)
    changed = next((g for g in BRANDD_REGROUPED if g.lower() in title.lower()), None)
    if changed:
        start, note = BRANDD_REGROUPED[changed]
        if (config.YEAR, PERIOD) == start:
            like_for_like_callouts(slide, brandd, changed, palette)
        if (config.YEAR, PERIOD) >= start:
            regroup_note(slide, note)


def pos_activations(slide) -> None:
    """Last period's stat boxes plus the Energy activations since its cut-off (pos_activations.json). A box the slide doesn't
    have yet (WOW, from P11) is added above TOTAL, starting from 0, with the boxes spaced evenly down the panel."""
    added = json.loads((HERE / "pos_activations.json").read_text(encoding="utf-8"))

    def stat_boxes() -> dict:
        found = {}
        for shape in (s for s in slide.shapes if s.has_text_frame):
            lines = [p for p in shape.text_frame.paragraphs if p.text.strip()]
            if len(lines) == 2 and re.fullmatch(r"[\d,]+", lines[0].text.strip()):
                found[lines[1].text.strip().upper()] = (shape, lines[0], lines[1])
        return found

    boxes = stat_boxes()
    missing = [c for c in POS_CATEGORIES if c not in boxes]
    if missing:
        template, total = boxes["STACKER"][0], boxes["TOTAL"][0]
        for name in missing:
            element = copy.deepcopy(template._element)
            element.find(f"{u.qn('p:nvSpPr')}/{u.qn('p:cNvPr')}").set("id", str(slide.shapes._next_shape_id))
            total._element.addprevious(element)
            new = next(s for s in slide.shapes if s._element is element)
            number, label = [p for p in new.text_frame.paragraphs if p.text.strip()]
            u.set_paragraph(number, "0")
            u.set_paragraph(label, name)
            new.name = f"Stat Box {name.title()}"
            log.append(f"  POS: added a {name} box above TOTAL (starts at 0)")
        boxes = stat_boxes()
        order = [boxes[c][0] for c in POS_CATEGORIES] + [boxes["TOTAL"][0]]
        first, last = order[0].top, order[-1].top + order[-1].height
        step = (last - first) // len(order)
        height = min(order[0].height, step - 45720)   # 0.05" between boxes
        for i, shape in enumerate(order):
            shape.top, shape.height = first + i * step, height
    if set(boxes) != {*POS_CATEGORIES, "TOTAL"}:
        raise ValueError(f"POS Activations boxes changed: {sorted(boxes)}")
    totals = {}
    for name in POS_CATEGORIES:
        published = int(boxes[name][1].text.replace(",", ""))
        totals[name] = published + added["added"].get(name, 0)
        u.set_paragraph(boxes[name][1], f"{totals[name]:,}")
        log.append(f"  POS {name}: {PREV_LABEL} {published} + {added['added'].get(name, 0)} since (legacy {added['legacy'].get(name, 0)}, "
                   f"Field System {added['field_system'].get(name, 0)}, of which Halloween {added['field_system_halloween'].get(name, 0)}) = {totals[name]}")
    published_total = int(boxes["TOTAL"][1].text.replace(",", ""))
    u.set_paragraph(boxes["TOTAL"][1], f"{sum(totals.values()):,}")
    log.append(f"  POS TOTAL: {PREV_LABEL} {published_total} + {sum(added['added'].get(c, 0) for c in POS_CATEGORIES)} since = {sum(totals.values())}")


# --- Impulse ------------------------------------------------------------------------------------------------------------

def period_headlines(slide, headlines: dict[str, dict[str, tuple[float, float]]]) -> None:
    """Slide 3 (hidden in the P9 and P10 decks), the summary of the fascia headline slides, from their figures as shown
    (this period, last period): the fascia with the highest Core Range T1 and its tiers; Tier 3's change by fascia; the
    biggest NPD rise; Space's change by fascia. P10 had left it as P9's. Skipped, with a warning, if the slides change."""
    if not any(t.startswith("Period Headlines") for t in texts(slide)) or set(headlines) != set(FASCIAS):
        log.append(f"  ! Period Headlines (slide 3) not updated: the slide or the fascia slides changed ({sorted(headlines)})")
        return
    names = list(FASCIAS)
    change = {f: {k: shown_change(now, before) for k, (now, before) in headlines[f].items()} for f in names}
    palette = HEADLINES_PALETTE
    u.set_lines(u.shape_by_id(slide, 101), ["Period Headlines", f"Period {PERIOD} vs Period {PREV}"])
    leader = max(names, key=lambda f: tuple(u.r1(headlines[f][t][0]) for t in RESTATED_HEADLINES))
    u.set_lines(u.shape_by_id(slide, 103), [f"{leader} Leads Core Range"])
    u.set_lines(u.shape_by_id(slide, 105), [pct(headlines[leader][t][0]) for t in RESTATED_HEADLINES])
    tier3 = [change[f]["Core Range T3"] for f in names]
    u.set_lines(u.shape_by_id(slide, 107), ["Tier 3 Up in Every Fascia" if min(tier3) > 0 else
                                            "Tier 3 Down in Every Fascia" if max(tier3) < 0 else "Tier 3 Mixed by Fascia"])
    u.set_lines(u.shape_by_id(slide, 108), names)
    u.set_lines(u.shape_by_id(slide, 109), [f"{u.arrow(d)} {signed(d)}" for d in tier3], [colour(palette, d) for d in tier3])
    fascia, measure = max(((f, m) for f in names for m in NPD_NAMES), key=lambda fm: change[fm[0]][fm[1]])
    npd = change[fascia][measure]
    u.set_lines(u.shape_by_id(slide, 112), [f"Strongest in {fascia}", NPD_NAMES[measure], f"{u.arrow(npd)} {signed(npd)}"],
                [None, None, colour(palette, npd)])
    space = [change[f]["Cooler Space (SoS)"] for f in names]
    mean = sum(space) / len(space)
    u.set_lines(u.shape_by_id(slide, 114), ["Share of Shelf " + ("edges up" if mean > 0 else "edges down" if mean < 0 else "holds")])
    for shape_id, name, d in zip((115, 116, 117), names, space):
        runs = u.shape_by_id(slide, shape_id).text_frame.paragraphs[0].runs
        runs[0].text = f"{name}   "
        runs[-1].text = f"{u.arrow(d)} {signed(d)}"
        runs[-1].font.color.rgb = RGBColor.from_string(colour(palette, d))
    u.set_lines(u.shape_by_id(slide, 118), [
        "NPD set used: Branda Zero Mandarin 500ML, Brandb Pineapple & Passion Fruit 500ML, and 4 BrandX can SKUs. "
        f"P{PREV} comparatives recomputed on today's rules (cumulative tiers; RetailerD with Bannero), so the tiers differ from "
        f"the published P{PREV} deck."])
    log.append(f"  Period Headlines: {leader} leads ({', '.join(pct(headlines[leader][t][0]) for t in RESTATED_HEADLINES)}) | "
               f"Tier 3 " + ", ".join(f"{f} {d:+.1f}" for f, d in zip(names, tier3)) + f" | NPD {fascia} {measure} {npd:+.1f} | "
               f"Space " + ", ".join(f"{f} {s:+.1f}" for f, s in zip(names, space)))


def impulse() -> Path:
    rows = dashboard_values("Convenience")
    brandd = json.loads((HERE / "brandd_series.json").read_text(encoding="utf-8"))
    prs = Presentation(PERIODS / f"Period {PREV}" / f"Client-Impulse-P{PREV}.pptx")
    slides = list(prs.slides)
    palette = IMPULSE_PALETTE
    u.set_lines(u.shape_by_id(slides[0], 8), [COVER_DATES])
    u.set_lines(u.shape_by_id(slides[0], 2), [f"Convenience Period Scorecard – P{PERIOD}"])

    # Periodic Summary
    s2 = slides[1]
    tiers = {r.tier: r.pct for r in rows[rows.chart_group.eq("distribution_tier_trend") & rows.period.eq(f"P{PERIOD} 2026")].itertuples()}
    space = 100 * scalar(treat("'dim_Channel'[Channel]", ["IMPULSE"]), "[% Share of Space]", share_port())
    cases = scalar(treat("'dim_Channel'[Channel]", ["IMPULSE"]), "[# Cases Ordered]")
    visited, plan = coverage_counts("Convenience")["TOTAL"]
    coverage = 100 * visited / plan
    prev_cov = previous_coverage("Convenience", float(re.sub(r"[^0-9.]", "", u.shape_by_id(s2, 2).text_frame.paragraphs[0].text)))
    prev_space = float(re.sub(r"[^0-9.]", "", u.shape_by_id(s2, 3).text_frame.text))
    prev_cases = float(re.sub(r"[^0-9.]", "", u.shape_by_id(s2, 6).text_frame.text))
    published_tiers = {f"Tier {i}": float(re.search(rf"Tier {i}: ([\d.]+)%", u.shape_by_id(s2, 20).text_frame.text).group(1)) for i in (1, 2, 3)}
    # Last period's tiers on today's rules, not as published.
    prev_tiers = {t: tier_value(rows, t, None, f"P{PREV} {config.YEAR}") for t in published_tiers}
    u.set_lines(u.shape_by_id(s2, 2), [pct(coverage), f"{visited:,} / {plan:,} stores"])
    u.set_lines(u.shape_by_id(s2, 3), [pct(space)])
    u.set_lines(u.shape_by_id(s2, 6), [f"{cases:,.0f}"])
    u.set_lines(u.shape_by_id(s2, 20), [f"{t}: {u.r1(tiers[t]):.1f}%" for t in ("Tier 1", "Tier 2", "Tier 3")])
    for sid, cur, prev in ((301, coverage, prev_cov), (302, space, prev_space)):
        d = shown_change(cur, prev)
        paragraph = u.shape_by_id(s2, sid).text_frame.paragraphs[0]
        u.retoken(paragraph, [u.arrow(d), signed(d), f"{prev:.1f}%"], colour(palette, d))
    d = cases - prev_cases
    u.retoken(u.shape_by_id(s2, 304).text_frame.paragraphs[0], [u.arrow(d), f"{d:+,.0f}", f"{prev_cases:,.0f}"], colour(palette, d))
    for paragraph, tier in zip([p for p in u.shape_by_id(s2, 303).text_frame.paragraphs if p.text.strip()], ("Tier 1", "Tier 2", "Tier 3")):
        d = shown_change(tiers[tier], prev_tiers[tier])
        u.retoken(paragraph, [tier[-1], u.arrow(d), signed(d), f"{u.r1(prev_tiers[tier]):.1f}%"], colour(palette, d))
    calls = call_outcomes("IMPULSE")
    share = lambda n: 100 * n / calls["total"]  # noqa: E731
    u.set_lines(u.shape_by_id(s2, 306), ["Call Completion", pct(share(calls["completed"])),
                                         f"{calls['completed']:,} of {calls['total']:,} visits"])
    u.set_lines(u.shape_by_id(s2, 307), [f"Reasons visits weren't completed ({pct(share(calls['reason'] + calls['no_reason']))})"])
    u.set_lines(u.shape_by_id(s2, 308), [f"{line} {pct(share(n))}" for line, n in calls["reasons"][:3]])
    u.set_lines(u.shape_by_id(s2, 309), [f"Total absence impact {pct(share(calls['reason']))}  ·  "
                                         f"no reason given {pct(share(calls['no_reason']))}"])
    log.append(f"  Summary: coverage {pct(coverage)} ({PREV_LABEL} {prev_cov}) | space {pct(space)} ({PREV_LABEL} {prev_space}) | cases "
               f"{cases:,.0f} ({PREV_LABEL} {prev_cases:,.0f}) | tiers " + ", ".join(
                   f"{t} {u.r1(v)} ({PREV_LABEL} on today's rules {u.r1(prev_tiers[t])}, published {published_tiers[t]})" for t, v in tiers.items()))

    # RetailerD / RetailerB / RetailerC headlines (slides 4-6)
    def fascia_figures(name: str, period: int) -> dict[str, float]:
        visit_col, badges, store_col, stores = FASCIAS[name]
        scope = ", ".join((treat(visit_col, badges), IMPULSE_VISITS, LATEST_AS_OF))
        tier_filter = lambda members: treat("'dim_Products'[Tier]", members)  # noqa: E731
        tier = {t: 100 * scalar(f"{scope}, {DRINK_NOW}, {tier_filter(members)}", "[% Availability]", period=period)
                for t, members in ds.TIER_GROUPS.items()}
        product = query("'dim_Products'[Products]", scope, "[% Availability]", period=period)
        by_product = {u.key(p): v for p, v in zip(product["Products"], product["V"])}
        return {"Core Range T1": tier["Tier 1"],
                "Core Range T2": tier["Tier 2"],
                "Core Range T3": tier["Tier 3"],
                "Cooler Space (SoS)": 100 * scalar(", ".join((treat(store_col, stores), IMPULSE_CHANNEL)), "[% Share of Space]",
                                                   share_port(), period=period),
                "Mandarin": by_product[u.key("BRANDA ZERO MANDRIN 500ML")],
                "Brandb P&PF": by_product[u.key("BRANDB PINEAPPLE & PASSION FRUIT 500ML")],
                "BrandX 4-can avg": sum(by_product[u.key(c)] for c in BRAND_X_CANS) / len(BRAND_X_CANS)}

    headlines: dict[str, dict[str, tuple[float, float]]] = {}
    for slide in slides[3:6]:
        name = next((f for f in FASCIAS if any(t.startswith(f"{f} Headlines") for t in texts(slide))), None)
        if name is None:
            continue
        figures = fascia_figures(name, PERIOD)
        # Last period on today's rules: every figure where the fascia itself changed (RetailerD,
        # Bannero in since 12 November 2026), else its tiers; the other figures as published.
        recomputed = fascia_figures(name, PREV)
        restate = set(figures) if name in RECOMPUTE_PREVIOUS else set(RESTATED_HEADLINES)
        shown, restated = {}, []
        shapes = sorted((s for s in slide.shapes if s.has_text_frame), key=lambda s: s.shape_id)
        for i, shape in enumerate(shapes):
            label = shape.text_frame.text.strip()
            if label in figures and i + 2 < len(shapes):
                value_box, change_box = shapes[i + 1], shapes[i + 2]
                published = float(re.sub(r"[^0-9.]", "", value_box.text_frame.text))
                previous = u.r1(recomputed[label]) if label in restate else published
                d = shown_change(figures[label], previous)
                u.set_lines(value_box, [pct(figures[label])])
                u.set_lines(change_box, [f"{u.arrow(d)} {signed(d)} (prev {previous:.1f}%)"], [colour(palette, d)])
                shown[label] = (figures[label], previous)
                if label in restate:
                    restated.append(f"{label} {previous} (published {published})")
        headlines[name] = shown
        title = next(s for s in slide.shapes if s.has_text_frame and "Headlines" in s.text_frame.text)
        u.set_lines(title, [f"{name} Headlines", f"P{PERIOD} vs P{PREV}"])
        log.append(f"  {name}: " + ", ".join(f"{k} {u.r1(v)}" for k, v in figures.items()))
        log.append(f"  {name} {PREV_LABEL} on today's rules: " + ", ".join(restated))
    period_headlines(slides[2], headlines)

    # By Region Summary (slide 7): period Space by region
    s7 = slides[6]
    regions = query("'dim_Stores'[REGION]", treat("'dim_Channel'[Channel]", ["IMPULSE"]), "[% Share of Space]", share_port())
    region_space = {r.title(): v for r, v in zip(regions[regions.columns[0]], regions["V"])}
    moves = {}
    for box_id, region in ((600, "West"), (601, "South"), (602, "Dublin"), (603, "Midlands")):
        box = u.shape_by_id(s7, box_id)
        _, space_line, change_line = [p for p in box.text_frame.paragraphs if p.text.strip()][:3]
        previous = float(re.sub(r"[^0-9.]", "", space_line.text))
        d = shown_change(region_space[region], previous)
        moves[region] = d
        u.retoken(space_line, [pct(region_space[region])])
        if not u.retoken(change_line, [u.arrow(d), signed(d)], colour(palette, d)):
            u.set_paragraph(change_line, f"{u.arrow(d)} {d:+.1f}%", colour(palette, d))
    mover = max(moves, key=lambda r: abs(moves[r]))
    u.set_lines(u.shape_by_id(s7, 999), [f"Biggest mover this period: {mover} {u.arrow(moves[mover])} {moves[mover]:+.1f}% vs last Period"])
    log.append("  Regions (Space): " + ", ".join(f"{r} {u.r1(v)} ({moves[r]:+.1f})" for r, v in region_space.items()))

    # Space Trend (slide 8): this year's bar for P10
    chart = next(s for s in slides[7].shapes if s.has_chart).chart
    set_point(chart, lambda n: "2026" in n, f"P{PERIOD}", round(u.r1(space) / 100, 3))
    log.append(f"  Space trend: P{PERIOD} 2026 bar {u.r1(space)}%")

    # Product trend slides and BRANDD by fascia; a chart never given its P9 point gets the value the published table implies.
    # The master keeps P10's total layout: P11's first build, in badge sections, can't be
    # rolled forward.
    import period_sections as sections
    if sections.is_sectioned(prs):
        raise SystemExit(f"Client-Impulse-P{PREV}.pptx is in badge sections; the master rolls forward from a deck in the "
                         "total layout")
    table = next(s for s in slides[8].shapes if s.has_table).table
    published = {list(r.cells)[0].text.strip().upper(): float(re.sub(r"[^0-9.]", "", list(r.cells)[1].text) or "nan")
                 for r in list(table.rows)[1:]}
    fills = implied_fills(prs, published)
    for slide in slides:
        title, brand = slide_brand(slide)
        if brand == "BRANDD":
            update_brandd_fascia(slide, title, rows, brandd, palette)
        elif brand:
            update_product_charts(slide, rows, None, palette, fills=fills)

    # Distribution By Period (slide 9)
    s9 = slides[8]
    table = next(s for s in s9.shapes if s.has_table).table
    header = list(table.rows)[0].cells
    for cell, text in zip(header, ("Category", f"P{PERIOD}", "SPLY", "% Diff YoY", f"P{PREV} Prev Period", "% Diff PoP")):
        set_cell(cell, text)
    points = chart_points(prs, lambda n: None)
    moves = update_table(table, points, None, palette, percent=False)
    brandd_rows(table, brandd, palette)
    best, worst = max(moves, key=lambda m: m[2]), min(moves, key=lambda m: m[2])
    callout = u.shape_by_id(s9, 300).text_frame.paragraphs[0]
    runs = callout.runs
    if len(runs) >= 5:
        runs[0].text = f"▲ {best[0]} climbs to {u.r1(best[1]):.1f}% ({best[2]:+.1f}"
        runs[2].text = f"▼ {worst[0]} down at "
        runs[3].text = f"{u.r1(worst[1]):.1f}% ({worst[2]:+.1f}"
    log.append(f"  Movers: up {best[0]} {best[2]:+.1f}, down {worst[0]} {worst[2]:+.1f}")

    # POS Activations
    pos_activations(next(s for s in slides if any(sh.has_text_frame and sh.text_frame.text.strip() == "POS Activations"
                                                   for sh in s.shapes)))

    target = OUT_ROOT / f"Period {PERIOD}" / f"Client-Impulse-P{PERIOD}.pptx"
    target.parent.mkdir(parents=True, exist_ok=True)
    prs.save(target)
    return target


def groups() -> list[Path]:
    """The WHS and RetailerD decks from this period's master (period_sections)."""
    import period_sections as sections
    master = OUT_ROOT / f"Period {PERIOD}" / f"Client-Impulse-P{PERIOD}.pptx"
    if not master.exists():
        raise SystemExit(f"{master} isn't built yet: run impulse first")
    return sections.build(sys.modules[__name__], master, PERIODS / f"Period {PREV}" / f"Client-Grocery-P{PREV}.pptx")


# --- Grocery ------------------------------------------------------------------------------------------------------------

def grocery_calls(box) -> None:
    """P9's box, line for line: visits; missed calls; the reasons (top three, the rest, none given); completion + absence.
    The reason lines between "missed calls" and the closing completion line are rebuilt each period: last period's box
    already holds its own (P11 from P10 had kept P10's lines under its own, 9 November 2026)."""
    calls = call_outcomes("GROCERY")
    paragraph = box.text_frame.paragraphs[0]
    runs = paragraph.runs
    texts_now = [r.text for r in runs]
    closing = max((i for i, t in enumerate(texts_now) if t == "Call completion"), default=None)
    if not (texts_now[0].startswith("Call completion:") and "missed calls" in texts_now[2] and texts_now[-1].strip().startswith(":")
            and closing is not None and closing > 3 and runs[3]._r.getnext() is not None and runs[3]._r.getnext().tag.endswith("}br")):
        raise ValueError(f"Grocery call completion box changed: {texts_now}")
    top = [f"{line} {n}" for line, n in calls["reasons"][:3]]
    other = calls["reason"] - sum(n for _, n in calls["reasons"][:3])
    reason_lines = (["  ·  ".join(top[:2])] if top else []) + top[2:3] + [
        "  ·  ".join(([f"Other reasons {other}"] if other else []) + [f"No reason given {calls['no_reason']}"])]
    runs[0].text = f"Call completion: ({calls['total']:,} visits)"
    runs[2].text = f"   {calls['reason'] + calls['no_reason']:,} missed calls "
    template, line_break = copy.deepcopy(runs[3]._r), copy.deepcopy(runs[3]._r.getnext())
    # drop everything from the first reason line up to the break before the closing line (" " + "Call completion" ...)
    first, end = runs[3]._r, runs[closing - 1]._r.getprevious()
    node = first
    while node is not None and node is not end:
        following = node.getnext()
        paragraph._p.remove(node)
        node = following
    anchor = end.getprevious()   # the break after "missed calls"
    for i, text in enumerate(reason_lines):
        run = copy.deepcopy(template)
        run.find(u.qn("a:t")).text = text
        anchor.addnext(run)
        anchor = run
        if i < len(reason_lines) - 1:
            br = copy.deepcopy(line_break)
            anchor.addnext(br)
            anchor = br
    runs = paragraph.runs
    runs[-1].text = f" : {100 * (calls['completed'] + calls['reason']) / calls['total']:.2f}%"


def grocery() -> Path:
    rows = dashboard_values("Grocery")
    history = trend_history("Grocery")   # ranging changes every Grocery product figure: the trends are restated
    prs = Presentation(PERIODS / f"Period {PREV}" / f"Client-Grocery-P{PREV}.pptx")
    slides = list(prs.slides)
    palette = GROCERY_PALETTE
    u.set_lines(u.shape_by_id(slides[0], 8), [COVER_DATES])
    u.set_lines(u.shape_by_id(slides[0], 2), [f"Grocery Period Scorecard – P{PERIOD} 2026"])

    fascia_by_slide, current = {}, None
    for n, slide in enumerate(slides, 1):
        joined = " ".join(texts(slide))
        if re.search(r"\bRetailerA\b", joined) and (len(texts(slide)) <= 2 or "– RetailerA" in joined):
            current = "RETAILER_A"
        if re.search(r"\bRetailerE\b", joined) and (len(texts(slide)) <= 2 or "– RetailerE" in joined):
            current = "RETAILER_E"
        fascia_by_slide[n] = current

    tiers = {(r.fascia, r.tier): r.pct for r in rows[rows.chart_group.eq("distribution_tier_trend") & rows.period.eq(f"P{PERIOD} 2026")].itertuples()}
    space = {b: 100 * scalar(", ".join((treat("'dim_Stores'[Badge]", [b]), GROCERY_CHANNEL)), "[% Share of Space]", share_port())
             for b in ("RETAILER_A", "RETAILER_E")}
    space["TOTAL"] = 100 * scalar(treat("'dim_Channel'[Channel]", ["GROCERY"]), "[% Share of Space]", share_port())
    counts = coverage_counts("Grocery")
    cov = {k: 100 * a / b for k, (a, b) in counts.items()}

    # Periodic Summary (slide 2)
    s2 = slides[1]
    prev_cov = previous_coverage("Grocery", float(u.shape_by_id(s2, 6).text_frame.paragraphs[0].text.strip().rstrip("%")))
    prev_space = float(u.shape_by_id(s2, 7).text_frame.text.strip().rstrip("%"))
    published_t1 = {f: float(re.search(r"Tier 1: ([\d.]+)%", u.shape_by_id(s2, sid).text_frame.text).group(1)) for f, sid in (("RETAILER_A", 13), ("RETAILER_E", 14))}
    # Last period's Tier 1 on today's rules, not as published.
    prev_t1 = {f: tier_value(rows, "Tier 1", f, f"P{PREV} {config.YEAR}") for f in published_t1}
    log.append(f"  Restated {PREV_LABEL} Tier 1 (today's rules): " + ", ".join(f"{f.title()} {u.r1(v)} (published {published_t1[f]})" for f, v in prev_t1.items()))
    a, b = counts["TOTAL"]
    u.set_lines(u.shape_by_id(s2, 6), [f"{cov['TOTAL']:.2f}%", f"{a}/{b}"])
    u.set_lines(u.shape_by_id(s2, 5), ["RetailerE:", f"{cov['RETAILER_E']:.2f}%"])
    u.set_lines(u.shape_by_id(s2, 9), ["RetailerA:", f"{cov['RETAILER_A']:.2f}%"])
    u.set_lines(u.shape_by_id(s2, 7), [pct(space["TOTAL"])])
    u.set_lines(u.shape_by_id(s2, 10), ["RetailerE:", pct(space["RETAILER_E"])])
    u.set_lines(u.shape_by_id(s2, 12), ["RetailerA:", pct(space["RETAILER_A"])])
    # The total Distribution box: the period's figure from the dashboard, as the RetailerA and RetailerE boxes (Tier 1, both
    # fascias pooled).
    total = 100 * scalar(", ".join((treat("'dim_Visits'[Channel]", ["GROCERY"]), LATEST_AS_OF, DRINK_NOW,
                                    treat("'dim_Products'[Tier]", ["Tier 1"]))), "[% Availability]")
    published_total = u.shape_by_id(s2, 8).text_frame.text.strip()
    u.set_lines(u.shape_by_id(s2, 8), [pct(total)])
    log.append(f"  Distribution (total, Tier 1, RetailerA and RetailerE): {pct(total)} (P{PREV} deck showed {published_total})")
    for f, sid in (("RETAILER_E", 14), ("RETAILER_A", 13)):
        u.set_lines(u.shape_by_id(s2, sid), [f"{f.title()}:", f"Tier 1: {pct(tiers[(f, 'Tier 1')])}", f"Tier 2: {pct(tiers[(f, 'Tier 2')])}"])
    d = shown_change(cov["TOTAL"], prev_cov)
    u.set_lines(u.shape_by_id(s2, 301), [f"{u.arrow(d)} {signed(d, "")} vs P{PREV}  (prev {prev_cov:.1f}%)"], [colour(palette, d)])
    d = shown_change(space["TOTAL"], prev_space)
    u.set_lines(u.shape_by_id(s2, 302), [f"{u.arrow(d)} {signed(d, "")} vs P{PREV}  (prev {prev_space:.1f}%)"], [colour(palette, d)])
    dd, dt = (shown_change(tiers[(f, "Tier 1")], prev_t1[f]) for f in ("RETAILER_A", "RETAILER_E"))
    u.set_lines(u.shape_by_id(s2, 303), [f"Tier 1: {signed(dd, "")} RetailerA / {signed(dt, "")} RetailerE vs P{PREV}"])
    grocery_calls(u.shape_by_id(s2, 304))
    for run in next(s for s in s2.shapes if s.has_text_frame and "Periodic" in s.text_frame.text).text_frame.paragraphs[0].runs:
        run.text = run.text.replace(f"P{PREV} 2026", f"P{PERIOD} 2026")
    log.append(f"  Summary: coverage {cov['TOTAL']:.2f}% (RetailerA {cov['RETAILER_A']:.2f}, RetailerE {cov['RETAILER_E']:.2f}) | space "
               + ", ".join(f"{k} {u.r1(v)}" for k, v in space.items()) + " | Tier 1 " + ", ".join(f"{f} {u.r1(tiers[(f, 'Tier 1')])}" for f in ("RETAILER_A", "RETAILER_E")))

    # Distribution & Space Trends (slide 3): this period's bars (Distribution = Tier 1, as the summary's headline); the
    # Distribution bars of both years restated on today's rules (2 November 2026), Space's as published
    s3 = slides[2]
    width, height = prs.slide_width, prs.slide_height
    for shape in (s for s in s3.shapes if s.has_chart):
        kind = "dist" if shape.top + shape.height / 2 < height / 2 else "space"   # Distribution above, Space below
        fascia = "RETAILER_A" if shape.left + shape.width / 2 < width / 2 else "RETAILER_E"  # RetailerA left, RetailerE right
        figure = tiers[(fascia, "Tier 1")] if kind == "dist" else space[fascia]
        if kind == "dist":
            restated, kept = [], []
            for year in (config.YEAR - 1, config.YEAR):
                for category in (str(c) for c in shape.chart.plots[0].categories):
                    number = int(re.sub(r"\D", "", category))
                    if year == config.YEAR and number >= PERIOD:
                        continue
                    value = tier_value(history, "Tier 1", fascia, f"P{number} {year}")
                    if value is None:
                        kept.append(f"P{number} {year}")
                        continue
                    set_point(shape.chart, lambda n, y=str(year): n == y, category, round(u.r1(value) / 100, 3), quiet=True)
                    restated.append(f"P{number} {year % 100} {u.r1(value)}")
            log.append(f"  bars dist {fascia} restated: {', '.join(restated)}" + (f" | ! no dashboard figure, kept: {', '.join(kept)}" if kept else ""))
        set_point(shape.chart, lambda n: n == str(config.YEAR), f"P{PERIOD}", round(u.r1(figure) / 100, 3))
        log.append(f"  bars {kind} {fascia} P{PERIOD} {u.r1(figure)}%")

    # Product trend slides by fascia; BRANDD from the Off Licence dashboard, like Impulse
    brandd = json.loads((HERE / "brandd_series.json").read_text(encoding="utf-8"))
    for n, slide in enumerate(slides, 1):
        if any(re.match(r"P\d+ \d\d", str(c)) for s in slide.shapes if s.has_chart for c in list(s.chart.plots[0].categories)[-1:]):
            update_product_charts(slide, rows, fascia_by_slide[n], palette, brandd if slide_brand(slide)[1] == "BRANDD" else None,
                                  history=history)

    # Distribution By Period tables (RetailerA, RetailerE); last period from the restated charts
    points = chart_points(prs, lambda n: fascia_by_slide[n])
    for n, slide in enumerate(slides, 1):
        for shape in slide.shapes:
            if shape.has_table:
                table = shape.table
                set_cell(list(table.rows)[0].cells[1], f"Period {PERIOD}")
                update_table(table, points, fascia_by_slide[n], palette, percent=True, restated=True)

    target = OUT_ROOT / f"Period {PERIOD}" / f"Client-Grocery-P{PERIOD}.pptx"
    target.parent.mkdir(parents=True, exist_ok=True)
    prs.save(target)
    return target


if __name__ == "__main__":
    which = [arg.lower() for arg in sys.argv[1:]] or ["impulse", "grocery", "groups"]
    for name in which:
        log.append(f"== {name}")
        if name == "groups":
            log.append("  saved " + ", ".join(str(path) for path in groups()))
        else:
            log.append(f"  saved {impulse() if name == 'impulse' else grocery()}")
    print("\n".join(log))
