"""Roll last week's native scorecard PowerPoints forward one week (charts, callouts, summary text), without the app.

Agreed 12 October 2026 (until the app's process is right): the weekly decks are the editable PowerPoints, updated in
place, the way they have always been built: earlier weeks stay exactly as sent, last week is restated (on the same
stores as this week where the rules give a same-store figure, as the W40 deck restated W39) and this week is added.
Figures:
  * Distribution (tiers, SKUs, brands, regions, RetailerA / RetailerE): the product owner's dashboard, exactly (dashboard_source.py,
    agreed 12 October 2026), with last week as the dashboard has it. Since 27 October 2026 tiers are cumulative (Tier 2 =
    Tier 1 + 2 products, Tier 3 = all three) and Grocery counts a product only where the store ranges it; the first deck on
    these rules restates the affected charts' earlier weeks too (RESTATE_GROUPS);
  * Space, Cases: the scorecard rules' tidy frames already computed for the week
    (files/audit/frames/<channel>-W<nn>2026.pkl);
  * Coverage: the dashboard's Coverage page (dashboard_source.coverage), this week and last week as the dashboard has them
    (after the dashboard audit; until W45 the app's frames, above);
  * BRANDD WHS / RetailerD: the Off Licence dashboard's figures by group (decks/brandd_series.json, from fetch_brandd.py), at one
    decimal with every week as the dashboard has it; `brandd <deck> <out>` re-applies just these to a deck already built;
  * Secondary coolers and Energy Halloween activations (BrandX until W40): last week's slide + this week's new coolers
    agreed on visits / installs (decks/placements_weekly.json, from fetch_placements.py), with eight chosen FSDU photos;
    the coolers' total is a year-to-date count of new coolers, and a note on the slide says so (COOLERS_NOTE);
    `placements <deck> <out>` re-applies the activations and photos to a deck already built;
  * Eposfeed: weekly order quantities, 2026 against 2025, from the Order Quantity Report dataset (decks/fetch_eposfeed.py);
  * Year on year on the product charts: available (SHOW_YOY) but switched off; the product owner didn't want it (12 Oct 2026).
The week (the dashboard's reporting week, or SCORECARD_WEEK), the activation campaign, the Space note and any
restatement come from scorecard_config.py and scorecard_settings.toml (30 October 2026); nothing is typed in here.

Usage: py -3 weekly_deck_update.py   (writes Weeklies/W<nn>/Client_{Impulse,Grocery}_Scorecard_W<nn>.pptx; DECKS_OUT
       writes them elsewhere). The whole weekly routine is build_scorecards.py.
"""
from __future__ import annotations

import copy
import json
import os
import re
import sys
import uuid
from datetime import datetime
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

import pandas as pd
from lxml import etree
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_MARKER_STYLE
from pptx.enum.dml import MSO_LINE
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn
from pptx.text.text import _Run
from pptx.util import Pt

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import scorecard_config as config  # noqa: E402

FRAMES = config.FRAMES
WEEKLIES = config.WEEKLIES
# Where the new decks are written (last week's are always read from WEEKLIES): set DECKS_OUT to build into a scratch folder.
OUT_ROOT = Path(os.environ.get("DECKS_OUT", WEEKLIES))
WEEK = config.week()
PREV = WEEK - 1
WC_DATE = config.wc_date(WEEK)
GREEN, RED, WHITE = "00C878", "FF0033", "FFFFFF"
SUMMARY_GREEN, SUMMARY_RED = "00C864", "E3051F"
REGION_GREEN, REGION_RED = "00C864", "F73648"
# Each deck's own wk-on-wk colours (up, down, flat), as on the decks sent for W40.
IMPULSE_PALETTE = (GREEN, RED, WHITE)
GROCERY_PALETTE = ("36B37E", "DC3232", "BFC7CD")
INCH = 914400
CHART_NS = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
ARROWS = ("▲", "▼", "▬", "—")
TOKEN = re.compile(r"[▲▼▬]|(?<![A-Za-z\d.,])[+-]?\d[\d,]*(?:\.\d+)?%?")
FLAVOURS = ("LEMON", "GRAPEFRUIT", "PEACH")

# Placements (decks/placements_weekly.json, from fetch_placements.py). Activations: the campaign and its types in
# scorecard_settings.toml (Energy Christmas from W45, in three boxes; Energy Halloween from 13 Oct 2026, replacing BrandX),
# units installed by type; coolers: new Client coolers by type. Both are last week's slide + this week's new ones; the
# week a campaign replaces another, its total to date, with a box per type. Photos: eight install photos from
# activation_photos/W<nn>/ (fetch_placements.py --photos <nn>), listed in chosen.txt (pick_photos.py or by hand); without
# one the photos stay.
PLACEMENTS_FILE = HERE / "placements_weekly.json"
# The secondary-coolers slide ("ROI – Secondary By Type YTD", "Total: <n>") is a running total of new coolers since January,
# not the coolers in store: 776 from the W38 deck (new placements year to date, before Field System), then each week's new
# coolers agreed on visits ("Are you placing a new Client cooler?") from W40; the hand-made W39 deck added none. A note on
# the slide says so (after the dashboard audit, R045: its "Total: 790" was read as the
# coolers in store, which the dashboards count from the asset tracker).
COOLERS_NOTE_NAME = "Coolers Basis Note"
COOLERS_NOTE = "Year to date: new Client coolers placed to W38, then agreed on store visits from W40. Not the coolers in store."
ACTIVATION_CAMPAIGN, _ACTIVATION_CODES = config.activation_campaign()
ACTIVATION_TYPES = tuple(dict.fromkeys(_ACTIVATION_CODES.values()))   # stat boxes top to bottom (codes may share one), then Total
COLLAGE_SLOTS = 8
BRANDD_UNIVERSE_NOTE = "Data based on our {group} Universe of {n} based on off licence sell in Stores audited for BRANDD."
# BRANDD at one decimal on the slides' trends, wk-on-wk and the summary rows; 8pt labels so 27
# one-decimal labels don't run into each other. The universe box keeps its single sentence (no checks subtext, same day).
BRANDD_LABELS, BRANDD_LABEL_SIZE = '0.0"%"', "800"

# Year on year on the product charts (12 October 2026): built, then removed at the product owner's request the same day ("not a
# good story"). Kept switchable; when off, no last-year line, YoY text or key is added.
SHOW_YOY = False
YEAR = config.YEAR
LY_NAME = str(YEAR - 1)
LY_LINE, THIS_YEAR_LINE, LEGEND_TEXT = "A9B4C2", "52C4DA", "BFC7CD"
YOY_FILE = HERE / f"yoy_{YEAR - 1}.json"
YOY = json.loads(YOY_FILE.read_text(encoding="utf-8"))["series"] if SHOW_YOY and YOY_FILE.exists() else {}
CALLOUT_WIDTH = int(5.3 * INCH)
LEGEND_NAME = "YoY Legend"
LY_DIP_ALLOWANCE = 15.0  # points below this year's lowest beyond which a last-year dip may leave the chart

# Eposfeed slide: weekly order quantities from fetch_eposfeed.py (Eposfeed's own week labels, one behind the deck's).
EPOSFEED_FILE = HERE / "eposfeed_weekly.json"

# A note under the Space figures when this week's Space leaves out a capture confirmed invalid (the app's
# sql_source.INVALID_SHARE_CAPTURES; W43: 25,098 total facings keyed at Bannerl Clonroche, ). None: no note
# (and last week's note is removed). scorecard_config.space_note() writes it from the capture's date, or takes the settings'.
SPACE_NOTE: str | None = config.space_note(WEEK)
SPACE_NOTE_NAME = "Space Note"

# Distribution figures straight from the product owner's dashboard (agreed 12 October 2026; dashboard_source.py). Off: the app's
# scorecard frames, with last week restated on the same stores.
USE_DASHBOARD = True
import dashboard_source  # noqa: E402

# Definition change of 27 October 2026 (agreed with the product owner): tiers are cumulative (Tier 2 = Tier 1 + 2 products, Tier 3 =
# all three) and Grocery counts a product only where the store ranges it (the Grocery ranging file). The W43 decks (the first
# on the new rules) restated every week on these charts from the dashboard (the product owner chose "restate the whole trend", 27 Oct
# 2026), so no trend steps at the change. From W44 earlier weeks stay as sent again: no restatement. To restate after another
# definition change, list the chart groups per channel under [restate] in scorecard_settings.toml.
RESTATE_GROUPS: dict[str, tuple[str, ...]] = config.restate_groups()
RESTATE_FROM_WEEK = 15  # the first week on any restated chart (Impulse tiers W15-, Grocery W19-); only weeks on a chart are used


def dashboard_frame(frame: pd.DataFrame, channel: str) -> pd.DataFrame:
    """The app frame with the dashboard's Distribution figures for last week and this week, plus every earlier week the
    restated chart groups show (RESTATE_GROUPS)."""
    frame = dashboard_source.merge(frame, channel, [PREV, WEEK])
    groups = RESTATE_GROUPS.get(channel, ())
    if groups:
        history = dashboard_source.rows(channel, list(range(RESTATE_FROM_WEEK, PREV)), groups=groups)
        frame = pd.concat([frame, history], ignore_index=True)
    return frame

log: list[str] = []


def last_weeks(deck: str) -> Path:
    """Last week's deck as sent: the product owner's ' New' copy when there is one (W40 Grocery), else the plain file."""
    folder = WEEKLIES / f"W{PREV}"
    for name in (f"Client_{deck}_Scorecard_W{PREV} New.pptx", f"Client_{deck}_Scorecard_W{PREV}.pptx"):
        if (folder / name).exists():
            log.append(f"  {deck}: from {name}")
            return folder / name
    raise FileNotFoundError(f"No W{PREV} {deck} deck in {folder}")


def key(name: object) -> str:
    text = str(name or "").upper().replace("\ufffd", "\u20ac")
    for wrong, right in {"RASBERRY": "RASPBERRY", "MANDARIN": "MANDRIN"}.items():
        text = text.replace(wrong, right)
    text = re.sub(r"\b(\d+ML) \1\b", r"\1", text)
    return re.sub(r"[^A-Z0-9]", "", text)


def week_no(label: object) -> int:
    return int(str(label).split()[0][1:])


def r1(value: float) -> float:
    """One decimal, halves rounded up (away from zero), as Power BI shows them; Python's round() rounds halves to even."""
    return float(Decimal(repr(float(value))).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP)) + 0.0  # no "-0.0"


def change(current: float, previous: float) -> float:
    """Change on unrounded figures, then rounded, exactly as the dashboard's WoW label (ROUND(this - last, 3))."""
    return r1(current - previous)


def wow(current: float, previous: float, palette=IMPULSE_PALETTE, suffix: str = " wk-on-wk") -> tuple[str, str]:
    up, down, flat = palette
    delta = change(current, previous)
    if delta >= 0.1:
        return f"▲ +{delta:.1f}%{suffix}", up
    if delta <= -0.1:
        return f"▼ {delta:.1f}%{suffix}", down
    return f"0.0%{suffix}", flat


def arrow(delta: float) -> str:
    return "▲" if delta > 0 else "▼" if delta < 0 else "▬"


def retoken(paragraph, values: list[str], color: str | None = None) -> bool:
    """Swap a paragraph's arrows and numbers in order, keeping every run's own formatting and the deck's spacing.

    Returns False (nothing changed) when the paragraph doesn't hold exactly that many arrows and numbers."""
    runs = paragraph.runs
    if sum(len(TOKEN.findall(run.text)) for run in runs) != len(values):
        return False
    queue = iter(values)
    for run in runs:
        run.text = TOKEN.sub(lambda match: next(queue), run.text)
        if color:
            run.font.color.rgb = RGBColor.from_string(color)
    return True


def summary_wow(shape, delta: float, values: list[str], fallback: str) -> None:
    color = SUMMARY_GREEN if delta > 0 else SUMMARY_RED if delta < 0 else WHITE
    paragraph = next(p for p in shape.text_frame.paragraphs if p.text.strip())
    if not retoken(paragraph, values, color):
        set_lines(shape, [fallback], [color])


# --- text helpers (keep each paragraph's first-run formatting) --------------------------------------------------------

def set_paragraph(paragraph, text: str, color: str | None = None) -> None:
    runs = paragraph.runs
    if not runs:
        run = paragraph.add_run()
    else:
        run = runs[0]
        for extra in runs[1:]:
            extra._r.getparent().remove(extra._r)
    run.text = text
    if color:
        run.font.color.rgb = RGBColor.from_string(color)


def set_lines(shape, lines: list[str], colors: list[str | None] | None = None) -> None:
    frame = shape.text_frame
    paragraphs = [p for p in frame.paragraphs if p.text.strip()] or list(frame.paragraphs)
    while len(paragraphs) < len(lines):
        clone = copy.deepcopy(paragraphs[-1]._p)
        paragraphs[-1]._p.addnext(clone)
        paragraphs = [p for p in frame.paragraphs if p.text.strip()] or list(frame.paragraphs)
        if len(paragraphs) < len(lines) and clone not in [p._p for p in paragraphs]:
            paragraphs = list(frame.paragraphs)
    for index, paragraph in enumerate(paragraphs):
        if index < len(lines):
            set_paragraph(paragraph, lines[index], (colors or [None] * len(lines))[index])
        else:
            paragraph._p.getparent().remove(paragraph._p)


def shape_by_id(slide, shape_id: int):
    return next(shape for shape in slide.shapes if shape.shape_id == shape_id)


def place_note(slide, template, name: str, text: str | None, *, left: float, top: float, width: float, height: float,
               size_pt: float | None = None) -> None:
    """A small italic note (a copy of the template text box, e.g. the coverage footnote) named `name`, at the given position in
    inches; any earlier note of that name is removed first, and with no text none is added."""
    for old in [s for s in slide.shapes if s.name == name]:
        old._element.getparent().remove(old._element)
    if not text:
        return
    clone = copy.deepcopy(template._element)
    slide.shapes._spTree.append(clone)
    note = slide.shapes[-1]
    note._element.nvSpPr.cNvPr.set("id", str(max(s.shape_id for s in slide.shapes) + 1))
    note.name = name
    note.left, note.top, note.width, note.height = (int(v * INCH) for v in (left, top, width, height))
    set_lines(note, [text])
    if size_pt:
        for run in (r for p in note.text_frame.paragraphs for r in p.runs):
            run.font.size = Pt(size_pt)


def slide_title(slide) -> str:
    texts = [" ".join(s.text_frame.text.split()) for s in slide.shapes
             if s.has_text_frame and s.name.startswith(("Text Placeholder 1", "Title Placeholder", "Title"))]
    return next((t for t in texts if t), "")


# --- chart helpers ---------------------------------------------------------------------------------------------------

def replace_chart(chart, weeks: list[str], values: list[float | None], last_year: list[float | None] | None = None) -> None:
    # Every trend chart is an area series (the fill) plus a line series (stroke, markers, labels) with the same numbers,
    # some with the line on hidden secondary axes. Rewrite every series: dropping one deletes its formatting, and an
    # emptied plot leaves orphaned axes that PowerPoint refuses to open.
    names = [series.name or "" for plot in chart.plots for series in plot.series] or [""]
    unnamed = [ser.find(f"{CHART_NS}tx") is None for ser in chart._chartSpace.iter(f"{CHART_NS}ser")]
    if last_year is not None and LY_NAME not in names:
        names.append(LY_NAME)  # replace_data clones the line series for it, then style_last_year restyles the clone
        unnamed.append(False)
    data = CategoryChartData()
    data.categories = weeks
    for name in names:
        data.add_series(name, (last_year or [None] * len(weeks)) if name == LY_NAME else values)
    chart.replace_data(data)
    for ser, no_name in zip(chart._chartSpace.iter(f"{CHART_NS}ser"), unnamed):
        if no_name and ser.find(f"{CHART_NS}tx") is not None:
            ser.remove(ser.find(f"{CHART_NS}tx"))  # keep the chart exactly as built: these series never had a name
    style_last_year(chart)
    fit_value_axis(chart, [v for v in values if v is not None], [v for v in (last_year or []) if v is not None])


def style_last_year(chart) -> None:
    """Last year's series: a thin, faint dotted line with no markers, labels or glow, behind this year's."""
    for plot in chart.plots:
        for series in plot.series:
            if series.name != LY_NAME:
                continue
            line = series.format.line
            line.color.rgb = RGBColor.from_string(LY_LINE)
            line.width = Pt(1.5)
            line.dash_style = MSO_LINE.ROUND_DOT
            series.marker.style = XL_MARKER_STYLE.NONE
            series.smooth = False
            ser = series._element
            for effects in ser.findall(f"{qn('c:spPr')}/{qn('a:effectLst')}"):
                for child in list(effects):
                    effects.remove(child)
            labels = ser.find(qn("c:dLbls"))
            if labels is not None:
                for child in list(labels):
                    labels.remove(child)
                etree.SubElement(labels, qn("c:delete")).set("val", "1")


def fit_value_axis(chart, values: list[float], last_year: list[float] = ()) -> None:
    """Widen a fixed value-axis range (never narrow it) so every point of this year's line stays on the chart, and last
    year's too, except one-off dips far below this year's lowest point: those run off the bottom rather than flatten
    this year's line (e.g. RetailerE Energy Orange 380ml, 15.7% in W30 2025)."""
    if not values:
        return
    floor = min(values) - LY_DIP_ALLOWANCE
    shown = list(values) + [v for v in last_year if v >= floor]
    axis = chart.value_axis
    low, high = axis.minimum_scale, axis.maximum_scale
    dips = [v for v in last_year if v < floor]
    if (low is not None and min(shown) < low) or (low is None and dips):
        axis.minimum_scale = max(0.0, 5 * ((min(shown) - 2) // 5))
        log.append(f"    axis minimum {low} -> {axis.minimum_scale} (lowest point shown {min(shown)})")
    if dips:
        log.append(f"    {len(dips)} {LY_NAME} point(s) below the chart: {sorted(dips)[:3]}")
    if high is not None and max(shown) > high:
        axis.maximum_scale = min(100.0, 5 * -(-(max(shown) + 2) // 5))
        log.append(f"    axis maximum {high} -> {axis.maximum_scale} (highest point {max(shown)})")


def roll(chart, updates: dict[str, float]) -> tuple[list[str], list[float | None]]:
    """The chart's own (sent) series with last week restated and this week added; earlier weeks are left as sent."""
    plot = chart.plots[0]
    points = dict(zip((str(c) for c in plot.categories), plot.series[0].values))
    points.update(updates)
    weeks = sorted(points, key=week_no)
    return weeks, [points[w] for w in weeks]


def chart_layout(slide):
    """(chart shape, label shape, wow shape) for every chart, by position: label just above, WoW level with it."""
    texts = [s for s in slide.shapes if s.has_text_frame and s.name != LEGEND_NAME]
    labels = [s for s in texts if s.text_frame.text.strip() and "wk-on-wk" not in s.text_frame.text
              and not s.text_frame.text.strip().startswith(ARROWS)]
    wows = [s for s in texts if "wk-on-wk" in s.text_frame.text or s.name.startswith("WoW")]
    out = []
    for chart in (s for s in slide.shapes if s.has_chart):
        above = [s for s in labels if 0 <= chart.top - s.top <= int(0.75 * INCH) and s.left < chart.left + chart.width]
        label = min(above, key=lambda s: chart.top - s.top) if above else None
        anchor = label.top if label is not None else chart.top - int(0.4 * INCH)
        near = [s for s in wows if abs(s.top - anchor) <= int(0.35 * INCH)]
        out.append((chart, label, min(near, key=lambda s: abs(s.top - anchor)) if near else None))
    return out


# --- series from the tidy frames -------------------------------------------------------------------------------------

def series(frame: pd.DataFrame, group: str, column: str | None, value: str | None, fascia: str | None = None):
    rows = frame[frame["chart_group"].eq(group)]
    if fascia is not None:
        rows = rows[rows["fascia"].astype(str).str.upper().eq(fascia)]
    if column is not None:
        rows = rows[rows[column].map(key).eq(key(value))] if column == "sku" else rows[rows[column].astype(str).eq(value)]
    rows = rows[rows["period"].astype(str).str.match(r"^W\d+ 2026$")]
    by_week = {week_no(r.period): r for r in rows.itertuples()}
    if WEEK not in by_week:
        return None
    weeks = sorted(by_week)
    values = [100 * float(by_week[w].value) for w in weeks]   # unrounded: changes are taken before rounding
    current = by_week[WEEK]
    same_store = getattr(current, "lfl_prev_value", None)
    if PREV in by_week and same_store is not None and pd.notna(same_store):
        values[weeks.index(PREV)] = 100 * float(same_store)   # last week on the same stores (app frames' 7 Oct rule)
    return [f"W{w}" for w in weeks], values


def frame_updates(result) -> dict[str, float] | None:
    """Last week (restated: same stores where the rules give one) and this week, from a series() result."""
    if result is None:
        return None
    points = dict(zip(*result))
    return {w: points[w] for w in (f"W{PREV}", f"W{WEEK}") if w in points}


def restated_updates(result, on_chart: set[str]) -> dict[str, float] | None:
    """Every week already on the chart, and this week, from a series() result (RESTATE_GROUPS)."""
    if result is None:
        return None
    return {w: v for w, v in zip(*result) if w in on_chart or w == f"W{WEEK}"}


def tier_labels(layout, counts: dict[str, int] | None = None) -> None:
    """Tier chart labels (cumulative since 27 October 2026): Tier 2 names "Tiers 1–2" and Tier 3 "Tiers 1–3"; where a label quotes
    a product count, it is the dashboard's count of products with a figure this week (dashboard_source.tier_product_counts),
    e.g. "Tier 2 – Average Availability (Tiers 1–2, 25 products)"."""
    for _, label, _ in layout:
        text = " ".join(label.text_frame.text.split()) if label is not None else ""
        found = re.match(r"^Tier (\d)\b", text, re.I)
        if not found:
            continue
        n = int(found.group(1))
        span = f"Tiers 1–{n}"
        quoted = re.search(r"\((?:Tiers 1–\d, )?\d+ products\)", text)
        if quoted and counts and f"Tier {n}" in counts:
            inner = f"{counts[f'Tier {n}']} products" if n == 1 else f"{span}, {counts[f'Tier {n}']} products"
            new = text[:quoted.start()] + f"({inner})" + text[quoted.end():]
        elif n > 1 and "Tiers 1" not in text:
            new = f"{text} ({span})"
        else:
            continue
        if new != text:
            set_lines(label, [new])
            log.append(f"  tier label: '{text}' -> '{new}'")


def update_trend_slide(slide, frame, fascia: str | None, palette=IMPULSE_PALETTE, restate: tuple[str, ...] = (),
                       tier_counts: dict[str, int] | None = None) -> None:
    title = slide_title(slide)
    with_last_year = False
    layout = chart_layout(slide)
    tier_labels(layout, tier_counts)
    for chart, label, wow_shape in layout:
        text = " ".join(label.text_frame.text.split()) if label is not None else ""
        product = False
        if text.upper().startswith("TIER"):
            tier = "Tier " + re.search(r"TIER (\d)", text.upper()).group(1)
            group, result = "distribution_tier_trend", series(frame, "distribution_tier_trend", "tier", tier, fascia)
        else:
            product = True
            group, result = "distribution_sku", series(frame, "distribution_sku", "sku", text, fascia)
        on_chart = {str(c) for c in chart.chart.plots[0].categories}
        updates = restated_updates(result, on_chart) if group in restate else frame_updates(result)
        if not updates or f"W{WEEK}" not in updates:
            log.append(f"  ! no W{WEEK} figure for '{text}' on '{title}' ({fascia or 'Impulse'}): chart left as it was")
            continue
        sent_prev = dict(zip((str(c) for c in chart.chart.plots[0].categories), chart.chart.plots[0].series[0].values)).get(f"W{PREV}")
        weeks, values = roll(chart.chart, updates)
        shown = [r1(v) if w in updates and v is not None else v for w, v in zip(weeks, values)]  # earlier weeks: exactly as sent
        last_year = last_year_points(fascia or "IMPULSE", text, weeks) if product else None
        replace_chart(chart.chart, weeks, shown, last_year)
        with_last_year = with_last_year or last_year is not None
        yoy_note = ""
        if wow_shape is not None:
            message, color = wow(values[-1], values[-2], palette)
            set_lines(wow_shape, [message], [color])
            if last_year is not None and last_year[-1] is not None:
                yoy_note = add_yoy(wow_shape, values[-1], last_year[-1], palette)
        restated = "" if sent_prev is None or abs(sent_prev - values[-2]) < 0.05 else f" (W{PREV} sent {sent_prev:g})"
        if group in restate:
            restated += f" [restated {len(updates) - 1} earlier weeks]"
        log.append(f"  {(fascia or '')[:6]:6} {title[:30]:30} | {text[:44]:44} {weeks[0]}-{weeks[-1]} {r1(values[-2])} -> {r1(values[-1])}"
                   f"{restated}{'  ' + yoy_note if yoy_note else ''}")
    if with_last_year:
        ensure_legend(slide)


def brandd_group(name: str) -> str:
    return "WHS" if "WHS" in name.upper() else "RetailerD"


def update_brandd_slide(slide, brandd: dict, palette=IMPULSE_PALETTE) -> None:
    """A BRANDD WHS / RetailerD trend slide from the Off Licence dashboard (fetch_brandd.py), at one decimal: every week as the
    dashboard has it (one source, so the trend and the wk-on-wk agree), wk-on-wk per flavour, and the universe note with
    this week's checks."""
    title = slide_title(slide)
    group = brandd_group(title)
    data = brandd[group]
    if f"W{WEEK}" not in data or f"W{PREV}" not in data:
        log.append(f"  ! BRANDD {group}: no W{WEEK} / W{PREV} in brandd_series.json, slide left as it was")
        return
    for chart, label, wow_shape in chart_layout(slide):
        text = " ".join(label.text_frame.text.split()) if label is not None else ""
        flavour = next(f for f in FLAVOURS if f in text.upper())
        plot = chart.chart.plots[0]
        sent = dict(zip((str(c) for c in plot.categories), plot.series[0].values))
        weeks = sorted(set(sent) | {f"W{WEEK}"}, key=week_no)
        values = [r1(data[w][flavour]) if w in data else sent.get(w) for w in weeks]
        replace_chart(chart.chart, weeks, values)
        for fmt in chart.chart._chartSpace.iter(qn("c:numFmt")):
            if fmt.getparent().tag == qn("c:dLbls"):
                fmt.set("formatCode", BRANDD_LABELS)
                fmt.set("sourceLinked", "0")
        for labels in chart.chart._chartSpace.iter(qn("c:dLbls")):
            for run_props in labels.iter(qn("a:defRPr")):
                run_props.set("sz", BRANDD_LABEL_SIZE)
        current, previous = data[f"W{WEEK}"][flavour], data[f"W{PREV}"][flavour]
        if wow_shape is not None:
            message, color = wow(current, previous, palette)
            set_lines(wow_shape, [message], [color])
        restated = [abs(r1(data[w][flavour]) - v) for w, v in sent.items() if w in data and v is not None and w != f"W{WEEK}"]
        log.append(f"  BRANDD {group:4} {flavour:10} W{PREV} {r1(previous):.1f} -> W{WEEK} {r1(current):.1f} ({change(current, previous):+.1f})"
                   f" | earlier weeks restated by up to {max(restated, default=0):.1f}")
    set_brandd_note(slide, group, data[f"W{WEEK}"])


def set_brandd_note(slide, group: str, entry: dict) -> None:
    note = next(s for s in slide.shapes if s.has_text_frame and "Universe" in s.text_frame.text)
    text = BRANDD_UNIVERSE_NOTE.format(group=group, n=entry["universe"])
    set_lines(note, [text])
    log.append(f"  BRANDD {group} note: {text}")


def brandd_row(brandd: dict, name: str) -> tuple[float, float]:
    """A BRANDD row of the Distribution Summary: the mean of its three flavours, this week and last week as the dashboard has them."""
    data = brandd[brandd_group(name)]
    return tuple(sum(data[w][f] for f in FLAVOURS) / len(FLAVOURS) for w in (f"W{WEEK}", f"W{PREV}"))


def fill_summary_row(cells, current: float, previous: float, delta: float) -> None:
    for cell, text in zip(cells[1:], (f"{r1(current):.1f}%", f"{r1(previous):.1f}%", f"{delta:+.1f}%" if delta else "0.0%")):
        set_paragraph(cell.text_frame.paragraphs[0], text)
    for run in cells[3].text_frame.paragraphs[0].runs:
        run.font.color.rgb = RGBColor.from_string(GREEN if delta > 0 else RED if delta < 0 else WHITE)


def set_movers(s6, moves: dict[str, tuple[float, float]]) -> None:
    """The Distribution Summary's movers line: the biggest fall and rise this week (name -> (change, this week))."""
    down = min(moves, key=lambda n: moves[n][0])
    up = max(moves, key=lambda n: moves[n][0])
    callout = next(s for s in s6.shapes if s.has_text_frame and s.shape_id == 300)
    paragraph = callout.text_frame.paragraphs[0]
    runs = paragraph.runs
    texts = (f"▼ {down} down {moves[down][0]:.1f}% to {r1(moves[down][1]):.1f}%" if moves[down][0] < 0 else "▬ No brand down this week",
             f"▲ {up} up +{moves[up][0]:.1f}% to {r1(moves[up][1]):.1f}%" if moves[up][0] > 0 else "▬ No brand up this week")
    if len(runs) >= 3:
        # Down text, em-space gap, up text: only the words change, so each half keeps its own bold red / green.
        runs[0].text, runs[-1].text = texts
    else:
        set_paragraph(paragraph, "\u2003\u2003".join(texts))
    log.append("  Distribution Summary: " + ", ".join(f"{n} {r1(moves[n][1]):.1f} ({moves[n][0]:+.1f})" for n in moves))


def refresh_brandd(source: Path, target: Path) -> Path:
    """Re-apply the BRANDD figures (fetch_brandd.py) to an Impulse weekly already built: the two BRANDD slides and the BRANDD
    rows of the Distribution Summary with its movers line. Everything else stays exactly as it was."""
    brandd = json.loads((HERE / "brandd_series.json").read_text(encoding="utf-8"))
    prs = Presentation(source)
    slides = list(prs.slides)
    for slide in slides:
        if slide_title(slide).startswith("BRANDD"):
            update_brandd_slide(slide, brandd)
    s6 = slides[5]
    table = next(s for s in s6.shapes if s.has_table).table
    moves = {}
    for row in list(table.rows)[1:]:
        cells = list(row.cells)
        name = cells[0].text.strip()
        if name.startswith("BRANDD"):
            current, previous = brandd_row(brandd, name)
            delta = change(current, previous)
            fill_summary_row(cells, current, previous, delta)
        else:
            current, delta = (float(cells[i].text.strip().rstrip("%")) for i in (1, 3))
        moves[name] = (delta, current)
    set_movers(s6, moves)
    prs.save(target)
    return target


def stat_boxes(slide) -> list:
    """Number-over-label boxes (e.g. '154' / 'Bollard Cover'), top to bottom."""
    boxes = []
    for shape in slide.shapes:
        if shape.has_text_frame:
            filled = [p for p in shape.text_frame.paragraphs if p.text.strip()]
            if len(filled) == 2 and re.fullmatch(r"[\d,]+", filled[0].text.strip()):
                boxes.append(shape)
    return sorted(boxes, key=lambda s: s.top)


def box_types(label: str) -> list[str]:
    """The placement types a stat box counts: the type it is named after, or every type its label starts (the product owner's W41
    slide has one 'FSDU' box for both FSDU 30x30 and FSDU 3 Shelf)."""
    name = label.strip().upper()
    exact = [kind for kind in ACTIVATION_TYPES if kind.upper() == name]
    return exact or [kind for kind in ACTIVATION_TYPES if kind.upper().startswith(name)]


def fit_stat_boxes(slide, boxes: list, total_box, count: int) -> list:
    """The week a campaign with more or fewer types takes over the Activations slide: copy the last type box (or drop the
    spare ones) so there's one per type, then space the boxes evenly down the panel, Total staying where it was."""
    if len(boxes) == count:
        return boxes
    if not boxes:
        raise ValueError("Activations slide has no type box to copy")
    while len(boxes) > count:
        spare = boxes.pop()
        spare._element.getparent().remove(spare._element)
    while len(boxes) < count:
        element = copy.deepcopy(boxes[-1]._element)
        element.find(f"{qn('p:nvSpPr')}/{qn('p:cNvPr')}").set("id", str(slide.shapes._next_shape_id))
        for creation in element.iter("{http://schemas.microsoft.com/office/drawing/2014/main}creationId"):
            creation.set("id", "{" + str(uuid.uuid4()).upper() + "}")
        total_box._element.addprevious(element)
        boxes.append(next(s for s in slide.shapes if s._element is element))
    order = [*boxes, total_box]
    first, span = order[0].top, total_box.top + total_box.height - order[0].top
    height = min(order[0].height, (span - 45720 * (len(order) - 1)) // len(order))   # at least 0.05" between boxes
    step = (span - height) // (len(order) - 1)
    for i, shape in enumerate(order):
        shape.top, shape.height = first + i * step, height
    return boxes


def update_activations(slide, placements: dict) -> None:
    """Activations slide: the campaign's units installed to date by type. Last week's slide + this week's new installs, box
    by box as last week's slide has them; the week the campaign replaces another (BrandX until W40, Halloween until W44),
    its total to date by type, with the title and labels changed and a box per type (fit_stat_boxes)."""
    title = next(s for s in slide.shapes if s.has_text_frame and s.text_frame.text.strip().startswith("Activations"))
    *boxes, total_box = stat_boxes(slide)
    weekly = placements["activations"]
    same_campaign = title.text_frame.text.strip().upper() == f"ACTIVATIONS {ACTIVATION_CAMPAIGN}"
    if same_campaign:
        labels = [[p for p in box.text_frame.paragraphs if p.text.strip()][1].text.strip() for box in boxes]
        groups = [box_types(label) for label in labels]
        uncounted = [kind for kind in ACTIVATION_TYPES if not any(kind in group for group in groups)]
        if any(not group for group in groups) or uncounted:
            raise ValueError(f"Activations boxes {labels} don't map onto the types {ACTIVATION_TYPES} (uncounted: {uncounted})")
        new = weekly.get(f"W{WEEK}", {})
        sent = [int([p for p in box.text_frame.paragraphs if p.text.strip()][0].text.replace(",", "")) for box in boxes]
        totals = [n + sum(new.get(kind, 0) for kind in group) for n, group in zip(sent, groups)]
        for box, total in zip(boxes, totals):
            set_paragraph([p for p in box.text_frame.paragraphs if p.text.strip()][0], f"{total:,}")
        log.append(f"  Activations ({ACTIVATION_CAMPAIGN}, last week's slide + W{WEEK}): "
                   + ", ".join(f"{label} {n} + {t - n} = {t}" for label, n, t in zip(labels, sent, totals))
                   + f", total {sum(sent)} + {sum(totals) - sum(sent)} = {sum(totals)}")
    else:
        boxes = fit_stat_boxes(slide, boxes, total_box, len(ACTIVATION_TYPES))
        totals = [sum(week.get(kind, 0) for name, week in weekly.items() if week_no(name) <= WEEK) for kind in ACTIVATION_TYPES]
        set_paragraph(title.text_frame.paragraphs[0], f"Activations {ACTIVATION_CAMPAIGN}")
        for box, kind, total in zip(boxes, ACTIVATION_TYPES, totals):
            number, label = [p for p in box.text_frame.paragraphs if p.text.strip()]
            set_paragraph(number, f"{total:,}")
            set_paragraph(label, f"{kind}  ")
        log.append(f"  Activations ({ACTIVATION_CAMPAIGN}, to date): "
                   + ", ".join(f"{k} {t}" for k, t in zip(ACTIVATION_TYPES, totals)) + f", total {sum(totals)}")
    set_paragraph([p for p in total_box.text_frame.paragraphs if p.text.strip()][0], f"{sum(totals):,}")


def chosen_photos(week: int) -> list[Path]:
    """The eight FSDU photos chosen for the week (activation_photos/W<nn>/chosen.txt, one file name per line, collage order)."""
    listing = HERE / "activation_photos" / f"W{week}" / "chosen.txt"
    if not listing.exists():
        return []
    return [listing.parent / line.strip() for line in listing.read_text(encoding="utf-8-sig").splitlines() if line.strip()]


# The photos as captioned tiles (and again 12 November 2026: "going forward I want our photos to
# go back to looking like this, we used to have them tiled as well"): a 4 x 2 grid of rounded photos with no border, a
# dark fade at the foot of each, and on it the store's badge in capitals, in its colour, over the town in bold white, in
# Mulish as the rest of the deck. The badge colours and the fade are the app's (scorecard_theme.badge_colors,
# photo_caption_fade 0.88), as in the photo tiles of 7 October; a badge without a colour takes the accent.
TILE_RADIUS = 4500                 # roundRect adj: the corner radius, in 1/100000 of the tile's shorter side
TILE_FADE = (60000, 88000)         # the fade starts 60% down the tile and ends 88% opaque black at its foot
CAPTION_FONT = "Mulish ExtraBold"
CAPTION_SIZES = (9.5, 15.0)        # points: the badge, then the town (smaller, down to 11, when a town is long)
CAPTION_PAD = (0.13, 0.11)         # inches in from the tile's left and bottom edges
CAPTION_CAPITALS = ("BANNERQ", "RetailerD", "WHS", "CW", "N7")   # kept in capitals in a town, as in the summary email's store names


def caption(badge, store) -> tuple[str, str]:
    """(badge, town) for a photo's tile, from photos.csv: ("RETAILERB", "RETAILERB GOREY , MAIN ST") -> RETAILERB, Gorey."""
    banner = " ".join(str(badge or "").split()).upper()
    if banner in ("NA", "N/A", "NAN", "NONE"):
        banner = ""
    words = str(store or "").split(",")[0].split()
    if banner and " ".join(words[:len(banner.split())]).upper() == banner:
        words = words[len(banner.split()):]
    town = re.sub(r"'S\b", "'s", " ".join(words).title())
    return banner, " ".join(w.upper() if w.upper() in CAPTION_CAPITALS else w for w in town.split())


def photo_captions(week: int) -> dict[str, tuple[str, str]]:
    """File name -> (badge, town) for the week's install photos (activation_photos/W<nn>/photos.csv, fetch_placements.py)."""
    catalogue = HERE / "activation_photos" / f"W{week}" / "photos.csv"
    if not catalogue.exists():
        return {}
    rows = pd.read_csv(catalogue, dtype=str).fillna("")
    return {row.file: caption(row.badge, row.store) for row in rows.itertuples(index=False)}


def caption_font_file() -> Path | None:
    """Mulish ExtraBold's font file, to measure a town's width: the kit's copy, else the PC's."""
    for folder in (HERE / "kit_setup" / "fonts", Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts",
                   Path(os.environ.get("LOCALAPPDATA", "")) / "Microsoft" / "Windows" / "Fonts"):
        if (folder / "Mulish-ExtraBold.ttf").exists():
            return folder / "Mulish-ExtraBold.ttf"
    return None


def town_size(town: str, width_pt: float) -> float:
    """The largest size, 15 down to 11 points, at which the town fits the tile on one line (11: it wraps onto two)."""
    font_file = caption_font_file()
    if not font_file:
        return CAPTION_SIZES[1] if len(town) <= 18 else 12.0
    from PIL import ImageFont

    face = ImageFont.truetype(str(font_file), 100)
    size = CAPTION_SIZES[1]
    while size > 11 and face.getlength(town) * size / 100 > width_pt:
        size -= 0.5
    return size


def badge_colours() -> tuple[dict[str, str], str]:
    """({badge: hex colour}, the accent) from the app's theme, the colours of the 7 October photo tiles."""
    sys.path.insert(0, str(config.APP))
    from scorecard_theme import DEFAULT_THEME

    return ({k.upper(): v.lstrip("#") for k, v in DEFAULT_THEME["badge_colors"].items()},
            DEFAULT_THEME["accent"].lstrip("#"))


def style_tile(pic) -> None:
    """A collage photo as a tile: rounded corners, no border and no glow (the schema's order: geometry, fill, line)."""
    sp_pr = pic._element.spPr
    for old in sp_pr.findall(qn("a:ln")) + sp_pr.findall(qn("a:effectLst")):
        sp_pr.remove(old)
    geometry = sp_pr.find(qn("a:prstGeom"))
    if geometry is None:
        geometry = etree.Element(qn("a:prstGeom"))
        sp_pr.find(qn("a:xfrm")).addnext(geometry)
    geometry.set("prst", "roundRect")
    for child in list(geometry):
        geometry.remove(child)
    etree.SubElement(etree.SubElement(geometry, qn("a:avLst")), qn("a:gd"), name="adj", fmla=f"val {TILE_RADIUS}")
    fills = [child for child in sp_pr if etree.QName(child).localname in
             ("noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill")]
    line = etree.Element(qn("a:ln"))
    etree.SubElement(line, qn("a:noFill"))
    (fills[-1] if fills else geometry).addnext(line)


def add_fade(slide, pic, number: int) -> None:
    """The dark fade at the foot of a tile: a rounded shape over the photo, clear at the top, 88% black at the foot."""
    from pptx.enum.shapes import MSO_SHAPE

    fade = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, pic.left, pic.top, pic.width, pic.height)
    fade.name = f"Collage Fade {number}"
    fade.adjustments[0] = TILE_RADIUS / 100000
    element = fade._element
    style = element.find(qn("p:style"))
    if style is not None:   # the theme's line, fill and shadow for new shapes
        element.remove(style)
    sp_pr = element.spPr
    for old in sp_pr.findall(qn("a:solidFill")) + sp_pr.findall(qn("a:noFill")) + sp_pr.findall(qn("a:ln")):
        sp_pr.remove(old)
    start, opacity = TILE_FADE
    fill = etree.fromstring(
        f'<a:gradFill xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" rotWithShape="1"><a:gsLst>'
        f'<a:gs pos="0"><a:srgbClr val="000000"><a:alpha val="0"/></a:srgbClr></a:gs>'
        f'<a:gs pos="{start}"><a:srgbClr val="000000"><a:alpha val="0"/></a:srgbClr></a:gs>'
        f'<a:gs pos="100000"><a:srgbClr val="000000"><a:alpha val="{opacity}"/></a:srgbClr></a:gs>'
        '</a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill>')
    sp_pr.find(qn("a:prstGeom")).addnext(fill)
    line = etree.SubElement(sp_pr, qn("a:ln"))
    etree.SubElement(line, qn("a:noFill"))


def add_caption(slide, pic, number: int, banner: str, town: str, colours: dict[str, str], accent: str) -> None:
    """The badge (capitals, its colour) over the town (bold white) at the foot of a tile, in Mulish ExtraBold."""
    from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE

    pad_x, pad_bottom = int(CAPTION_PAD[0] * INCH), int(CAPTION_PAD[1] * INCH)
    height = int(0.6 * INCH)
    box = slide.shapes.add_textbox(pic.left + pad_x, pic.top + pic.height - pad_bottom - height, pic.width - 2 * pad_x, height)
    box.name = f"Collage Caption {number}"
    frame = box.text_frame
    frame.word_wrap = True
    frame.auto_size = MSO_AUTO_SIZE.NONE   # a box sized to its text would grow downwards, off the tile
    frame.vertical_anchor = MSO_ANCHOR.BOTTOM
    frame.margin_left = frame.margin_right = frame.margin_top = frame.margin_bottom = 0
    lines = [(banner, CAPTION_SIZES[0], colours.get(banner, accent), 40)] if banner else []
    if town:
        lines.append((town, town_size(town, (pic.width - 2 * pad_x) / 12700), WHITE, 0))
    for index, (text, size, colour, spacing) in enumerate(lines):
        paragraph = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
        paragraph.alignment = PP_ALIGN.LEFT
        paragraph.line_spacing = 0.95
        paragraph.space_before = paragraph.space_after = Pt(0)
        run = paragraph.add_run()
        run.text = text
        run.font.name = CAPTION_FONT
        run.font.size = Pt(size)
        run.font.bold = False   # Mulish ExtraBold is the weight; Bold on top would thicken it
        run.font.color.rgb = RGBColor.from_string(colour)
        if spacing:
            run._r.get_or_add_rPr().set("spc", str(spacing))


def set_collage(slide, photos: list[Path]) -> None:
    """Put the photos into the collage's eight tiles, row by row, left to right, each cropped to its tile (centre) and kept
    at most 900 px wide, with its caption (photos.csv). Pictures stacked in a tile by the old deck are dropped."""
    if not photos:
        log.append(f"  ! activation photos: none chosen for W{WEEK} (activation_photos/W{WEEK}/chosen.txt), last week's kept")
        return
    from PIL import Image, ImageOps
    pictures = [s for s in slide.shapes if s.shape_type == MSO_SHAPE_TYPE.PICTURE and s.name.startswith("Collage")]
    slots: list[list] = []
    for pic in sorted(pictures, key=lambda p: (p.top, p.left)):
        home = next((slot for slot in slots if abs(slot[0].top - pic.top) < INCH * 0.2 and abs(slot[0].left - pic.left) < INCH * 0.2), None)
        if home is None:
            slots.append([pic])
        else:
            home.append(pic)
    slots.sort(key=lambda slot: (round(slot[0].top / (INCH * 0.5)), slot[0].left))
    if len(photos) < len(slots):
        raise ValueError(f"{len(slots)} collage slots but {len(photos)} photos chosen")
    # One picture per tile: the one furthest right and down in its slot, on the grid the title lines up with
    tiles = []
    for slot in slots:
        keep = max(slot, key=lambda p: (p.left, p.top))
        for extra in slot:
            if extra is not keep:
                extra._element.getparent().remove(extra._element)
        tiles.append(keep)
    for shape in list(slide.shapes):   # last week's fades and captions
        if shape.name.startswith(("Collage Fade", "Collage Caption")):
            shape._element.getparent().remove(shape._element)
    captions = photo_captions(WEEK)
    colours, accent = badge_colours()
    out_dir = HERE / "activation_photos" / f"W{WEEK}" / "slide"
    out_dir.mkdir(parents=True, exist_ok=True)
    named = []
    for number, (pic, photo) in enumerate(zip(tiles, photos), start=1):
        aspect = pic.width / pic.height
        image = ImageOps.exif_transpose(Image.open(photo)).convert("RGB")
        w, h = image.size
        if w / h > aspect:
            nw = int(h * aspect)
            image = image.crop(((w - nw) // 2, 0, (w - nw) // 2 + nw, h))
        else:
            nh = int(w / aspect)
            image = image.crop((0, (h - nh) // 2, w, (h - nh) // 2 + nh))
        if image.width > 900:
            image = image.resize((900, round(900 / aspect)), Image.LANCZOS)
        fitted = out_dir / f"{Path(photo).stem}.jpg"
        image.save(fitted, quality=88)
        _, rid = slide.part.get_or_add_image_part(str(fitted))
        pic._element.blipFill.find(qn("a:blip")).set(qn("r:embed"), rid)
        pic.crop_left = pic.crop_right = pic.crop_top = pic.crop_bottom = 0
        style_tile(pic)
        banner, town = captions.get(Path(photo).name, ("", ""))
        if banner or town:
            add_fade(slide, pic, number)
            add_caption(slide, pic, number, banner, town, colours, accent)
            named.append(f"{banner} {town}".strip())
    used = set(re.findall(r'r:embed="(rId\d+)"', etree.tostring(slide._element).decode()))
    for rid, rel in list(slide.part.rels.items()):
        if rel.reltype.endswith("/image") and rid not in used:
            slide.part.drop_rel(rid)
    log.append(f"  Activation photos: {', '.join(Path(p).name for p in photos[:len(tiles)])}")
    if len(named) < len(tiles):
        log.append(f"  ! activation photos: {len(tiles) - len(named)} without a caption (not in photos.csv)")


def update_coolers(slide, placements: dict, note_template) -> None:
    """Secondary coolers by type: last week's slide + this week's new coolers agreed on visits (by type), re-sorted, the
    total, and the note saying what the total counts (COOLERS_NOTE)."""
    new = placements["coolers"].get(f"W{WEEK}", {})
    total_box = next(s for s in slide.shapes if s.has_text_frame and s.text_frame.text.strip().startswith("Total:"))
    place_note(slide, note_template, COOLERS_NOTE_NAME, COOLERS_NOTE, left=0.90, top=7.0, width=11.45, height=0.3, size_pt=9)
    if not new:
        shown = total_box.text_frame.text.strip().removeprefix("Total:").strip()
        log.append(f"  Coolers: no new coolers agreed on visits in W{WEEK}; the year-to-date total stays {shown} "
                   "(not the coolers in store)")
        return
    chart = next(s for s in slide.shapes if s.has_chart).chart
    series = chart.plots[0].series[0]
    order = [str(c) for c in chart.plots[0].categories]
    counts = {c: int(v or 0) for c, v in zip(order, series.values)}
    for kind, n in new.items():
        match = next((c for c in order if c.upper() == kind.upper()), None)
        if match is None:
            log.append(f"  ! cooler type '{kind}' isn't on the chart: added as a new bar")
            order.append(kind)
            counts[kind] = 0
            match = kind
        counts[match] += n
    ranked = sorted(order, key=lambda c: (-counts[c], order.index(c)))
    data = CategoryChartData()
    data.categories = ranked
    data.add_series(series.name or "Count", [counts[c] for c in ranked])
    chart.replace_data(data)
    total = sum(counts.values())
    set_paragraph(total_box.text_frame.paragraphs[0], f"Total: {total:,}")
    log.append(f"  Coolers: {sum(new.values())} new agreed on visits in W{WEEK} ({', '.join(f'{k} {n}' for k, n in new.items())}); "
               f"year-to-date total {total:,} (not the coolers in store)")


def last_year_points(group: str, label: str, weeks: list[str]) -> list[float | None] | None:
    """Last year's same weeks for a product chart, or None when the product has no last-year audits (new in YEAR)."""
    entry = YOY.get(group, {}).get(key(label))
    if not entry:
        return None
    points = [entry["weeks"].get(week) for week in weeks]
    return points if any(point is not None for point in points) else None


def add_yoy(shape, current: float, last_year: float, palette) -> str:
    """'▲ +1.2% YoY' after the wk-on-wk text, in the same run style; the box grows leftwards so both fit on one line."""
    up, down, flat = palette
    delta = change(current, last_year)
    text, color = ((f"▲ +{delta:.1f}% YoY", up) if delta >= 0.1 else (f"▼ {delta:.1f}% YoY", down) if delta <= -0.1
                   else ("0.0% YoY", flat))
    paragraph = next(p for p in shape.text_frame.paragraphs if p.text.strip())
    first = paragraph.runs[0]._r
    gap, yoy = copy.deepcopy(first), copy.deepcopy(first)
    first.addnext(gap)
    gap.addnext(yoy)
    gap.find(qn("a:t")).text = "\u2003\u2003"
    yoy.find(qn("a:t")).text = text
    _Run(yoy, paragraph).font.color.rgb = RGBColor.from_string(color)
    if shape.width < CALLOUT_WIDTH:
        right = shape.left + shape.width
        shape.left, shape.width = right - CALLOUT_WIDTH, CALLOUT_WIDTH
    return f"YoY {delta:+.1f} (vs {last_year:.1f})"


def ensure_legend(slide) -> None:
    """A small key at the top right of a product slide: this year's solid line, last year's dotted line."""
    if any(shape.name == LEGEND_NAME for shape in slide.shapes):
        return
    right = max((s.left + s.width for s in slide.shapes if s.has_chart), default=int(12.8 * INCH))
    width, height = int(4.6 * INCH), int(0.3 * INCH)
    box = slide.shapes.add_textbox(right - width, int(0.66 * INCH), width, height)
    box.name = LEGEND_NAME
    frame = box.text_frame
    frame.word_wrap = False
    for side in ("margin_left", "margin_right", "margin_top", "margin_bottom"):
        setattr(frame, side, 0)
    paragraph = frame.paragraphs[0]
    paragraph.alignment = PP_ALIGN.RIGHT
    for text, color, bold in (("━━ ", THIS_YEAR_LINE, True), (f"{YEAR}", LEGEND_TEXT, False), ("\u2003\u2003", LEGEND_TEXT, False),
                              ("┅┅ ", LY_LINE, True), (f"{LY_NAME} same week", LEGEND_TEXT, False)):
        run = paragraph.add_run()
        run.text = text
        run.font.size, run.font.bold, run.font.name = Pt(11), bold, "Mulish"
        run.font.color.rgb = RGBColor.from_string(color)


# --- Impulse ---------------------------------------------------------------------------------------------------------

def impulse() -> Path:
    frame = pd.read_pickle(FRAMES / f"convenience-W{WEEK}2026.pkl")
    tier_counts = None
    if USE_DASHBOARD:
        frame = dashboard_frame(frame, "Convenience")
        tier_counts = dashboard_source.tier_product_counts("Convenience", WEEK)
        log.append(f"  tier product counts (dashboard, W{WEEK}): {tier_counts}")
    brandd = json.loads((HERE / "brandd_series.json").read_text(encoding="utf-8"))
    prs = Presentation(last_weeks("Impulse"))
    slides = list(prs.slides)
    summary = frame[frame["chart_group"].eq("summary")]
    value = lambda metric, week: float(summary[(summary["metric"] == metric) & (summary["period"].astype(str) == f"W{week} 2026")]["value"].iloc[0])

    set_lines(shape_by_id(slides[0], 8), [f"WC {WC_DATE}"])

    # Weekly Summary
    s2 = slides[1]
    # Coverage from the dashboard, as Distribution:
    # the app's frames had kept P10's journey plan and left out calls by reps whose Field System account has since closed
    # (W45: 81.3%, 1,079 / 1,327, against the dashboard's 83.6%, 1,102 / 1,318). Last week is as the dashboard has it now,
    # on its current journey plan.
    covered = dashboard_source.coverage("Convenience", [PREV, WEEK])
    (visited, plan, visits), (visited_prev, plan_prev, _) = covered[(WEEK, None)], covered[(PREV, None)]
    cov, cov_prev = 100 * visited / plan, 100 * visited_prev / plan_prev
    set_lines(shape_by_id(s2, 2), [f"{r1(cov):.1f}%", f"{visited:,} / {plan:,} Stores", f"{visits:,} Visits"])
    log.append(f"  Coverage (dashboard, 4 weeks to W{WEEK}): {visited:,} / {plan:,} stores, {visits:,} visits; "
               f"W{PREV} {visited_prev:,} / {plan_prev:,}")
    # The Coverage and Space callouts are the difference between the figures as shown
    # (W42: Space 22.7% vs 22.8% reads -0.1, not the -0.2 of the unrounded 22.665 vs 22.821).
    delta = change(r1(cov), r1(cov_prev))
    summary_wow(shape_by_id(s2, 105), delta, [arrow(delta), f"{delta:+.1f}%", f"{r1(cov_prev):.1f}%"],
                f"{arrow(delta)} {delta:+.1f}% (prev {r1(cov_prev):.1f}%)")
    space, space_prev = 100 * value("Share of Shelf %", WEEK), 100 * value("Share of Shelf %", PREV)
    set_lines(shape_by_id(s2, 3), [f"{r1(space):.1f}%", "vs Target: 25%"])
    delta = change(r1(space), r1(space_prev))
    summary_wow(shape_by_id(s2, 102), delta, [arrow(delta), f"{delta:+.1f}%", f"{r1(space_prev):.1f}%"],
                f"{arrow(delta)} {delta:+.1f}%  (prev {r1(space_prev):.1f}%)")
    cases, cases_prev = value("Cases Transferred", WEEK), value("Cases Transferred", PREV)
    set_lines(shape_by_id(s2, 6), [f"{cases:,.0f}"])
    delta = cases - cases_prev
    summary_wow(shape_by_id(s2, 104), delta, [arrow(delta), f"{delta:+,.0f}", f"{cases_prev:,.0f}"],
                f"{arrow(delta)} {delta:+,.0f} (prev {cases_prev:,.0f})")
    tiers, lines, colors = [], [], []
    for tier in ("Tier 1", "Tier 2", "Tier 3"):
        weeks, values = series(frame, "distribution_tier_trend", "tier", tier)
        tiers.append(f"{tier}: {r1(values[-1]):.1f}%")
        delta = change(values[-1], values[-2])
        lines.append(f"{tier}: {arrow(delta)} {delta:+.1f}%  (prev {r1(values[-2]):.1f}%)")
        colors.append(GREEN if delta > 0 else RED if delta < 0 else WHITE)
    set_lines(shape_by_id(s2, 5), tiers)
    set_lines(shape_by_id(s2, 103), lines, colors)
    log.append("  Weekly Summary: " + " | ".join([f"{r1(cov):.1f}%", f"{r1(space):.1f}%", f"{cases:,.0f}", *tiers, *lines]))
    # Under the Space figure, beside the coverage footnote (#18) and in its style.
    footnote = shape_by_id(s2, 18)
    place_note(s2, footnote, SPACE_NOTE_NAME, SPACE_NOTE, left=3.90, top=footnote.top / INCH, width=3.26, height=0.6)

    # By Region Summary (slide 4)
    s4 = slides[3]
    regions = frame[frame["chart_group"].eq("distribution_region_snapshot") & frame["period"].astype(str).eq(f"W{WEEK} 2026")]
    shares = frame[frame["chart_group"].eq("share_region_snapshot") & frame["period"].astype(str).eq(f"W{WEEK} 2026")]
    t1 = {r.region.title(): (100 * r.value, 100 * float(r.lfl_prev_value)) for r in regions.itertuples()}
    sos = {r.region.title(): 100 * r.value for r in shares.itertuples()}
    for box_id, region in ((600, "West"), (601, "South"), (602, "Dublin"), (603, "Midlands")):
        current, previous = t1[region]
        delta = change(current, previous)
        color = REGION_GREEN if delta > 0 else REGION_RED if delta < 0 else WHITE
        box = shape_by_id(s4, box_id)
        _, sos_line, facings, dist_line, wow_line = [p for p in box.text_frame.paragraphs if p.text.strip()][:5]
        # Label runs stay small and grey and value runs large and white, exactly as on the sent slide.
        done = (retoken(sos_line, [f"{sos[region]:.2f}%"]) and retoken(dist_line, [f"{r1(current):.1f}%"])
                and retoken(wow_line, [arrow(delta), f"{delta:+.1f}%", f"{r1(previous):.1f}%"], color))
        if not done:
            raise ValueError(f"{region} box no longer matches the W{PREV} layout: {box.text_frame.text!r}")
        for run in facings.runs:
            run.text = run.text.replace(f"Wk{PREV}", f"Wk{WEEK}")
    best_t1 = max(t1, key=lambda r: t1[r][0])
    best_sos = max(sos, key=sos.get)
    set_lines(shape_by_id(s4, 999), [f"{best_t1} leads Tier 1 distribution at {r1(t1[best_t1][0]):.1f}%. "
                                     f"{best_sos} has the highest SOS at {sos[best_sos]:.2f}%."])
    log.append("  Regions: " + ", ".join(f"{r} T1 {r1(t1[r][0]):.1f} (prev {r1(t1[r][1]):.1f}) SOS {sos[r]:.2f}" for r in t1))

    # Trend pages: ROI Distribution (tiers), SKU pages, BRANDD WHS / RetailerD
    for slide in slides:
        title = slide_title(slide)
        if title.startswith("BRANDD"):
            update_brandd_slide(slide, brandd)
        elif title.startswith("ROI Distribution") or "Availability Trend" in title:
            update_trend_slide(slide, frame, None, restate=RESTATE_GROUPS.get("Convenience", ()), tier_counts=tier_counts)

    # Distribution Summary table (slide 6)
    s6 = slides[5]
    table = next(s for s in s6.shapes if s.has_table).table
    brands = frame[frame["chart_group"].eq("distribution_brand") & frame["period"].astype(str).eq(f"W{WEEK} 2026")]
    rows = {}
    for r in brands.itertuples():
        rows[r.product] = (100 * r.value, 100 * float(r.lfl_prev_value) if pd.notna(r.lfl_prev_value) else None)
    header = list(table.rows)[0].cells
    for cell, text in zip(header, ("Category", f"Wk{WEEK}", f"Prev Wk (Wk{PREV})", "% Diff WoW")):
        set_paragraph(cell.text_frame.paragraphs[0], text)
    moves = {}
    for row in list(table.rows)[1:]:
        cells = list(row.cells)
        name = cells[0].text.strip()
        if name.startswith("BRANDD"):
            # As on the BRANDD slides: the mean of the three flavours, this week and last week as the Off Licence dashboard has them.
            current, previous = brandd_row(brandd, name)
        else:
            current, previous = rows[name]
        delta = change(current, previous)
        moves[name] = (delta, current)
        fill_summary_row(cells, current, previous, delta)
    set_movers(s6, moves)

    # ROI Share of Shelf (slide 22)
    for slide in slides:
        if slide_title(slide).startswith("ROI Share of Shelf"):
            rows_ = summary[summary["metric"].eq("Share of Shelf %") & summary["period"].astype(str).str.match(r"^W\d+ 2026$")]
            by_week = {week_no(r.period): 100 * r.value for r in rows_.itertuples()}
            chart = next(s for s in slide.shapes if s.has_chart)
            weeks, values = roll(chart.chart, {f"W{PREV}": by_week[PREV], f"W{WEEK}": by_week[WEEK]})
            replace_chart(chart.chart, weeks, [r1(v) if w in (f"W{PREV}", f"W{WEEK}") else v for w, v in zip(weeks, values)])
            message, color = wow(r1(by_week[WEEK]), r1(by_week[PREV]))   # as the chart's one-decimal labels read
            set_lines(next(s for s in slide.shapes if s.shape_id == 9999), [message], [color])
            set_lines(next(s for s in slide.shapes if s.has_text_frame and "LATEST TOTAL" in s.text_frame.text),
                      [f"LATEST TOTAL (W{WEEK})", f"{r1(by_week[WEEK]):.1f}%"])
            log.append(f"  Share of Shelf: {weeks[0]}-{weeks[-1]}, {r1(by_week[PREV])} -> {r1(by_week[WEEK])}")
            # The same note under the chart, bottom right, on one line.
            place_note(slide, footnote, SPACE_NOTE_NAME, SPACE_NOTE, left=6.73, top=7.2, width=5.9, height=0.25, size_pt=9)
            if SPACE_NOTE:
                log.append(f"  Space note: {SPACE_NOTE}")

    # Activations (running totals, with photos) and new coolers
    placements = json.loads(PLACEMENTS_FILE.read_text(encoding="utf-8"))
    for slide in slides:
        title = slide_title(slide) or ""
        texts = " ".join(s.text_frame.text for s in slide.shapes if s.has_text_frame)
        if "Total Activations" in texts:
            update_activations(slide, placements)
            set_collage(slide, chosen_photos(WEEK))
        elif "Secondary By Type" in texts:
            update_coolers(slide, placements, footnote)

    update_eposfeed(slides)

    target = OUT_ROOT / f"W{WEEK}" / f"Client_Impulse_Scorecard_W{WEEK}.pptx"
    target.parent.mkdir(parents=True, exist_ok=True)
    prs.save(target)
    return target


# --- Eposfeed ----------------------------------------------------------------------------------------------------------

def update_eposfeed(slides) -> None:
    """Add this week's Eposfeed orders (the week commencing the deck's WC date) to the 2025 and 2026 lines, move the typed
    last-week labels onto the new last week, and refresh the YTD total box and the YoY callout."""
    slide = next((s for s in slides if any(sh.has_text_frame and "Eposfeed" in sh.text_frame.text for sh in s.shapes)), None)
    if slide is None or not EPOSFEED_FILE.exists():
        log.append("  ! Eposfeed slide or eposfeed_weekly.json missing: slide left as it was")
        return
    data = json.loads(EPOSFEED_FILE.read_text(encoding="utf-8"))
    monday = datetime.strptime(WC_DATE, "%d/%m/%Y").date().isoformat()
    this_week = next((w for w in data["weeks"] if w["year"] == YEAR and w["week_commencing"] == monday), None)
    if this_week is None:
        log.append(f"  ! Eposfeed has no orders for week commencing {WC_DATE} yet (latest {data['latest_week_commencing']}, "
                   f"fetched {data['fetched']}): slide left as it was")
        return
    last = int(this_week["week"][1:])
    qty = {(w["year"], int(w["week"][1:])): w["qty"] for w in data["weeks"]}
    weeks = [f"W{i:02d}" for i in range(1, last + 1)]
    years = {"this": [qty.get((YEAR, i)) for i in range(1, last + 1)], "last": [qty.get((YEAR - 1, i)) for i in range(1, last + 1)]}
    ytd, ytd_last = sum(v or 0 for v in years["this"]), sum(v or 0 for v in years["last"])
    for shape in (s for s in slide.shapes if s.has_chart):
        chart = shape.chart
        roles = [eposfeed_role(list(series.values), years) for plot in chart.plots for series in plot.series]
        rewrite_series(chart, weeks, [years.get(role) or [None] * len(weeks) for role in roles])
        sers = list(chart._chartSpace.iter(f"{CHART_NS}ser"))
        ends = {role: years[role][-1] for role in ("this", "last")}
        for ser, role in zip(sers, roles):
            if role in ends:
                move_last_label(ser, len(weeks) - 1, ends[role], above=ends[role] >= ends["last" if role == "this" else "this"])
        for rel in chart.part.rels.values():
            if rel.reltype.endswith("/chartUserShapes"):
                retext_ytd_box(rel.target_part, last, ytd)
    callout = next((s for s in slide.shapes if s.has_text_frame and "YoY" in s.text_frame.text), None)
    delta = ytd - ytd_last
    if callout is not None:
        paragraph = next(p for p in callout.text_frame.paragraphs if p.text.strip())
        was_up = paragraph.text.strip().startswith("▲")
        color = None if (delta > 0) == was_up else (SUMMARY_GREEN if delta > 0 else SUMMARY_RED)
        if not retoken(paragraph, [arrow(delta), f"{delta:+,.0f}", f"{100 * delta / ytd_last:+.2f}%"], color):
            set_lines(callout, [f"{arrow(delta)} {delta:+,.0f} YoY ({100 * delta / ytd_last:+.2f}%)"], [color])
    log.append(f"  Eposfeed: W01-W{last:02d} (week commencing {WC_DATE}; Eposfeed's week labels) {YEAR} {ytd:,} vs "
               f"{YEAR - 1} {ytd_last:,} = {delta:+,} ({100 * delta / ytd_last:+.2f}%); this week {years['this'][-1]:,} "
               f"vs {years['last'][-1]:,}")


def eposfeed_role(values: list, years: dict[str, list]) -> str | None:
    """Which year a chart series holds, by matching its current points (series names on this chart are stray cell values)."""
    score = {role: sum(1 for old, new in zip(values, series) if old is not None and new is not None and abs(old - new) < 0.5)
             for role, series in years.items()}
    best = max(score, key=score.get)
    return best if score[best] > 0 and score[best] > min(score.values()) else None


def rewrite_series(chart, weeks: list[str], values: list[list]) -> None:
    """replace_data with each series' own values, keeping series that never had a name nameless."""
    names = [series.name or "" for plot in chart.plots for series in plot.series]
    unnamed = [ser.find(f"{CHART_NS}tx") is None for ser in chart._chartSpace.iter(f"{CHART_NS}ser")]
    data = CategoryChartData()
    data.categories = weeks
    for name, series_values in zip(names, values):
        data.add_series(name, series_values)
    chart.replace_data(data)
    for ser, no_name in zip(chart._chartSpace.iter(f"{CHART_NS}ser"), unnamed):
        if no_name and ser.find(f"{CHART_NS}tx") is not None:
            ser.remove(ser.find(f"{CHART_NS}tx"))


def move_last_label(ser, index: int, value: float, above: bool) -> None:
    """The deck's typed 'latest week' label: onto the new last point, showing its value, above or below the line."""
    labels = ser.find(f"{CHART_NS}dLbls")
    for label in (labels.findall(f"{CHART_NS}dLbl") if labels is not None else []):
        label.find(f"{CHART_NS}idx").set("val", str(index))
        layout = label.find(f"{CHART_NS}layout")
        if layout is not None:
            for child in list(layout):
                layout.remove(child)  # drop the hand-dragged offset; the label sits by its point
        for text in label.iter(qn("a:t")):
            text.text = f"{value:,.0f}"
        position = label.find(f"{CHART_NS}dLblPos")
        if position is not None:
            position.set("val", "t" if above else "b")


def retext_ytd_box(part, last: int, ytd: int) -> None:
    """The 'YTD TOTAL (W01–Wnn)' box drawn inside the chart (a chart user-shapes part)."""
    root = part._element if hasattr(part, "_element") else etree.fromstring(part.blob)
    for text in root.iter(qn("a:t")):
        if "YTD TOTAL" in (text.text or ""):
            text.text = re.sub(r"W\d+\)", f"W{last:02d})", text.text)
        elif re.fullmatch(r"\s*\d{1,3}(,\d{3})+\s*", text.text or ""):
            text.text = re.sub(r"\d{1,3}(,\d{3})+", f"{ytd:,}", text.text)
    if not hasattr(part, "_element"):
        part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


# --- Grocery ---------------------------------------------------------------------------------------------------------

def grocery() -> Path:
    frame = pd.read_pickle(FRAMES / f"grocery-W{WEEK}2026.pkl")
    if USE_DASHBOARD:
        frame = dashboard_frame(frame, "Grocery")
    prs = Presentation(last_weeks("Grocery"))
    slides = list(prs.slides)
    set_lines(shape_by_id(slides[0], 8), [f"WC {WC_DATE}"])
    fascia = None
    for slide in slides:
        title = slide_title(slide) or " ".join(" ".join(s.text_frame.text.split()) for s in slide.shapes if s.has_text_frame)
        if title.strip().startswith("RetailerA"):
            fascia = "RETAILER_A"
        elif title.strip().startswith("RetailerE"):
            fascia = "RETAILER_E"
        elif fascia and ("Availability Trend" in title):
            update_trend_slide(slide, frame, fascia, GROCERY_PALETTE, restate=RESTATE_GROUPS.get("Grocery", ()))
    target = OUT_ROOT / f"W{WEEK}" / f"Client_Grocery_Scorecard_W{WEEK}.pptx"
    target.parent.mkdir(parents=True, exist_ok=True)
    prs.save(target)
    return target


if __name__ == "__main__":
    which = [arg.lower() for arg in sys.argv[1:]] or ["impulse", "grocery"]
    if which[0] == "brandd":
        # py -3 weekly_deck_update.py brandd <built Impulse deck> <output deck>: BRANDD only, from brandd_series.json
        log.append(f"== BRANDD refresh of {sys.argv[2]}")
        log.append(f"  saved {refresh_brandd(Path(sys.argv[2]), Path(sys.argv[3]))}")
        print("\n".join(log))
        raise SystemExit(0)
    if which[0] == "placements":
        # py -3 weekly_deck_update.py placements <built Impulse deck> <output deck>: activations + chosen photos only
        prs = Presentation(sys.argv[2])
        for slide in prs.slides:
            if any("Total Activations" in s.text_frame.text for s in slide.shapes if s.has_text_frame):
                update_activations(slide, json.loads(PLACEMENTS_FILE.read_text(encoding="utf-8")))
                set_collage(slide, chosen_photos(WEEK))
        prs.save(sys.argv[3])
        print("\n".join(log + [f"  saved {sys.argv[3]}"]))
        raise SystemExit(0)
    for name in which:
        log.append(f"== {name}")
        path = impulse() if name == "impulse" else grocery()
        log.append(f"  saved {path}")
    print("\n".join(log))
