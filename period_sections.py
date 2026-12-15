"""The period Impulse badge decks: a master period wrap-up, then separate decks per retailer group. A banner can sit under a group umbrella, a wholesaler can have its own section, and a small group needs no report of its own:

  1. WHS: All WHS (RetailerB, RetailerC and Bannerf, with any other store of the WHS buying group), RetailerB, RetailerC,
     Bannerf;
  2. RetailerD: All RetailerD (RetailerD, which is Bannerj, Bannerg, Bannerm, Bannerk, BANNERQ and Bannero, with Fresh), then Bannerj on its own (Bannerj alone,
     not Bannerg: 9 November 2026). RetailerD excl. Bannerj was dropped ("an ALL of RetailerD, then a bannerj breakout separate, not RetailerD - Bannerj").

The master is period_deck_update.impulse(): P10's total layout rolled forward, its RetailerD headline and the matching slide on Bannerj,
Bannerm, Bannerk, Bannerg, BANNERQ and Bannero ("Bannero is RetailerD", ; from 30 October to 12 November 2026
they left Bannero out, and P11's master was published that way). Bannerl, Independents, Bannerh, bannere and any other store
outside the two decks are in the master's Impulse totals only (logged). The sections filter on the badge, as the master's
headline slides do; All WHS also takes the WHS buying group's other stores (P11: one RETAIL-badged RetailerC).

A section is laid out as Grocery's RetailerA and RetailerE (9 November 2026): a divider; "Distribution By Period – <section>"
(the brand averages of its product charts, as the master's table, with a footnote naming an umbrella's badges); every
product trend slide ("Energy – RetailerB", ...); and its BRANDD slide from the Off Licence figures for the same badges
(fetch_brandd.py). RetailerB and RetailerC copy the master's fascia slides, which keep their periods as published; All
WHS, Bannerf, All RetailerD and Bannerj are drawn from brandd_series.json for each period's last week as the figures stand at
the build (Bannerj and Bannerf from 11 November 2026). A section table's BRANDD row is its group's mean at the period end.
The decks are made afresh from the master every period and their charts read from the dashboard back to P1 2025: no
badge figure was published before P11, so there is nothing to keep.
Called from period_deck_update.py with that module (p), so its helpers and log are shared.
"""
from __future__ import annotations

import copy
import json
import re
from dataclasses import dataclass
from pathlib import Path

import pandas as pd
from pptx import Presentation
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from pptx.parts.chart import ChartPart
from pptx.util import Pt


@dataclass(frozen=True)
class Section:
    title: str              # the divider
    short: str              # in slide titles: "Energy – RetailerB"
    filter: str             # DAX filter on the visits
    brandd: str | None    # its group in the Off Licence figures (brandd_series.json), if it has one
    note: str = ""          # first words of its table's footnote: an umbrella's badges


BADGE, GROUP = "'dim_Visits'[Badge]", "'dim_Visits'[Buying Group]"
WHS_BADGES = ("RETAILERB", "RETAILERC")
RetailerD_BADGES = ("BANNERJ", "BANNERM", "BANNERK", "BANNERG", "BANNERQ", "BANNERO")   # "Bannero is RetailerD"
# Under the decks' umbrellas: Bannerf in WHS; Bannero (RetailerD itself since 12 November) and
# Fresh in RetailerD. Each badge is listed once, so no store counts twice.
WHS_ALL_BADGES = WHS_BADGES + ("BANNERF",)
RetailerD_ALL_BADGES = RetailerD_BADGES + ("FRESH",)


def _set(values) -> str:
    return "{ " + ", ".join(f'"{v}"' for v in values) + " }"


def _badges(*values) -> str:
    return f"TREATAS ( {_set(values)}, {BADGE} )"


def _stores(condition: str) -> str:
    return f"FILTER ( ALL ( {GROUP}, {BADGE} ), {condition} )"


IN_WHS = f"( {GROUP} = \"WHS\" || {BADGE} IN {_set(WHS_ALL_BADGES)} )"
IN_RetailerD = f"{BADGE} IN {_set(RetailerD_ALL_BADGES)}"
OUTSIDE = f"NOT ( {IN_WHS} || {IN_RetailerD} )"   # in neither deck: the master's Impulse totals only
DIVIDER = "Section Divider"     # name of the divider's title shape: how a sectioned deck is recognised
DASH = " – "


def _period_filters(p) -> str:
    return (f"TREATAS ( {{ {p.config.YEAR * 100 + p.PERIOD} }}, 'dim_Calendar'[Client PeriodnYear] ), "
            "TREATAS ( { \"IMPULSE\" }, 'dim_Visits'[Channel] ), TREATAS ( { \"Latest As Of\" }, 'Visit Scope'[Scope] )")


def deck_sections() -> dict[str, list[Section]]:
    """The two badge decks and their sections, in order."""
    return {"WHS": [Section("All WHS", "WHS", _stores(IN_WHS), "WHS ALL", "All WHS = RetailerB, RetailerC and Bannerf."),
                     Section("RetailerB", "RetailerB", _badges("RETAILERB"), "RETAILERB"),
                     Section("RetailerC", "RetailerC", _badges("RETAILERC"), "RETAILERC"),
                     Section("Bannerf", "Bannerf", _badges("BANNERF"), "BANNERF")],
            "RetailerD": [Section("All RetailerD", "RetailerD", _badges(*RetailerD_ALL_BADGES), "RetailerD ALL",
                            "All RetailerD = Bannerj, Bannerg, Bannerm, Bannerk, BANNERQ, Bannero and Fresh."),
                    Section("Bannerj", "Bannerj", _badges("BANNERJ"), "BANNERJ")]}


def store_split(p, decks: dict[str, list[Section]]) -> dict[str, int]:
    """Impulse stores audited this period in every section, in neither deck, and in Impulse as a whole (a store audited
    under two badges in the period counts in both). Stores in neither deck (Bannerl, Independents, Bannerh, bannere, ...:
    no Generics deck from 11 November 2026) are in the master's Impulse totals only, logged by buying group."""
    columns = [("Impulse", None), ("Neither deck", _stores(OUTSIDE))] + [(s.title, s.filter) for sections in decks.values() for s in sections]
    query = "EVALUATE ROW ( " + ", ".join(
        f"\"{name}\", CALCULATE ( [# Stores Audited], {_period_filters(p)}{', ' + f if f else ''} )" for name, f in columns) + " )"
    frame = p.ds.dax(p.ds.desktop_port(), query)
    counts = {name: int(float(value or 0)) for (name, _), value in zip(columns, frame.iloc[0])}
    totals = {name: counts[sections[0].title] for name, sections in decks.items()}
    p.log.append(f"  Stores audited P{p.PERIOD}: " + ", ".join(f"{n} {c:,}" for n, c in totals.items())
                 + f", neither deck {counts['Neither deck']:,} (master only); Impulse {counts['Impulse']:,}")
    for name, sections in decks.items():
        p.log.append(f"  {name}: " + ", ".join(f"{s.title} {counts[s.title]:,}" for s in sections))
    rest = p.ds.dax(p.ds.desktop_port(), f"EVALUATE SUMMARIZECOLUMNS ( {GROUP}, {_period_filters(p)}, {_stores(OUTSIDE)}, "
                                         "\"Stores\", [# Stores Audited] )")
    rest.columns = ["group", "stores"]
    rest["stores"] = pd.to_numeric(rest["stores"], errors="coerce").fillna(0).astype(int)
    rest = rest[rest["stores"] > 0].sort_values("stores", ascending=False)
    p.log.append("  Neither deck (master only): " + (", ".join(f"{str(g).strip().title() or 'No group'} {n:,}"
                                                              for g, n in zip(rest["group"], rest["stores"])) or "none"))
    held = sum(totals.values()) + counts["Neither deck"]
    if held != counts["Impulse"]:
        p.log.append(f"  ! the decks and the rest hold {held - counts['Impulse']:+} stores against Impulse "
                     "(stores audited under two badges in the period count in both)")
    return counts


# --- dashboard ------------------------------------------------------------------------------------------------------------

def history(p, section: Section | None) -> pd.DataFrame:
    """Every product's % Availability (the dashboard's period view) for every period of last year and this year to date,
    for one section (None: Impulse as a whole). Columns as the dashboard rows: sku, period ("P10 2026"), pct, fascia."""
    port = p.ds.desktop_port()
    frames = []
    for year, last in ((p.config.YEAR - 1, 13), (p.config.YEAR, p.PERIOD)):
        keys = ", ".join(str(year * 100 + n) for n in range(1, last + 1))
        filters = (f"TREATAS ( {{ {keys} }}, 'dim_Calendar'[Client PeriodnYear] ), TREATAS ( {{ \"IMPULSE\" }}, 'dim_Visits'[Channel] ), "
                   "TREATAS ( { \"Latest As Of\" }, 'Visit Scope'[Scope] )")
        if section is not None:
            filters += ", " + section.filter
        frame = p.ds.dax(port, "EVALUATE SUMMARIZECOLUMNS ( 'dim_Calendar'[Client PeriodnYear], 'dim_Products'[Products], "
                               f"{filters}, \"Pct\", [% Availability] )")
        frame.columns = [c.split("[")[-1].rstrip("]") for c in frame.columns]
        frame["Pct"] = pd.to_numeric(frame["Pct"], errors="coerce")
        frame = frame.dropna(subset=["Pct"])
        key = pd.to_numeric(frame["Client PeriodnYear"]).astype(int)
        frames.append(pd.DataFrame({"chart_group": "distribution_sku", "sku": frame["Products"],
                                    "period": [f"P{k % 100} {k // 100}" for k in key], "pct": 100 * frame["Pct"],
                                    "fascia": None}))
    return pd.concat(frames, ignore_index=True)


# --- slide plumbing -------------------------------------------------------------------------------------------------------

def _remap(element, rid_map: dict[str, str]) -> None:
    for node in element.iter():
        for attr in (qn("r:embed"), qn("r:id"), qn("r:link"), qn("r:pict")):
            value = node.get(attr)
            if value in rid_map:
                node.set(attr, rid_map[value])


def _clone_chart(chart_part, slide_part) -> str:
    """A copy of a chart (its own chart part and embedded workbook), related to slide_part; returns the new rId."""
    package = slide_part.package
    element = copy.deepcopy(chart_part._element)
    external = element.find(qn("c:externalData"))
    if external is not None:
        element.remove(external)
    from lxml import etree
    blob = etree.tostring(element, xml_declaration=True, encoding="UTF-8", standalone=True)
    new = ChartPart.load(package.next_partname(ChartPart.partname_template), chart_part.content_type, package, blob)
    rid = slide_part.relate_to(new, RT.CHART)    # related first, so the next part name sees it
    workbook = chart_part.chart_workbook.xlsx_part
    if workbook is not None:
        new.chart_workbook.update_from_xlsx_blob(workbook.blob)
    return rid


def duplicate_slide(prs, source):
    """A copy of `source` at the end of the deck, with its own charts; pictures are shared."""
    new = prs.slides.add_slide(source.slide_layout)
    for shape in list(new.shapes):
        shape._element.getparent().remove(shape._element)
    rid_map = {}
    for rid, rel in source.part.rels.items():
        if rel.reltype in (RT.SLIDE_LAYOUT, RT.NOTES_SLIDE):
            continue
        if rel.is_external:
            rid_map[rid] = new.part.relate_to(rel.target_ref, rel.reltype, is_external=True)
        elif rel.reltype == RT.CHART:
            rid_map[rid] = _clone_chart(rel.target_part, new.part)
        else:
            rid_map[rid] = new.part.relate_to(rel.target_part, rel.reltype)
    tree = new.shapes._spTree
    for element in source.shapes._spTree.iterchildren():
        if element.tag in (qn("p:nvGrpSpPr"), qn("p:grpSpPr")):
            continue
        clone = copy.deepcopy(element)
        _remap(clone, rid_map)
        tree.append(clone)
    background = source._element.cSld.find(qn("p:bg"))
    if background is not None:
        clone = copy.deepcopy(background)
        _remap(clone, rid_map)
        new._element.cSld.insert(0, clone)
    return new


def move_slide(prs, slide, index: int) -> None:
    ids = prs.slides._sldIdLst
    element = next(s for s in ids if prs.part.related_part(s.rId) is slide.part)
    ids.remove(element)
    ids.insert(index, element)


def delete_slide(prs, slide) -> None:
    ids = prs.slides._sldIdLst
    element = next(s for s in ids if prs.part.related_part(s.rId) is slide.part)
    ids.remove(element)
    prs.part.rels.pop(element.rId)


# --- dividers -------------------------------------------------------------------------------------------------------------

def divider_kit(grocery_path) -> dict:
    """The Grocery deck's badge divider ("RetailerA Stores"): its layout's full-slide picture, Agency logo and colour stripe, and
    the slide's own CLIENT logo, with their positions, to draw the same divider in the Impulse deck (which lacks that layout)."""
    from pptx import Presentation

    grocery = Presentation(grocery_path)
    slide = next(s for s in grocery.slides if s.slide_layout.name == "1_Title Slide")
    kit = {"pictures": [], "groups": [], "title": None}
    for shape in slide.slide_layout.shapes:
        if shape.shape_type == 13:   # picture
            kit["pictures"].append((shape.image.blob, shape.left, shape.top, shape.width, shape.height))
        elif shape.shape_type == 6:  # group: the coloured stripe along the bottom
            kit["groups"].append(copy.deepcopy(shape._element))
    for shape in slide.shapes:
        if shape.shape_type == 13:
            kit["pictures"].append((shape.image.blob, shape.left, shape.top, shape.width, shape.height))
        elif shape.is_placeholder and shape.has_text_frame:
            kit["title"] = (shape.left, shape.top, shape.width, shape.height)
    return kit


def add_divider(prs, title: str, kit: dict):
    """A badge divider at the end of the deck, drawn as the Grocery deck's."""
    import io

    layout = next(l for l in prs.slide_layouts if l.name == "Services Slide")
    slide = prs.slides.add_slide(layout)
    for shape in list(slide.shapes):
        shape._element.getparent().remove(shape._element)
    for blob, left, top, width, height in kit["pictures"]:
        slide.shapes.add_picture(io.BytesIO(blob), left, top, width, height)
    for group in kit["groups"]:
        slide.shapes._spTree.append(copy.deepcopy(group))
    left, top, width, height = kit["title"]
    box = slide.shapes.add_textbox(left, top, width, height)
    box.name = DIVIDER
    frame = box.text_frame
    frame.word_wrap = True
    frame.vertical_anchor = MSO_ANCHOR.BOTTOM
    paragraph = frame.paragraphs[0]
    paragraph.alignment = PP_ALIGN.CENTER
    run = paragraph.add_run()
    run.text = title
    run.font.size, run.font.bold = Pt(54), True
    rpr = run._r.get_or_add_rPr()
    fill = rpr.makeelement(qn("a:solidFill"), {})
    fill.append(fill.makeelement(qn("a:schemeClr"), {"val": "bg1"}))
    rpr.append(fill)
    latin = rpr.makeelement(qn("a:latin"), {"typeface": "+mj-lt"})
    rpr.append(latin)
    return slide


def divider_title(slide) -> str | None:
    shape = next((s for s in slide.shapes if s.name == DIVIDER and s.has_text_frame), None)
    return shape.text_frame.text.strip() if shape is not None else None


def is_sectioned(prs) -> bool:
    return any(divider_title(s) for s in prs.slides)


# --- titles ---------------------------------------------------------------------------------------------------------------

def _title_shape(p, slide):
    shapes = sorted((s for s in slide.shapes if s.has_text_frame and s.text_frame.text.strip()), key=lambda s: s.top)
    return next((s for s in shapes if p.brand_of(" ".join(s.text_frame.text.split()))), None)


def _set_title(p, slide, text: str) -> None:
    shape = _title_shape(p, slide)
    paragraph = shape.text_frame.paragraphs[0]
    p.u.set_paragraph(paragraph, text)
    for extra in shape.text_frame.paragraphs[1:]:
        extra._p.getparent().remove(extra._p)


def _base(title: str) -> str:
    """'Energy Availability Trend' -> 'Energy'; 'BRANDD RetailerC' -> 'BRANDD'; 'Sport / Brandc' stays."""
    text = " ".join(title.split()).replace(" Availability Trend", "")
    if text.upper().startswith("BRANDD"):
        return "BRANDD"
    return text.split(DASH)[0].strip()


# --- building the decks ---------------------------------------------------------------------------------------------------

def _has_period_charts(p, slide) -> bool:
    """A product trend slide: a chart whose categories are periods ("P10 26"). The fascia Headlines slides name brands
    ("Brandb P&PF") but have no charts; the Space Trend's categories have no year."""
    for chart, _, _ in p.layout(slide):
        cats = [str(c) for c in chart.chart.plots[0].categories]
        if cats and re.match(r"P\d+ \d\d", cats[-1]):
            return True
    return False


def group_deck(p, master: Path, name: str, sections: list[Section], kit: dict):
    """A badge deck from the master: its cover (retitled), then per section a divider, a copy of the Distribution By Period
    table, a copy of every total product slide and its BRANDD slide, then the master's end slide. The rest is left out."""
    prs = Presentation(master)
    slides = list(prs.slides)
    cover = slides[0]
    end = next((s for s in slides[::-1] if "End slide" in s.slide_layout.name), None)
    table_slide = next(s for s in slides if any(sh.has_table for sh in s.shapes)
                       and any(sh.has_text_frame and sh.text_frame.text.strip().startswith("Distribution By Period") for sh in s.shapes))
    products = [s for s in slides if p.slide_brand(s)[1] not in (None, "BRANDD") and _has_period_charts(p, s)]
    brandd = {g: s for s in slides if p.slide_brand(s)[1] == "BRANDD" and _has_period_charts(p, s)
                for g in ("RETAILERC", "RETAILERB", "RetailerD") if g.lower() in p.slide_brand(s)[0].lower().replace(" ", "")}
    made = []
    for section in sections:   # every new slide is added before any is deleted, so no slide part name is used twice
        made += [add_divider(prs, section.title, kit), duplicate_slide(prs, table_slide)]
        _set_title_text(made[-1], "Distribution By Period", f"Distribution By Period{DASH}{section.short}")
        for source in products:
            made.append(duplicate_slide(prs, source))
            _set_title(p, made[-1], f"{_base(p.slide_brand(source)[0])}{DASH}{section.short}")
        if section.brandd:
            made.append(duplicate_slide(prs, brandd.get(section.brandd, brandd["RETAILERB"])))
            _set_title(p, made[-1], f"BRANDD{DASH}{section.short}")
            if section.brandd not in brandd:
                _brandd_from_series(p, made[-1], section.brandd)
    for slide in slides:
        if slide is not cover and slide is not end:
            delete_slide(prs, slide)
    for index, slide in enumerate(made, start=1):
        move_slide(prs, slide, index)
    p.u.set_lines(p.u.shape_by_id(cover, 2), [f"{name} Period Scorecard – P{p.PERIOD}"])
    p.log.append(f"  {name}: {len(sections)} sections of {len(products)} product slides each")
    return prs


def _series(p) -> dict:
    """The Off Licence BRANDD figures by group and week (fetch_brandd.py)."""
    return json.loads((p.HERE / "brandd_series.json").read_text(encoding="utf-8"))


def _brandd_from_series(p, slide, group: str) -> None:
    """A BRANDD slide for a group the master has none for (All WHS, Bannerf, All RetailerD, Bannerj): each period on the charts at
    the Off Licence figures for the period's last week, as the fascia slides were given theirs, period by period; with its
    period-on-period callouts."""
    series = _series(p)[group]
    ends = {f"P{q['number']} {q['year'] % 100}": f"W{q['end'].isocalendar()[1]}" for q in p.config.client_periods()
            if q["year"] == p.config.YEAR}
    shown = []
    for chart, label, callout in p.layout(slide):
        cats = [str(c) for c in chart.chart.plots[0].categories]
        flavour = next(f for f in p.BRANDD_FLAVOURS if f.lower() in label.text_frame.text.lower())
        values = [p.u.r1(series[ends[c]][flavour]) if ends.get(c) in series else None for c in cats]
        p.u.replace_chart(chart.chart, cats, values)
        now, before = values[-1], values[-2] if len(values) > 1 else None
        if callout is not None:
            if now is not None and before is not None:
                message, colour = p.pop_text(now, before, p.IMPULSE_PALETTE)
                p.u.set_lines(callout, [message], [colour])
            else:
                p.u.set_lines(callout, [""])
        shown.append(f"{flavour.title()} {now} ({p.PREV_LABEL} {before})")
    p.log.append(f"  BRANDD {group} from the Off Licence figures: " + ", ".join(shown))


def _set_title_text(slide, starts: str, text: str) -> None:
    shape = next(s for s in slide.shapes if s.has_text_frame and s.text_frame.text.strip().startswith(starts))
    shape.text_frame.paragraphs[0].runs[0].text = text
    for run in shape.text_frame.paragraphs[0].runs[1:]:
        run.text = ""


# --- figures (every period) -----------------------------------------------------------------------------------------------

def section_of_slides(prs, p, sections: list[Section]) -> dict[int, Section | None]:
    """slide number (1-based) -> its section, for a divider and the slides after it up to the first one that is neither a
    table nor a product or BRANDD slide (the end slide)."""
    by_title = {s.title: s for s in sections}
    out, current = {}, None
    for n, slide in enumerate(prs.slides, 1):
        title = divider_title(slide)
        if title:
            current = by_title.get(title)
        elif current is not None and not any(sh.has_table for sh in slide.shapes) and not _has_period_charts(p, slide):
            current = None
        out[n] = current
    return out


def fill(prs, p, sections: list[Section]) -> None:
    """Every section's product charts from the dashboard (all periods, back to P1 2025), their period-on-period callouts,
    then its Distribution By Period table and movers line, from its own charts."""
    slide_sections = section_of_slides(prs, p, sections)
    histories = {s.title: history(p, s) for s in sections}
    palette = p.IMPULSE_PALETTE
    for n, slide in enumerate(prs.slides, 1):
        section = slide_sections.get(n)
        title, brand = p.slide_brand(slide)
        if section is None or brand in (None, "BRANDD"):
            continue
        rows = histories[section.title]
        for chart, label, callout in p.layout(slide):
            cats = [str(c) for c in chart.chart.plots[0].categories]
            if not cats or not re.match(r"P\d+ \d\d", cats[-1]):
                continue
            if p.LABEL not in cats:
                cats.append(p.LABEL)
            name = " ".join(label.text_frame.text.split()) if label is not None else ""
            product = p.PRODUCTS.get((brand, p.u.key(name)))
            old = dict(zip((str(c) for c in chart.chart.plots[0].categories), chart.chart.plots[0].series[0].values))
            values = []
            for cat in cats:
                value = p.product_value(rows, product, None, p.deck_period(cat)) if product else None
                # a launch's earlier periods are 0 on the charts (the total charts' convention), not gaps
                values.append(p.u.r1(value) if value is not None else (0.0 if old.get(cat) == 0 else None))
            p.u.replace_chart(chart.chart, cats, values)
            now, before = dict(zip(cats, values)).get(p.LABEL), dict(zip(cats, values)).get(p.PREV_LABEL)
            if callout is not None:
                if now is not None and before:
                    message, colour = p.pop_text(now, before, palette)
                    p.u.set_lines(callout, [message], [colour])
                else:
                    p.u.set_lines(callout, [""])
            if now is None:
                p.log.append(f"  ! {section.short}: no {p.LABEL} figure for '{name}'")
    # tables, from each section's own charts: P11 and last period average every product charted (as the overall table);
    # year on year is like for like, the products audited in both years (the dashboard's history starts in 2026 for the
    # 2026 launches, so last year's average would otherwise cover fewer products than this year's; 9 November 2026)
    values: dict[tuple, list[dict]] = {}
    for n, slide in enumerate(prs.slides, 1):
        section = slide_sections.get(n)
        _, brand = p.slide_brand(slide)
        if section is None or brand is None or not _has_period_charts(p, slide):
            continue
        for chart, _, _ in p.layout(slide):
            plot = chart.chart.plots[0]
            values.setdefault((section.title, brand), []).append(dict(zip((str(c) for c in plot.categories), plot.series[0].values)))
    for n, slide in enumerate(prs.slides, 1):
        section = slide_sections.get(n)
        if section is None:
            continue
        _widen_title(p, slide)
        if not any(sh.has_table for sh in slide.shapes):
            continue
        table = next(sh for sh in slide.shapes if sh.has_table).table
        _section_brandd_rows(table, section)
        moves = _section_table(p, table, section, values, palette)
        _movers(p, slide, moves)
        _footnote(slide, " ".join(filter(None, (section.note, "Year on year compares the products audited in both years."))))
        p.log.append(f"  {section.short} table: " + ", ".join(f"{name} {p.u.r1(v)} ({pop:+.1f})" for name, v, pop in moves))


ROW_BRANDS = {"BRAND_X": "BRAND_X", "ENERGY": "ENERGY", "BRANDB": "BRANDB", "SPORT": "SPORT", "ZERO": "ZERO",
              "4 PACKS": "4PACKS", "BRANDD": "BRANDD"}


def _avg(items: list) -> float | None:
    return sum(items) / len(items) if items else None


def _section_table(p, table, section: Section, values: dict, palette) -> list[tuple[str, float, float]]:
    """Category | this period | SPLY | % Diff YoY | last period | % Diff PoP for one section, from its charts: this and last
    period average every product with a figure; SPLY and year on year use the products with a figure in both years."""
    moves = []
    for row in list(table.rows)[1:]:
        cells = list(row.cells)
        name = cells[0].text.strip()
        if ROW_BRANDS.get(name.upper()) == "BRANDD" and section.brandd:
            # the master's BRANDD rows' figure (period_deck_update.brandd_rows): the flavours' mean at each period's end,
            # as the weeklies; left out of the movers line, as the master leaves it
            series = _series(p)
            current, previous = (p.brandd_mean(series, section.brandd, w) for w in (p.u.WEEK, p.PREV_PERIOD_END_WEEK))
            pop = p.shown_change(current, previous)
            for cell, text in zip(cells[1:5], (f"{p.u.r1(current):.1f}", "—", "—", f"{p.u.r1(previous):.1f}")):
                p.set_cell(cell, text)
            p.set_cell(cells[5], f"{p.u.arrow(pop)} {pop:+.1f}%", p.colour(palette, pop))
            p.log.append(f"  {section.short} table row BRANDD: {p.u.r1(current)} ({pop:+.1f})")
            continue
        charts = values.get((section.title, ROW_BRANDS.get(name.upper())), [])
        now = [c[p.LABEL] for c in charts if c.get(p.LABEL) is not None]
        before = [c[p.PREV_LABEL] for c in charts if c.get(p.PREV_LABEL)]
        both = [(c[p.LABEL], c[p.SPLY_LABEL]) for c in charts if c.get(p.LABEL) is not None and c.get(p.SPLY_LABEL)]
        current, previous = _avg(now), _avg(before)
        if current is None:
            for cell in cells[1:]:
                p.set_cell(cell, p.TBC, palette[2])
            p.log.append(f"  ! {section.short} table row '{name}': {p.TBC}")
            continue
        fmt = lambda v: f"{p.u.r1(v):.1f}"  # noqa: E731
        p.set_cell(cells[1], fmt(current))
        if both:
            last_year = _avg([b for _, b in both])
            yoy = p.shown_change(_avg([a for a, _ in both]), last_year)
            p.set_cell(cells[2], fmt(last_year))
            p.set_cell(cells[3], f"{yoy:+.1f}%", p.colour(palette, yoy))
        else:
            p.set_cell(cells[2], "—")
            p.set_cell(cells[3], "—")
        if previous is None:
            p.set_cell(cells[4], "—")
            p.set_cell(cells[5], "—")
            continue
        pop = p.shown_change(current, previous)
        p.set_cell(cells[4], fmt(previous))
        p.set_cell(cells[5], f"{p.u.arrow(pop)} {pop:+.1f}%", p.colour(palette, pop))
        moves.append((name, current, pop))
    return moves


def _widen_title(p, slide) -> None:
    """Section titles ("Distribution By Period – RetailerB", "Sport / Brandc – Bannerf") need more than the layout's
    4.9 inches: widen to 8 inches (the period-on-period callouts start at 9.3), keeping the layout's position (a
    placeholder with no position of its own would otherwise move to the slide's top-left corner)."""
    for shape in slide.shapes:
        if shape.has_text_frame and DASH in shape.text_frame.text and shape.top < 914400 * 1.2 and shape.width < 914400 * 8:
            left, top, height = shape.left, shape.top, shape.height
            shape.left, shape.top, shape.width, shape.height = left, top, 914400 * 8, height


def _footnote(slide, text: str) -> None:
    """A small grey note under the table (once)."""
    if any(s.name == "Section Footnote" for s in slide.shapes):
        return
    box = slide.shapes.add_textbox(int(914400 * 0.88), int(914400 * 7.06), int(914400 * 11.58), int(914400 * 0.25))
    box.name = "Section Footnote"
    run = box.text_frame.paragraphs[0].add_run()
    run.text = text
    run.font.size = Pt(9)
    from pptx.dml.color import RGBColor
    run.font.color.rgb = RGBColor.from_string("A9B4C2")


def _section_brandd_rows(table, section: Section) -> None:
    """The master table's "BRANDD (WHS)" / "BRANDD (RetailerD)" rows -> one "BRANDD" row for a section with a BRANDD slide (from its
    charts, as the other rows), none for the others."""
    rows = [r for r in table.rows if r.cells[0].text.strip().upper().startswith("BRANDD")]
    if not rows:
        return
    height = sum(r.height for r in table.rows)
    keep = rows[0] if section.brandd else None
    for row in rows:
        if row is keep:
            keep.cells[0].text_frame.paragraphs[0].runs[0].text = "BRANDD"
            for run in keep.cells[0].text_frame.paragraphs[0].runs[1:]:
                run.text = ""
        else:
            row._tr.getparent().remove(row._tr)
    remaining = list(table.rows)
    for row in remaining:
        row.height = height // len(remaining)


def _movers(p, slide, moves) -> None:
    box = next((s for s in slide.shapes if s.has_text_frame and s.name.startswith("Callout Movers")), None)
    if box is None or not moves:
        return
    best, worst = max(moves, key=lambda m: m[2]), min(moves, key=lambda m: m[2])
    runs = box.text_frame.paragraphs[0].runs
    if len(runs) >= 5:
        runs[0].text = f"▲ {best[0]} climbs to {p.u.r1(best[1]):.1f}% ({best[2]:+.1f}"
        runs[2].text = f"▼ {worst[0]} down at "
        runs[3].text = f"{p.u.r1(worst[1]):.1f}% ({worst[2]:+.1f}"


# --- the two decks --------------------------------------------------------------------------------------------------------

def build(p, master: Path, grocery_deck: Path) -> list[Path]:
    """The WHS and RetailerD decks beside this period's master (Client-Impulse-<deck>-P<n>.pptx), their dividers drawn as last
    period's Grocery deck's."""
    decks = deck_sections()
    store_split(p, decks)
    kit = divider_kit(grocery_deck)
    saved = []
    for name, sections in decks.items():
        prs = group_deck(p, master, name, sections, kit)
        fill(prs, p, sections)
        target = master.with_name(f"Client-Impulse-{name}-P{p.PERIOD}.pptx")
        prs.save(target)
        p.log.append(f"  {name} deck: {len(prs.slides)} slides ({', '.join(s.title for s in sections)}), saved {target.name}")
        saved.append(target)
    return saved
