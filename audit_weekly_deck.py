"""Audit this week's native scorecard decks against last week's, before they go out.

Usage: py -3 audit_weekly_deck.py [week] [--root <folder holding Wnn sub-folders>] [--dashboard]
       (default: the week in weekly_deck_update.py, and the real Weeklies folder; --dashboard also checks every
       Distribution figure against the dashboard, which must be open in Power BI Desktop)

For each deck (Impulse, Grocery) it writes to decks/audit_w<week>/:
  * report.txt: every formatting change (runs merged, font size or colour changed), every text change, chart structure
    changes, and data checks: weeks before last week unchanged, this week added, each wk-on-wk callout equal to its
    chart's last two points and coloured in the deck's own colours, table % Diff colours matching their sign, and on
    product charts last year's dotted line (no markers or labels) with 'YoY' beside wk-on-wk equal to its chart;
  * <deck>_diff_sheet.png: this week's pages with every changed pixel against last week's PDF tinted magenta, when both
    PDFs exist.
"""
from __future__ import annotations

import difflib
import re
import sys
from pathlib import Path

from lxml import etree
from pptx import Presentation

import weekly_deck_update as u

A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
DECKS = {"Impulse": ("Client_Impulse_Scorecard_W{w}.pptx", u.IMPULSE_PALETTE),
         "Grocery": ("Client_Grocery_Scorecard_W{w}.pptx", u.GROCERY_PALETTE)}
PREVIOUS_NAMES = {"Grocery": ["Client_Grocery_Scorecard_W{w} New.pptx"]}


def clean(xml: str) -> str:
    xml = re.sub(r' xmlns:\w+="[^"]*"', "", xml)
    return re.sub(r' (lang|altLang|dirty|err|smtClean|noProof|spc)="[^"]*"', "", xml)


def run_format(run) -> str:
    rpr = run.find(A + "rPr")
    if rpr is None:
        return "-"
    rpr = etree.fromstring(etree.tostring(rpr))
    for fill in rpr.findall(A + "solidFill"):  # colours are checked separately; here only size, weight and font matter
        rpr.remove(fill)
    return clean(etree.tostring(rpr).decode())


def paragraphs(shape):
    """(text, run formats in order) per non-empty paragraph; repeats of the same format count once, spacer runs not at all."""
    out = []
    for p in shape.text_frame._txBody.findall(A + "p"):
        runs = p.findall(A + "r")
        text = "".join((r.findtext(A + "t") or "") for r in runs)
        if text.strip():
            formats = []
            for r in runs:
                if (r.findtext(A + "t") or "").strip() and (not formats or formats[-1] != run_format(r)):
                    formats.append(run_format(r))
            out.append((text, formats))
    return out


def chart_skeleton(chart) -> list[str]:
    root = etree.fromstring(etree.tostring(chart._chartSpace))
    for ser in [s for s in root.iter(C + "ser") if series_name(s) == u.LY_NAME]:
        ser.getparent().remove(ser)  # last year's dotted line is checked on its own (last_year_problems)
    for tx in root.iter(C + "tx"):
        if tx.getparent() is not None and etree.QName(tx.getparent()).localname == "ser":
            tx.getparent().remove(tx)  # series names don't show (no legends)
    for bound in [el for el in root.iter(C + "min", C + "max") if etree.QName(el.getparent()).localname == "scaling"]:
        bound.getparent().remove(bound)  # axis ranges legitimately widen with new points; reported by axis_changes()
    for label in root.iter(C + "dLbl"):  # typed 'latest week' labels move to the new last point each week
        for child in [c for c in label if etree.QName(c).localname in ("idx", "layout", "dLblPos")]:
            label.remove(child)
        for text in label.iter(A + "t"):
            text.text = "#"
    for el in root.iter():
        if not isinstance(el.tag, str):
            continue
        name = etree.QName(el).localname
        if name in ("v", "f"):
            el.text = "#"
        if name == "pt":
            el.set("idx", "#")
        if name in ("ptCount", "uniqueId", "axId", "crossAx", "min", "max") and el.get("val") is not None:
            el.set("val", "#")
    return [l for l in etree.tostring(root, pretty_print=True).decode().splitlines() if not re.search(r"<c:(pt|v)\b|</c:pt>", l)]


C = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"


def series_name(ser) -> str:
    value = ser.find(f"{C}tx/{C}strRef/{C}strCache/{C}pt/{C}v")
    return value.text if value is not None and value.text else ""


def last_year(chart) -> dict[str, float] | None:
    for plot in chart.plots:
        for series in plot.series:
            if series.name == u.LY_NAME:
                return dict(zip((str(c) for c in plot.categories), series.values))
    return None


def last_year_problems(chart, tag: str, report: list[str]) -> int:
    """Last year's series on a product trend chart must stay a faint dotted line with no markers or labels."""
    for plot in chart.plots:
        for series in plot.series:
            if series.name != u.LY_NAME:
                continue
            ser = series._element
            dash = ser.find(f"{C}spPr/{A}ln/{A}prstDash")
            marker = ser.find(f"{C}marker/{C}symbol")
            hidden = ser.find(f"{C}dLbls/{C}delete")
            if dash is None or dash.get("val") != "sysDot" or marker is None or marker.get("val") != "none" \
                    or hidden is None or hidden.get("val") != "1":
                report.append(f"{tag} PROBLEM {u.LY_NAME} line is not a plain dotted line (dash, markers or labels)")
                return 1
    return 0


def points(chart) -> dict[str, float]:
    plot = chart.plots[0]
    return dict(zip((str(c) for c in plot.categories), plot.series[0].values))


def colour(run) -> str | None:
    try:
        return str(run.font.color.rgb) if run.font.color and run.font.color.type is not None else None
    except AttributeError:
        return None


GREENS = {"00C878", "00C864", "00C875", "36B37E"}
REDS = {"FF0033", "E3051F", "F73648", "DC3232"}


def arrow_colours(paragraph, where: str, report: list[str]) -> int:
    """An up arrow must never be red and a down arrow never green (both decks' own shades)."""
    for run in paragraph.runs:
        text, rgb = run.text.strip(), colour(run)
        if text.startswith("▲") and rgb not in GREENS or text.startswith("▼") and rgb not in REDS:
            report.append(f"{where} PROBLEM '{text[:40]}' coloured {rgb}")
            return 1
    return 0


def eposfeed_problems(slide, n: int, report: list[str]) -> int:
    """Eposfeed: the YTD box must name the chart's last week and total its 2026 line; the YoY callout must equal the
    2026 line's total less the 2025 line's."""
    if not any(s.has_text_frame and "Eposfeed" in s.text_frame.text for s in slide.shapes):
        return 0
    charts = [s.chart for s in slide.shapes if s.has_chart]
    top = charts[-1]
    lines = {series.name: [v or 0 for v in series.values] for plot in top.plots for series in plot.series if series.name in (str(u.YEAR), u.LY_NAME)}
    last = str(list(top.plots[0].categories)[-1])
    problems = 0
    ytd_texts = []
    for rel in top.part.rels.values():
        if rel.reltype.endswith("/chartUserShapes"):
            root = rel.target_part._element if hasattr(rel.target_part, "_element") else etree.fromstring(rel.target_part.blob)
            ytd_texts = [t.text or "" for t in root.iter(A + "t")]
    box = " ".join(ytd_texts)
    total = sum(lines.get(str(u.YEAR), []))
    if f"{last})" not in box or f"{total:,.0f}" not in box:
        report.append(f"[s{n}] PROBLEM Eposfeed YTD box '{box.strip()}' but chart ends {last}, 2026 total {total:,.0f}"); problems += 1
    callout = next((s for s in slide.shapes if s.has_text_frame and "YoY" in s.text_frame.text), None)
    delta = total - sum(lines.get(u.LY_NAME, []))
    if callout is not None and f"{delta:+,.0f}" not in callout.text_frame.text:
        report.append(f"[s{n}] PROBLEM Eposfeed callout '{callout.text_frame.text.strip()}' but lines give {delta:+,.0f}"); problems += 1
    return problems


def dashboard_problems(deck: str, prs, week: int, report: list[str]) -> int:
    """Every Distribution figure must equal the dashboard's (agreed 12 Oct 2026): chart points for last week and this
    week, the summary tiers, the region boxes and the brand table. Needs the dashboard open in Power BI Desktop."""
    import dashboard_source

    channel = "Convenience" if deck == "Impulse" else "Grocery"
    rows = dashboard_source.rows(channel, [week - 1, week])
    rows["pct"] = (100 * rows["value"]).map(u.r1)
    want = {}
    for r in rows.itertuples():
        name = r.tier if r.chart_group == "distribution_tier_trend" else r.sku if r.chart_group == "distribution_sku" else None
        if name is not None:
            want[(r.fascia if isinstance(r.fascia, str) else None, u.key(name), r.period.split()[0])] = r.pct
    problems = checked = 0
    fascia = None
    for n, slide in enumerate(prs.slides, 1):
        text = " ".join(s.text_frame.text for s in slide.shapes if s.has_text_frame)
        if deck == "Grocery" and text.strip().startswith(("RetailerA", "RetailerE")):
            fascia = "RETAILER_A" if text.strip().startswith("RetailerA") else "RETAILER_E"
        title = u.slide_title(slide)
        if title.startswith("BRANDD"):
            continue
        for chart, label, _ in u.chart_layout(slide):
            name = " ".join(label.text_frame.text.split()) if label is not None else ""
            tier = re.search(r"TIER (\d)", name.upper())
            item = u.key(f"Tier {tier.group(1)}") if tier and name.upper().startswith("TIER") else u.key(name)
            pts = points(chart.chart)
            for w in (f"W{week - 1}", f"W{week}"):
                target = want.get((fascia, item, w))
                if target is None or w not in pts:
                    continue
                checked += 1
                if abs(pts[w] - target) > 0.05:
                    report.append(f"[s{n}] PROBLEM '{name[:40]}' {w} {pts[w]} on the slide, dashboard {target}"); problems += 1
    if deck == "Impulse":
        tiers = {r.tier: r.pct for r in rows[rows.chart_group.eq("distribution_tier_trend") & rows.period.eq(f"W{week} 2026")].itertuples()}
        summary = " ".join(" ".join(s.text_frame.text.split()) for s in list(prs.slides)[1].shapes if s.has_text_frame)
        for tier, pct in tiers.items():
            checked += 1
            if f"{tier}: {pct:.1f}%" not in summary:
                report.append(f"[s2] PROBLEM summary {tier}: dashboard {pct:.1f}% not shown"); problems += 1
        regions = rows[rows.chart_group.eq("distribution_region_snapshot") & rows.period.eq(f"W{week} 2026")]
        region_text = " ".join(" ".join(s.text_frame.text.split()) for s in list(prs.slides)[3].shapes if s.has_text_frame)
        for r in regions.itertuples():
            checked += 1
            if f"{r.region.title()} SOS" not in region_text or f"DIST T1 {r.pct:.1f}%" not in region_text:
                report.append(f"[s4] PROBLEM region {r.region.title()} DIST T1 {r.pct:.1f}% not shown"); problems += 1
        brands = rows[rows.chart_group.eq("distribution_brand") & rows.period.eq(f"W{week} 2026")]
        table = next(s for s in list(prs.slides)[5].shapes if s.has_table).table
        shown = {list(row.cells)[0].text.strip(): [c.text.strip() for c in list(row.cells)[1:3]] for row in list(table.rows)[1:]}
        for r in brands.itertuples():
            if r.product in shown:
                checked += 1
                expect = [f"{r.pct:.1f}%", f"{u.r1(100 * r.lfl_prev_value):.1f}%"]
                if shown[r.product] != expect:
                    report.append(f"[s6] PROBLEM table {r.product} {shown[r.product]}, dashboard {expect}"); problems += 1
    report.append(f"   dashboard parity: {checked} figures checked, {problems} differ")
    return problems


def audit(deck: str, week: int, report: list[str], with_dashboard: bool = False) -> None:
    name, palette = DECKS[deck]
    prev = week - 1
    new_path = u.WEEKLIES / f"W{week}" / name.format(w=week)
    candidates = [u.WEEKLIES / f"W{prev}" / n.format(w=prev) for n in PREVIOUS_NAMES.get(deck, []) + [name]]
    old_path = next(p for p in candidates if p.exists())
    old, new = Presentation(old_path), Presentation(new_path)
    report.append(f"######## {deck}: {old_path.name} ({len(old.slides)} slides) -> {new_path.name} ({len(new.slides)} slides)")
    up, down, flat = palette
    problems = 0
    for n, (so, sn) in enumerate(zip(old.slides, new.slides), 1):
        problems += eposfeed_problems(sn, n, report)
        old_shapes, new_shapes = {s.shape_id: s for s in so.shapes}, {s.shape_id: s for s in sn.shapes}
        added = {i for i in set(new_shapes) - set(old_shapes) if new_shapes[i].name != u.LEGEND_NAME}
        if added or set(old_shapes) - set(new_shapes):
            report.append(f"[s{n}] PROBLEM shapes added {sorted(added)} removed {sorted(set(old_shapes) - set(new_shapes))}")
            problems += 1
        for sid, o in old_shapes.items():
            s = new_shapes.get(sid)
            if s is None:
                continue
            tag = f"[s{n} #{sid} {o.name[:22]}]"
            widened_callout = (s.has_text_frame and "YoY" in s.text_frame.text and s.width == u.CALLOUT_WIDTH
                               and s.left + s.width == o.left + o.width and (o.top, o.height) == (s.top, s.height))
            if (o.left, o.top, o.width, o.height) != (s.left, s.top, s.width, s.height) and not widened_callout:
                report.append(f"{tag} PROBLEM moved or resized"); problems += 1
            if o.has_text_frame:
                po, pn = paragraphs(o), paragraphs(s)
                if [p[0] for p in po] != [p[0] for p in pn]:
                    report.append(f"{tag} text: {' / '.join(p[0] for p in po)[:200]}  ->  {' / '.join(p[0] for p in pn)[:200]}")
                if len(po) != len(pn):
                    report.append(f"{tag} PROBLEM lines {len(po)} -> {len(pn)}"); problems += 1
                for k, (a, b) in enumerate(zip(po, pn)):
                    if a[1] != b[1]:
                        report.append(f"{tag} PROBLEM line {k + 1} formatting {a[1]} -> {b[1]}"[:400]); problems += 1
                for p in s.text_frame.paragraphs:
                    problems += arrow_colours(p, f"{tag} line '{p.text.strip()[:40]}'", report)
            if o.has_chart:
                ko, kn = chart_skeleton(o.chart), chart_skeleton(s.chart)
                diff = [l.strip() for l in difflib.unified_diff(ko, kn, lineterm="", n=0) if not l.startswith(("---", "+++", "@@"))]
                if diff:
                    report.append(f"{tag} PROBLEM chart formatting changed: {' | '.join(diff[:6])}"[:400]); problems += 1
                if "Availability Trend" in u.slide_title(sn):  # product trend slides; not Eposfeed's own solid 2025 line
                    problems += last_year_problems(s.chart, tag, report)
                ranges = [(o.chart.value_axis.minimum_scale, o.chart.value_axis.maximum_scale),
                          (s.chart.value_axis.minimum_scale, s.chart.value_axis.maximum_scale)]
                if ranges[0] != ranges[1]:
                    report.append(f"{tag} axis range {ranges[0]} -> {ranges[1]}")
                before, after = points(o.chart), points(s.chart)
                changed = [w for w, v in before.items() if w != f"W{prev}" and w in after and v is not None
                           and after[w] is not None and abs(v - after[w]) > 0.05]
                if changed and any(sh.has_text_frame and "Eposfeed" in sh.text_frame.text for sh in sn.shapes):
                    report.append(f"{tag} Eposfeed source has revised earlier weeks: {changed[:8]}")  # live source wins
                elif changed:
                    report.append(f"{tag} PROBLEM earlier weeks changed: {changed[:8]}"); problems += 1
                if list(after)[-1:] != [f"W{week}"] and list(before)[-1:] == [f"W{prev}"]:
                    report.append(f"{tag} PROBLEM last point is {list(after)[-1:]} not W{week}"); problems += 1
                if f"W{prev}" in before and f"W{prev}" in after and before[f"W{prev}"] is not None \
                        and abs(before[f"W{prev}"] - after[f"W{prev}"]) > 0.05:
                    report.append(f"{tag} W{prev} restated {before[f'W{prev}']:g} -> {after[f'W{prev}']:g}")
            if o.has_table:
                for r, row in enumerate(list(s.table.rows)[1:], 1):
                    cells = list(row.cells)
                    text = cells[-1].text.strip()
                    if not re.fullmatch(r"[+-]?\d+(\.\d+)?%", text):
                        continue
                    value = float(text.rstrip("%"))
                    want = u.GREEN if value > 0 else u.RED if value < 0 else u.WHITE
                    got = {colour(run) for run in cells[-1].text_frame.paragraphs[0].runs}
                    if got != {want}:
                        report.append(f"{tag} PROBLEM row {r} '{cells[0].text.strip()}' {text} coloured {got}, expected {want}"); problems += 1
        for chart, label, wow_shape in u.chart_layout(sn):
            if wow_shape is None or "wk-on-wk" not in wow_shape.text_frame.text:
                continue
            values = list(points(chart.chart).values())
            if len(values) < 2 or values[-1] is None or values[-2] is None:
                continue
            label_text = " ".join(label.text_frame.text.split())[:40] if label is not None else "?"
            runs = [r for p in wow_shape.text_frame.paragraphs for r in p.runs if r.text.strip()]
            weekly = [r for r in runs if "YoY" not in r.text]
            yearly = [r for r in runs if "YoY" in r.text]
            text, want = u.wow(values[-1], values[-2], palette)
            got_text = " ".join(" ".join(r.text for r in weekly).split())
            got = {colour(r) for r in weekly}
            shown = re.search(r"([+-]?\d+\.\d)%", got_text)
            shown = float(shown.group(1)) if shown else None
            expected = u.change(values[-1], values[-2])
            # Changes are taken on unrounded figures (as the dashboard), so they may differ by 0.1 from the rounded points.
            colour_ok = got == {up if (shown or 0) > 0 else down if (shown or 0) < 0 else flat}
            if shown is None or abs(shown - expected) > 0.1 + 1e-9 or not colour_ok or \
                    (shown > 0) != got_text.startswith("▲") or (shown < 0) != got_text.startswith("▼"):
                report.append(f"[s{n}] PROBLEM callout for '{label_text}': '{got_text}' {got}, chart says '{text}' {want}"); problems += 1
            ly = last_year(chart.chart)
            ly_now = ly.get(f"W{week}") if ly else None
            if ly_now is None:
                if yearly:
                    report.append(f"[s{n}] PROBLEM '{label_text}' shows {yearly[0].text!r} but has no {u.LY_NAME} W{week} point"); problems += 1
                continue
            delta = u.change(values[-1], ly_now)
            expect = f"▲ +{delta:.1f}% YoY" if delta >= 0.1 else f"▼ {delta:.1f}% YoY" if delta <= -0.1 else "0.0% YoY"
            expect_colour = up if delta >= 0.1 else down if delta <= -0.1 else flat
            if len(yearly) != 1 or yearly[0].text.strip() != expect or colour(yearly[0]) != expect_colour:
                report.append(f"[s{n}] PROBLEM YoY for '{label_text}': {[r.text for r in yearly]}, chart says '{expect}' {expect_colour}"); problems += 1
    if with_dashboard:
        problems += dashboard_problems(deck, new, week, report)
    report.append(f"== {deck}: {problems} problem(s)")


def visual(deck: str, week: int, out: Path) -> str | None:
    import numpy as np
    import pymupdf
    from PIL import Image

    name = DECKS[deck][0].replace(".pptx", ".pdf")
    prev = week - 1
    new_pdf = u.WEEKLIES / f"W{week}" / name.format(w=week)
    old_pdf = next((p for p in [u.WEEKLIES / f"W{prev}" / n.replace(".pptx", ".pdf").format(w=prev)
                                for n in PREVIOUS_NAMES.get(deck, []) + [DECKS[deck][0]]] if p.exists()), None)
    if old_pdf is None or not new_pdf.exists():
        return None
    render = lambda path: [Image.frombytes("RGB", (p.width, p.height), p.samples)
                           for p in (page.get_pixmap(dpi=50) for page in pymupdf.open(path))]
    thumbs = []
    for a, b in zip(render(old_pdf), render(new_pdf)):
        x, y = np.asarray(a).astype(int), np.asarray(b).astype(int)
        mask = np.abs(x - y).max(axis=2) > 60
        tinted = y.copy().astype(np.uint8)
        tinted[mask] = (0.35 * tinted[mask] + 0.65 * np.array([255, 0, 255])).astype(np.uint8)
        thumbs.append(Image.fromarray(tinted))
    w, h = thumbs[0].size
    sheet = Image.new("RGB", (5 * w, -(-len(thumbs) // 5) * h), "white")
    for k, im in enumerate(thumbs):
        sheet.paste(im, ((k % 5) * w, (k // 5) * h))
    target = out / f"{deck}_diff_sheet.png"
    sheet.save(target)
    return str(target)


if __name__ == "__main__":
    args = sys.argv[1:]
    if "--root" in args:  # audit copies elsewhere (e.g. while the real decks are open in PowerPoint)
        u.WEEKLIES = Path(args.pop(args.index("--root") + 1))
        args.remove("--root")
    with_dashboard = "--dashboard" in args  # also check every Distribution figure against the open dashboard
    args = [a for a in args if a != "--dashboard"]
    week = int(args[0]) if args else u.WEEK
    out = u.HERE / f"audit_w{week}"
    out.mkdir(exist_ok=True)
    report: list[str] = []
    for deck in DECKS:
        audit(deck, week, report, with_dashboard)
        sheet = visual(deck, week, out)
        if sheet:
            report.append(f"   visual diff: {sheet}")
    (out / "report.txt").write_text("\n".join(report), encoding="utf-8")
    print("\n".join(line for line in report if "PROBLEM" in line or line.startswith(("==", "####", "   visual", "   dashboard"))))
