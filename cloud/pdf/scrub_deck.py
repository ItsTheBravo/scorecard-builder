"""Make a copy of a deck with no client data, for testing how another program renders it (cloud/pdf/fixtures).

Keeps every slide, layout, style, chart type and font. Changes: every digit in slide, chart and drawing text becomes a
random digit; every chart value becomes a random value within its series' range; the charts' embedded workbooks are
removed; every raster image becomes flat grey at the same pixel size; the author fields are cleared. Check the copy's
remaining words before it goes anywhere: names in the deck's own text (a slide that lists people, say) stay as they are.

Made 13 November 2026 to test LibreOffice's PDFs on GitHub's machine against PowerPoint's (W45's Grocery deck).

Usage: py -3 cloud\\pdf\\scrub_deck.py <in.pptx> <out.pptx>
"""
from __future__ import annotations

import io
import random
import re
import sys
import zipfile

from PIL import Image

RNG = random.Random(13112026)
DIGIT = re.compile(r"\d")
TEXT_RUN = re.compile(r"(<a:t>|<a:t [^>]*>)([^<]*)(</a:t>)")
CACHE_VALUE = re.compile(r"(<c:v>)([^<]*)(</c:v>)")
NUM_CACHE = re.compile(r"<c:numCache>.*?</c:numCache>", re.S)
STR_CACHE = re.compile(r"<c:strCache>.*?</c:strCache>", re.S)
EXTERNAL_DATA = re.compile(r"<c:externalData [^>]*?(?:/>|>.*?</c:externalData>)", re.S)
PACKAGE_REL = re.compile(r'<Relationship [^>]*Type="[^"]*/(?:package|oleObject)"[^>]*/>')
TITLE = re.compile(r"(<vt:lpstr>)([^<]*)(</vt:lpstr>)")
RASTER = (".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff")


def scramble_digits(text: str) -> str:
    return DIGIT.sub(lambda _: str(RNG.randint(0, 9)), text)


def text_runs(xml: str) -> str:
    return TEXT_RUN.sub(lambda m: m.group(1) + scramble_digits(m.group(2)) + m.group(3), xml)


def numbers(block: str) -> str:
    values = []
    for m in CACHE_VALUE.finditer(block):
        try:
            values.append(float(m.group(2)))
        except ValueError:
            pass
    low, high = (min(values), max(values)) if values else (0.0, 1.0)

    def swap(m: re.Match) -> str:
        try:
            float(m.group(2))
        except ValueError:
            return m.group(0)
        return f"{m.group(1)}{RNG.uniform(low, high):.6g}{m.group(3)}"

    return CACHE_VALUE.sub(swap, block)


def chart(xml: str) -> str:
    xml = EXTERNAL_DATA.sub("", xml)
    xml = NUM_CACHE.sub(lambda m: numbers(m.group(0)), xml)
    xml = STR_CACHE.sub(lambda m: CACHE_VALUE.sub(
        lambda v: v.group(1) + scramble_digits(v.group(2)) + v.group(3), m.group(0)), xml)
    return text_runs(xml)


def grey(blob: bytes) -> bytes:
    with Image.open(io.BytesIO(blob)) as img:
        size, fmt = img.size, (img.format or "PNG")
    out = io.BytesIO()
    Image.new("RGB", size, (190, 190, 190)).save(out, format="JPEG" if fmt in ("JPEG", "MPO") else fmt)
    return out.getvalue()


def main(src: str, dst: str) -> None:
    zin = zipfile.ZipFile(src)
    dropped = {n for n in zin.namelist() if n.startswith("ppt/embeddings/")}
    greyed = 0
    with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            name = item.filename
            if name in dropped:
                continue
            data = zin.read(name)
            if re.match(r"ppt/(slides|notesSlides|drawings)/[^/]+\.xml$", name):
                data = text_runs(data.decode("utf-8")).encode("utf-8")
            elif re.match(r"ppt/charts/chart\d+\.xml$", name):
                data = chart(data.decode("utf-8")).encode("utf-8")
            elif re.match(r"ppt/charts/_rels/chart\d+\.xml\.rels$", name):
                data = PACKAGE_REL.sub("", data.decode("utf-8")).encode("utf-8")
            elif name == "[Content_Types].xml":
                text = data.decode("utf-8")
                for part in dropped:
                    text = re.sub(rf'<Override PartName="/{re.escape(part)}"[^>]*/>', "", text)
                data = text.encode("utf-8")
            elif name == "docProps/core.xml":
                text = re.sub(r"(<dc:creator>)[^<]*(</dc:creator>)", r"\1\2", data.decode("utf-8"))
                data = re.sub(r"(<cp:lastModifiedBy>)[^<]*(</cp:lastModifiedBy>)", r"\1\2", text).encode("utf-8")
            elif name == "docProps/app.xml":
                data = TITLE.sub(lambda m: m.group(1) + scramble_digits(m.group(2)) + m.group(3),
                                 data.decode("utf-8")).encode("utf-8")
            elif name.startswith("ppt/media/") and name.lower().endswith(RASTER):
                data = grey(data)
                greyed += 1
            zout.writestr(item, data)
    print(f"wrote {dst}: {len(dropped)} embedded workbooks dropped, {greyed} images greyed")


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
