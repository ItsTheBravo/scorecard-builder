"""Pick the eight install photos for the Impulse Activations slide: writes activation_photos/W<nn>/chosen.txt.

The rule used when the W43 photos were chosen by hand (27 October 2026): the week's new FSDU installs, no RetailerA, no
people, one photo per store, the display clearly in shot. Here, from photos.csv (fetch_placements.py --photos <nn>):
RetailerA left out; photos where OpenCV's YuNet detector finds a face left out; dark or blurred photos left out; photos where
the campaign's display colour (scorecard_settings.toml [photos] display_hue) covers under min_display_share of the frame
left out (on W43 this dropped a fridge photo logged against an FSDU install: 1.6% orange against 3-21% for the units);
then one photo per store, FSDUs first, the display's largest share first. When there aren't eight usable FSDU photos, the
campaign's other displays (stackers, LAMA...) fill the rest (the builder's rule, 9 November 2026). A chosen.txt that
already exists is kept (a hand choice wins).

Usage: py -3 pick_photos.py <week> [--force]     (--force replaces an existing chosen.txt)
"""
from __future__ import annotations

import datetime as dt
import os
import sys
from pathlib import Path

os.environ.setdefault("OPENCV_LOG_LEVEL", "ERROR")
import cv2  # noqa: E402
import numpy as np  # noqa: E402
import pandas as pd  # noqa: E402

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import scorecard_config as config  # noqa: E402

SLOTS = 8
MIN_SHARPNESS = 150   # variance of the Laplacian at 1000 px: only clearly blurred photos; the softest one chosen by hand for W43 scored 234
MIN_BRIGHTNESS = 45
# OpenCV Zoo's YuNet face detector (face_detection_yunet_2023mar.onnx, 232,589 bytes, downloaded 30 Oct 2026): OpenCV 5
# has no Haar cascades.
FACE_MODEL = HERE / "models" / "face_detection_yunet_2023mar.onnx"


def faces(image) -> int:
    height, width = image.shape[:2]
    detector = cv2.FaceDetectorYN.create(str(FACE_MODEL), "", (width, height), 0.8)
    _, found = detector.detect(image)
    return 0 if found is None else len(found)


def score(path: Path) -> dict:
    colour = cv2.imdecode(np.fromfile(str(path), dtype=np.uint8), cv2.IMREAD_COLOR)
    if colour is None:
        return {"ok": False, "why": "unreadable"}
    scale = 1000 / max(colour.shape[:2])
    small = cv2.resize(colour, None, fx=scale, fy=scale, interpolation=cv2.INTER_AREA) if scale < 1 else colour
    grey = cv2.cvtColor(small, cv2.COLOR_BGR2GRAY)
    brightness = float(grey.mean())
    sharpness = float(cv2.Laplacian(grey, cv2.CV_64F).var())
    settings = config.settings().get("photos", {})
    hue = settings.get("display_hue") or []
    if len(hue) == 2:
        hsv = cv2.cvtColor(small, cv2.COLOR_BGR2HSV)
        display = float(((hsv[..., 0] >= hue[0]) & (hsv[..., 0] <= hue[1]) & (hsv[..., 1] >= 120) & (hsv[..., 2] >= 120)).mean())
    else:
        display = None
    result = {"sharpness": sharpness, "display": display}
    found = faces(small)
    if found:
        return {**result, "ok": False, "why": f"{found} face(s)"}
    if brightness < MIN_BRIGHTNESS:
        return {**result, "ok": False, "why": f"dark ({brightness:.0f})"}
    if sharpness < MIN_SHARPNESS:
        return {**result, "ok": False, "why": f"blurred ({sharpness:.0f})"}
    if display is not None and display < float(settings.get("min_display_share", 0.05)):
        return {**result, "ok": False, "why": f"display colour covers {100 * display:.1f}% of the photo"}
    return {**result, "ok": True, "why": ""}


def pick(week: int, force: bool = False) -> tuple[list[str], list[str]]:
    """(the chosen file names, notes). Returns the existing choice untouched unless force."""
    folder = HERE / "activation_photos" / f"W{week}"
    listing = folder / "chosen.txt"
    if listing.exists() and not force:
        names = [line.strip() for line in listing.read_text(encoding="utf-8-sig").splitlines() if line.strip()]
        return names, [f"kept the existing chosen.txt ({len(names)} photos)"]
    catalogue = folder / "photos.csv"
    if not catalogue.exists():
        return [], [f"no photos.csv in {folder}: run fetch_placements.py --photos {week}"]
    try:
        photos = pd.read_csv(catalogue)
    except pd.errors.EmptyDataError:   # no installs with photos that week (W45: the Halloween campaign had ended)
        return [], [f"only 0 usable photos for {SLOTS} slots: no install photos in W{week}, so last week's photos stay"]
    photos = photos[~photos["badge"].fillna("").str.upper().eq("RETAILER_A") & ~photos["store"].fillna("").str.upper().str.contains("RETAILER_A")]
    rows, notes = [], []
    for row in photos.itertuples():
        path = folder / row.file
        if not path.exists():
            continue
        result = score(path)
        if not result["ok"]:
            notes.append(f"left out {row.file} ({row.store}): {result['why']}")
            continue
        kind = str(getattr(row, "type", "FSDU") or "FSDU")   # catalogues before 9 November 2026 held FSDU photos only
        rows.append({"file": row.file, "store": row.store, "sharpness": result["sharpness"], "fsdu": kind.upper().startswith("FSDU"),
                     "display": result["display"] if result["display"] is not None else 0.0})
    candidates = pd.DataFrame(rows, columns=["file", "store", "sharpness", "fsdu", "display"])
    # FSDU photos first; the campaign's other displays (stackers, LAMA...) fill the slots FSDUs can't (9 November 2026)
    order = ["fsdu", "display", "sharpness"]   # then the display's share of the photo (all 0 without a display colour)
    best = candidates.sort_values(order, ascending=False).drop_duplicates("store")
    chosen = best.head(SLOTS)
    if len(chosen) < SLOTS:   # fewer stores than slots: second photos from the same stores
        extra = candidates[~candidates["file"].isin(chosen["file"])].sort_values(order, ascending=False)
        chosen = pd.concat([chosen, extra.head(SLOTS - len(chosen))])
    if len(chosen) < SLOTS:
        notes.append(f"only {len(chosen)} usable photos for {SLOTS} slots: last week's photos stay")
        return [], notes
    names = chosen["file"].tolist()
    listing.write_text("\n".join(names) + "\n", encoding="utf-8")
    (folder / "chosen_by.txt").write_text(
        f"Picked by pick_photos.py on {dt.datetime.now():%d %b %Y %H:%M} from {len(photos)} non-RetailerA photos:\n"
        + "\n".join(f"{r.file}  {r.store}  display {100 * r.display:.1f}%  sharpness {r.sharpness:.0f}" for r in chosen.itertuples())
        + "\n", encoding="utf-8")
    notes.append("picked: " + "; ".join(str(s).split(",")[0].strip().title() for s in chosen["store"])
                 + f" ({int(chosen['fsdu'].sum())} FSDU, {int((~chosen['fsdu'].astype(bool)).sum())} other displays)")
    return names, notes


if __name__ == "__main__":
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    names, notes = pick(int(args[0]), force="--force" in sys.argv)
    print("\n".join(notes))
    print(f"{len(names)} photos: {', '.join(names)}")
