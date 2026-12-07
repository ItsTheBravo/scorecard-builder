"""Dump the scorecard app's tidy frame for one channel and one week or period (read-only audit helper).

Usage: py -3 dump_frames.py Convenience "W41 2026" | py -3 dump_frames.py Grocery "P10 2026"
Writes <channel>-<label>.pkl (frame), -diag.json (diagnostics) and prints a compact summary.
"""
from __future__ import annotations

import json
import os
import sys
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from scorecard_config import APP  # noqa: E402

OUT = Path(__file__).resolve().parent / "frames"   # the Scorecard_Builder's frames folder, read by weekly_deck_update.py
sys.path.insert(0, str(APP))
os.chdir(APP)

import pandas as pd  # noqa: E402

import data_layer as dl  # noqa: E402


def main(channel: str, label: str, badges: tuple[str, ...] = (), tag: str = "") -> None:
    OUT.mkdir(exist_ok=True)
    is_period = label.upper().startswith("P")
    config = dl.PowerBIConfig(
        workspace_id="00000000-0000-0000-0000-000000000000",
        core_dataset_id=dl.DEFAULT_CONVENIENCE_DATASET_ID,
        distribution_week_lock_enabled=False,
        reference_profile={"Convenience": "impulse-w37", "Grocery": "grocery-w39"}[channel],
    )
    filters = dl.DashboardFilters(channels=(channel,), badges=badges,
                                  **({"period": (label,)} if is_period else {"week": (label,)}))
    started = time.time()
    frame, diagnostics = dl.load_tidy_dataframe(config, filters=filters)
    stem = f"{channel.lower()}-{label.replace(' ', '')}" + (f"-{tag}" if tag else "")
    frame.to_pickle(OUT / f"{stem}.pkl")
    (OUT / f"{stem}-diag.json").write_text(json.dumps(diagnostics, default=str, indent=1), encoding="utf-8")
    print(f"=== {channel} {label}: {len(frame)} rows in {time.time() - started:.0f}s; anchor {frame.attrs.get('report_anchor')}")
    pd.set_option("display.width", 220)
    pd.set_option("display.max_colwidth", 60)
    keep = [c for c in ("chart_group", "metric", "period", "fascia", "region", "tier", "product", "sku", "value",
                        "lfl_prev_value", "source") if c in frame.columns]
    summary = frame[frame["chart_group"].eq("summary")][keep]
    print(summary.tail(40).to_string(index=False))
    print("chart groups:", frame["chart_group"].value_counts().to_dict())
    issues = [item for item in json.loads(diagnostics.get("Data Diagnostics", "[]")) if item.get("status") != "ok"]
    print(f"Data Status: {diagnostics.get('Data Status')}; {len(issues)} diagnostics not ok")
    for item in issues[:25]:
        print("  -", item.get("status"), "|", item.get("code"), "|", item.get("metric"), "|",
              str(item.get("message", ""))[:200])


if __name__ == "__main__":
    # Optional: badge list ("BANNERJ,BANNERG") and a file tag for fascia cuts.
    main(sys.argv[1], sys.argv[2], tuple(b for b in (sys.argv[3].split(",") if len(sys.argv) > 3 else []) if b),
         sys.argv[4] if len(sys.argv) > 4 else "")
