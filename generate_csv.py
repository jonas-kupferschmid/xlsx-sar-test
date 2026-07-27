#!/usr/bin/env python3
"""Write high-volume download series → data/downloads.csv."""

from __future__ import annotations

import argparse
import csv
from pathlib import Path

ROOT = Path(__file__).resolve().parent
DEFAULT_OUT = ROOT / "data" / "downloads.csv"

# Week of 2030-03-03 — PyPI-scale daily downloads
ROWS = [
    {
        "date": "2030-03-03",
        "day": "Mon",
        "downloads": 4120,
        "channel": "PyPI",
        "note": "Quiet Monday for a change",
    },
    {
        "date": "2030-03-04",
        "day": "Tue",
        "downloads": 5280,
        "channel": "PyPI",
        "note": "Tutorial landed",
    },
    {
        "date": "2030-03-05",
        "day": "Wed",
        "downloads": 6710,
        "channel": "PyPI",
        "note": "Peak — SO answer aged well",
    },
    {
        "date": "2030-03-06",
        "day": "Thu",
        "downloads": 5890,
        "channel": "PyPI",
        "note": "Steady enterprise clones",
    },
    {
        "date": "2030-03-07",
        "day": "Fri",
        "downloads": 6100,
        "channel": "PyPI",
        "note": "Friday deploy energy",
    },
    {
        "date": "2030-03-08",
        "day": "Sat",
        "downloads": 3550,
        "channel": "PyPI",
        "note": "Weekend bots included",
    },
    {
        "date": "2030-03-09",
        "day": "Sun",
        "downloads": 2980,
        "channel": "PyPI",
        "note": "Rest day (relatively)",
    },
]

FIELDNAMES = ["date", "day", "downloads", "channel", "note"]


def write_csv(path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=FIELDNAMES)
        writer.writeheader()
        writer.writerows(ROWS)
    total = sum(r["downloads"] for r in ROWS)
    print(f"Wrote {len(ROWS)} rows → {path} (sum downloads={total:,})")


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("-o", "--output", type=Path, default=DEFAULT_OUT)
    args = parser.parse_args()
    write_csv(args.output)


if __name__ == "__main__":
    main()
