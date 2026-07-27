#!/usr/bin/env python3
"""Full hero demo: SAR (sar.yaml) + CSV bulk insert → output/SaR Test.xlsx.

Layout constants must match build_template.py (CSV body at C10, sheet Downloads).
"""

from __future__ import annotations

import csv
import sys
from pathlib import Path

from xlsxedit import Workbook

from apply_sar import apply_replacements, load_replacements

ROOT = Path(__file__).resolve().parent
INPUT_XLSX = ROOT / "input" / "SaR Test.xlsx"
OUTPUT_XLSX = ROOT / "output" / "SaR Test.xlsx"
CSV_PATH = ROOT / "data" / "downloads.csv"

SHEET = "Downloads"
CSV_AT_CELL = "C10"
CSV_CLEAR = "C10:G16"


def load_download_rows() -> list[tuple]:
    if not CSV_PATH.is_file():
        raise SystemExit(f"missing {CSV_PATH} — run: python generate_csv.py")
    rows: list[tuple] = []
    with CSV_PATH.open(encoding="utf-8", newline="") as f:
        reader = csv.DictReader(f)
        expected = ["date", "day", "downloads", "channel", "note"]
        if reader.fieldnames is None:
            raise SystemExit(f"{CSV_PATH}: empty CSV")
        missing = [c for c in expected if c not in reader.fieldnames]
        if missing:
            raise SystemExit(f"{CSV_PATH}: missing columns {missing}")
        for row in reader:
            rows.append(
                (
                    row["date"],
                    row["day"],
                    int(row["downloads"]),
                    row["channel"],
                    row["note"],
                )
            )
    if not rows:
        raise SystemExit(f"{CSV_PATH}: no data rows")
    return rows


def main() -> None:
    if not INPUT_XLSX.is_file():
        print(f"missing {INPUT_XLSX}", file=sys.stderr)
        print("Run: python build_template.py", file=sys.stderr)
        raise SystemExit(1)

    rows = load_download_rows()
    replacements = load_replacements()

    print(f"Opening {INPUT_XLSX}")
    wb = Workbook.open(INPUT_XLSX)

    print("SAR:")
    sar_total, by_type = apply_replacements(wb, replacements)
    print(f"  SAR total: {sar_total}  by type: {by_type}")

    print(f"CSV: writing {len(rows)} rows at {CSV_AT_CELL} on sheet {SHEET!r}")
    ws = wb[SHEET]
    written = wb.write_dataframe(
        rows,
        sheet=SHEET,
        at_cell=CSV_AT_CELL,
        header=False,
        mode="overwrite",
        clear_range=CSV_CLEAR,
        row_styles=[
            {},
            {"bg_color": "F4F6F7"},
        ],
        column_styles=[
            {},
            {},
            {"num_format": "#,##0"},
            {},
            {},
        ],
        resize_table=True,
        expand_conditional_formatting=True,
    )
    print(f"  rows written: {written}")

    for r in range(10, 10 + len(rows)):
        ws[f"E{r}"].apply_number_format("#,##0")

    OUTPUT_XLSX.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUTPUT_XLSX)
    print(f"Saved → {OUTPUT_XLSX}")
    print("Open input vs output in Excel for before/after hero screenshots.")


if __name__ == "__main__":
    main()
