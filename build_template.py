#!/usr/bin/env python3
"""Generate v1 Weekly Download Report template → input/SaR Test.xlsx.

After generation, open the file in Excel to enrich formatting, then treat
input/SaR Test.xlsx as the source of truth. Re-running this script overwrites it.
"""

from __future__ import annotations

import argparse
from pathlib import Path

from xlsxedit import Workbook

ROOT = Path(__file__).resolve().parent
INPUT_DIR = ROOT / "input"
OUT = INPUT_DIR / "SaR Test.xlsx"

# Demo layout constants — keep in sync with run_demo.py
# Logo in A–B; table/content from C through G.
SHEET = "Downloads"
CSV_AT_CELL = "C10"  # first data row under header at row 9
HEADER_ROW = 9
DATA_START = 10
DATA_END = 16  # 7 days
DOWNLOADS_COL = "E"
TABLE_START_COL = "C"
TABLE_END_COL = "G"
CHART_ANCHOR = "C19"
# twoCellAnchor ``to`` is the cell containing the bottom-right corner (colOff=0
# = left edge of that cell). Use H so the box fills through column G.
CHART_TO_ANCHOR = "H32"


def build_template() -> Workbook:
    wb = Workbook.create()
    ws = wb.rename_worksheet("Sheet1", SHEET)

    # --- Column widths ---
    # A–B: logo bay (~90 px across the merge)
    ws.column_dimensions["A"].width = 7
    ws.column_dimensions["B"].width = 7
    ws.column_dimensions["C"].width = 14  # Date / KPI labels
    ws.column_dimensions["D"].width = 14  # Day / peak / totals
    ws.column_dimensions["E"].width = 14  # Downloads
    ws.column_dimensions["F"].width = 12  # Channel / Health
    ws.column_dimensions["G"].width = 36  # Note

    # --- Header ---
    ws.merge_cells("A1:B2")
    ws["A1"].value = "{logo}"
    ws["A1"].apply_style(
        horizontal_align="center",
        vertical_align="center",
        bg_color="EBF5FB",
    )

    ws.merge_cells("C1:G2")
    ws["C1"].value = "XlsxEdit"
    ws["C1"].apply_style(
        bold=True,
        font_size=22,
        font_color="FFFFFF",
        bg_color="1B4F72",
        horizontal_align="center",
        vertical_align="center",
    )
    ws.row_dimensions[1].height = 36
    ws.row_dimensions[2].height = 36

    ws.merge_cells("C3:G3")
    ws["C3"].value = "Weekly Download Report"
    ws["C3"].apply_style(bold=True, font_size=14, font_color="1B4F72")

    # Typed SAR placeholders must be whole-cell (value_type=date/number)
    ws["C4"].value = "Week of"
    ws["C4"].apply_style(font_size=11, italic=True)
    ws["D4"].value = "{week_start}"
    ws["D4"].apply_style(font_size=11, italic=True)
    ws["E4"].value = "Prepared by"
    ws["E4"].apply_style(font_size=11, italic=True)
    ws["F4"].value = "{author}"
    ws["F4"].apply_style(font_size=11, italic=True)

    # --- KPI strip ---
    ws["C6"].value = "Downloads today"
    ws["D6"].value = "Peak day"
    ws["E6"].value = "PyPI version"
    ws["F6"].value = "Health"
    for col in ("C", "D", "E", "F"):
        ws[f"{col}6"].apply_style(bold=True, font_size=10, font_color="566573", bg_color="EBF5FB")

    ws["C7"].value = "{downloads_today}"
    ws["D7"].value = "{peak_day}"
    ws["E7"].value = "{version}"
    ws["F7"].value = "{health}"
    for col in ("C", "D", "E", "F"):
        ws[f"{col}7"].apply_style(bold=True, font_size=14, horizontal_align="center")
    ws["C7"].apply_number_format("#,##0")
    ws["F7"].apply_number_format("0")

    ws["C8"].value = "7-day total"
    ws["C8"].apply_style(bold=True)
    ws["D8"].formula = f"=SUM({DOWNLOADS_COL}{DATA_START}:{DOWNLOADS_COL}{DATA_END})"
    ws["D8"].apply_number_format("#,##0")
    ws["D8"].apply_style(bold=True, font_size=14, font_color="1B4F72")

    # --- Table header (CSV body starts at C10) ---
    headers = ["Date", "Day", "Downloads", "Channel", "Note"]
    start_idx = ord(TABLE_START_COL)
    for i, h in enumerate(headers):
        cell = ws[f"{chr(start_idx + i)}{HEADER_ROW}"]
        cell.value = h
        cell.apply_style(
            bold=True,
            font_color="FFFFFF",
            bg_color="1B4F72",
            horizontal_align="center",
        )

    for r in range(DATA_START, DATA_END + 1):
        for c in range(5):
            addr = f"{chr(start_idx + c)}{r}"
            if c == 2:  # Downloads column
                ws[addr].value = 0
                ws[addr].apply_number_format("#,##0")
            else:
                ws[addr].value = ""
        if (r - DATA_START) % 2 == 1:
            for c in range(5):
                ws[f"{chr(start_idx + c)}{r}"].apply_style(bg_color="F4F6F7")

    ws.add_table(
        f"{TABLE_START_COL}{HEADER_ROW}:{TABLE_END_COL}{DATA_END}",
        headers,
        name="DailyDownloads",
    )

    ws.add_conditional_formatting(
        "F7",
        operator="greaterThan",
        formula="80",
        bg_color="C6EFCE",
        font_color="006100",
    )
    ws.add_color_scale_formatting(f"{DOWNLOADS_COL}{DATA_START}:{DOWNLOADS_COL}{DATA_END}")

    for r in (17, 18):
        ws.row_dimensions[r].height = 20

    # Chart: Day (D) + Downloads (E); box aligned to table C:G
    ws.add_chart(
        "bar",
        anchor=CHART_ANCHOR,
        to_anchor=CHART_TO_ANCHOR,
        data_range=f"D{HEADER_ROW}:{DOWNLOADS_COL}{DATA_END}",
        title="Downloads by day",
        name="DownloadsChart",
    )

    ws.merge_cells("C34:G34")
    ws["C34"].value = "{notes}"
    ws["C34"].apply_style(italic=True, font_size=10)
    ws.row_dimensions[33].height = 18

    ws["C36"].value = "Docs"
    ws["C36"].hyperlink.url = "https://xlsxedit.jonasruilong.com"
    ws["C36"].hyperlink.display = "xlsxedit docs"
    ws["D36"].value = "SAR + CSV demo · xlsxedit"
    ws["D36"].apply_style(font_size=9, font_color="7F8C8D")

    return wb


def list_placeholders(wb: Workbook) -> list[str]:
    found: set[str] = set()
    for ws in wb.worksheets:
        for cell in ws.iter_cells():
            if cell.has_formula or not cell.is_string:
                continue
            v = cell.value
            if isinstance(v, str) and "{" in v and "}" in v:
                start = 0
                while True:
                    i = v.find("{", start)
                    if i < 0:
                        break
                    j = v.find("}", i)
                    if j < 0:
                        break
                    found.add(v[i : j + 1])
                    start = j + 1
    return sorted(found)


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "-o",
        "--output",
        type=Path,
        default=OUT,
        help=f"output path (default: {OUT})",
    )
    args = parser.parse_args()

    INPUT_DIR.mkdir(parents=True, exist_ok=True)
    wb = build_template()
    args.output.parent.mkdir(parents=True, exist_ok=True)
    wb.save(args.output)

    placeholders = list_placeholders(wb)
    print(f"Saved → {args.output}")
    print(f"Sheet: {SHEET}")
    print(f"CSV insert at_cell: {CSV_AT_CELL} (header row {HEADER_ROW})")
    print(f"Placeholders ({len(placeholders)}):")
    for p in placeholders:
        print(f"  {p}")
    print()
    print("Next: open in Excel to enrich formatting, then run: python run_demo.py")


if __name__ == "__main__":
    main()
