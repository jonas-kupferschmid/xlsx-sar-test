#!/usr/bin/env python3
"""Apply placeholder replacements from sar.yaml to all workbooks in input/."""

from __future__ import annotations

from pathlib import Path
from typing import Any

import yaml
from xlsxedit import Workbook

ROOT = Path(__file__).resolve().parent
INPUT_DIR = ROOT / "input"
OUTPUT_DIR = ROOT / "output"
SAR_YAML = ROOT / "sar.yaml"


def load_replacements() -> list[tuple[str, Any, str | None]]:
    if not SAR_YAML.is_file():
        raise SystemExit(f"missing {SAR_YAML}")
    data = yaml.safe_load(SAR_YAML.read_text(encoding="utf-8"))
    if not data or "replacements" not in data:
        raise SystemExit(f"{SAR_YAML} must contain a 'replacements' mapping")
    reps = data["replacements"]
    if not isinstance(reps, dict) or not reps:
        raise SystemExit(f"{SAR_YAML}: 'replacements' must be a non-empty mapping")

    items: list[tuple[str, Any, str | None]] = []
    for old, spec in reps.items():
        if isinstance(spec, dict):
            value = spec.get("value", spec.get("file"))
            value_type = spec.get("type", "text")
            items.append((str(old), value, str(value_type)))
        else:
            items.append((str(old), spec, "text"))
    return items


def resolve_image_path(raw: str) -> Path:
    path = Path(raw)
    if path.is_file():
        return path
    for candidate in (ROOT / path, ROOT / path.name):
        if candidate.is_file():
            return candidate
    raise FileNotFoundError(f"image not found: {raw}")


def apply_to_workbook(path: Path, replacements: list[tuple[str, Any, str | None]]) -> int:
    wb = Workbook.open(path)
    total = 0
    for old, new, value_type in replacements:
        if value_type == "text":
            total += wb.replace(old, str(new))
        elif value_type == "image":
            image_path = resolve_image_path(str(new))
            n = wb.replace_image(old, image_path)
            if n == 0:
                n = wb.insert_image_at_placeholder(old, image_path)
            total += n
        else:
            total += wb.replace(old, new, value_type=value_type)
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    wb.save(OUTPUT_DIR / path.name)
    return total


def main() -> None:
    INPUT_DIR.mkdir(exist_ok=True)
    replacements = load_replacements()

    files = sorted(p for p in INPUT_DIR.iterdir() if p.is_file() and p.suffix.lower() == ".xlsx")
    if not files:
        print(f"no .xlsx files in {INPUT_DIR}")
        print("drop workbooks into input/ and run again")
        return

    grand_total = 0
    for path in files:
        n = apply_to_workbook(path, replacements)
        grand_total += n
        print(f"{path.name}: {n} replacements")

    print(f"done: {grand_total} replacements → {OUTPUT_DIR}")


if __name__ == "__main__":
    main()
