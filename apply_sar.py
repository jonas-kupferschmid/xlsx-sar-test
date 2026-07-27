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


def load_replacements() -> list[tuple[str, Any, str | None, dict]]:
    """Return (old, new, value_type, extra_kwargs) from sar.yaml."""
    if not SAR_YAML.is_file():
        raise SystemExit(f"missing {SAR_YAML}")
    data = yaml.safe_load(SAR_YAML.read_text(encoding="utf-8"))
    if not data or "replacements" not in data:
        raise SystemExit(f"{SAR_YAML} must contain a 'replacements' mapping")
    reps = data["replacements"]
    if not isinstance(reps, dict) or not reps:
        raise SystemExit(f"{SAR_YAML}: 'replacements' must be a non-empty mapping")

    items: list[tuple[str, Any, str | None, dict]] = []
    for old, spec in reps.items():
        if isinstance(spec, dict):
            value = spec.get("value", spec.get("file"))
            value_type = str(spec.get("type", "text"))
            extra = {
                k: spec[k]
                for k in ("width", "height", "max_width", "max_height")
                if k in spec
            }
            items.append((str(old), value, value_type, extra))
        else:
            items.append((str(old), spec, "text", {}))
    return items


def resolve_image_path(raw: str) -> Path:
    path = Path(raw)
    if path.is_file():
        return path
    for candidate in (ROOT / path, ROOT / path.name, ROOT / "assets" / path.name):
        if candidate.is_file():
            return candidate
    raise FileNotFoundError(f"image not found: {raw}")


def apply_replacements(
    wb: Workbook,
    replacements: list[tuple[str, Any, str | None, dict]],
    *,
    strict: bool = False,
) -> tuple[int, dict[str, int]]:
    """Apply replacements; return (total, counts_by_type). Warn on zero matches."""
    total = 0
    by_type: dict[str, int] = {}
    missing: list[str] = []

    for old, new, value_type, extra in replacements:
        vt = value_type or "text"
        if vt == "text":
            n = wb.replace(old, str(new))
        elif vt == "image":
            try:
                image_path = resolve_image_path(str(new))
            except FileNotFoundError as e:
                print(f"  warn: {e} — skipped {old!r}")
                missing.append(old)
                continue
            n = wb.replace_image(old, image_path)
            if n == 0:
                n = wb.insert_image_at_placeholder(old, image_path, **extra)
        else:
            n = wb.replace(old, new, value_type=vt)

        by_type[vt] = by_type.get(vt, 0) + n
        total += n
        if n == 0:
            missing.append(old)
            print(f"  warn: no matches for {old!r} ({vt})")
        else:
            print(f"  {old!r} → {n} ({vt})")

    if strict and missing:
        raise SystemExit(f"strict: {len(missing)} placeholder(s) unmatched: {missing}")
    return total, by_type


def apply_to_workbook(
    path: Path,
    replacements: list[tuple[str, Any, str | None, dict]],
    *,
    strict: bool = False,
) -> int:
    wb = Workbook.open(path)
    print(f"{path.name}:")
    total, _ = apply_replacements(wb, replacements, strict=strict)
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    wb.save(OUTPUT_DIR / path.name)
    return total


def main() -> None:
    import argparse

    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--strict",
        action="store_true",
        help="exit non-zero if any placeholder had zero matches",
    )
    args = parser.parse_args()

    INPUT_DIR.mkdir(exist_ok=True)
    replacements = load_replacements()

    files = sorted(p for p in INPUT_DIR.iterdir() if p.is_file() and p.suffix.lower() == ".xlsx")
    if not files:
        print(f"no .xlsx files in {INPUT_DIR}")
        print("drop workbooks into input/ and run again")
        return

    grand_total = 0
    for path in files:
        n = apply_to_workbook(path, replacements, strict=args.strict)
        grand_total += n
        print(f"  total: {n}")

    print(f"done: {grand_total} replacements → {OUTPUT_DIR}")


if __name__ == "__main__":
    main()
