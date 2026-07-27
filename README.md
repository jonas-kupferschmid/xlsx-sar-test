# xlsx-sar-test

Full demo for [xlsxedit](https://github.com/jonas-kupferschmid/xlsxedit): build a styled **Weekly Download Report** template, then fill it with search-and-replace **and** CSV bulk insert — layout, chart, formulas, and formatting should survive.

![Template and filled report](assets/XlsxEdit-Demo.jpg)

Sample **2030** PyPI-scale download numbers (not live stats).

## Setup

```bash
pip install -r requirements.txt
# monorepo / local xlsxedit:
# pip install -e ../xlsxedit pyyaml
```

## Workflow

```bash
# 1. Generate v1 template (overwrites input/SaR Test.xlsx)
python build_template.py

# 2. Open input/SaR Test.xlsx in Excel — enrich formatting — save
#    Do not re-run build_template.py after this without a backup.

# 3. Sample CSV (2030 series)
python generate_csv.py

# 4. Optional: drop your square site icon at assets/logo.png (demo uses 90×90 px)

# 5. Full demo: SAR (sar.yaml) + CSV → output/
python run_demo.py
```

SAR-only (no CSV):

```bash
python apply_sar.py
```

## Layout constants

Keep these aligned across `build_template.py` and `run_demo.py`:

| Item | Value |
|------|--------|
| Sheet | `Downloads` |
| Table header row | 9 |
| CSV body starts | `C10` (logo in A–B; table C–G) |
| Chart box | `C19` → `H32` (fills through column G) |
| 7-day total formula | `=SUM(E10:E16)` |

## Placeholders (`sar.yaml`)

Header / KPI / notes / `{logo}` only. **Table body comes from CSV**, not SAR.

## Files

```text
xlsx-sar-test/
  assets/logo.png            ← optional brand icon
  assets/XlsxEdit-Demo.jpg   ← hero before/after
  data/downloads.csv         ← daily series
  input/SaR Test.xlsx   ← template (v1 or your Excel edit)
  output/               ← filled demo result
  build_template.py
  generate_csv.py
  run_demo.py           ← main hero path
  apply_sar.py          ← SAR-only helper
  sar.yaml
```

Demo: `python build_template.py` → `python run_demo.py` → compare `input/` and `output/`.
