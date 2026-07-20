# xlsx-sar-test

YAML-driven search-and-replace for Excel templates using [xlsxedit](https://github.com/jonas-kupferschmid/xlsxedit).

Drop workbooks in `input/`, edit `sar.yaml`, run a script, get filled files in `output/`.

## Setup

```bash
pip install -r requirements.txt
```

## Apply replacements

1. Put `.xlsx` files in `input/`
2. Edit `sar.yaml`:

```yaml
replacements:
  "{text1}": "Text 1"
  "{number1}":
    value: 888
    type: number
  "{logo}":
    file: logo.png
    type: image
```

3. Run:

```bash
python apply_sar.py
```

4. Find filled workbooks in `output/`

## Layout

```text
xlsx-sar-test/
  input/          ← put .xlsx files here
  output/         ← results appear here
  sar.yaml        ← placeholder → value mapping
  apply_sar.py
```
