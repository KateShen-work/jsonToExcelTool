# mb-json-tools

Small standalone project for converting JSON (e.g. campaign/mb export data) to Excel.

## Setup

Use either a virtual environment or the bundled `.pip_packages`.

### Option A: Virtual environment (recommended)

```bash
cd mb-json-tools
python3 -m venv .venv
source .venv/bin/activate   # Windows: .venv\Scripts\activate
pip install -r requirements.txt
```

### Option B: Use existing `.pip_packages`

If you have dependencies installed into `.pip_packages` in this repo:

```bash
export PYTHONPATH="$(pwd)/.pip_packages:$PYTHONPATH"
python json_to_excel.py /path/to/file.json
```

## Usage

```bash
# Convert all JSON files in the project root to .xlsx in the same folder
python json_to_excel.py

# Single file: output next to input (e.g. mbjson.xlsx from mbjson.json)
python json_to_excel.py /path/to/mbjson.json

# Single file: explicit output path
python json_to_excel.py /path/to/mbjson.json /path/to/output.xlsx
```

Expects JSON with a top-level `"Data"` array of objects, or a root array of objects. Writes one sheet with headers and conditional formatting (success/error rows).

## Project split

This project was split out from `newsletter-builder-jordan` so the Excel tool and its Python dependencies can be used and versioned separately.
