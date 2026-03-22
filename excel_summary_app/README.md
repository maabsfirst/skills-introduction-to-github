# Excel Summary App

This small Python app reads an Excel workbook and produces a concise, per-sheet summary.

## What it does

- Counts rows, columns, and total missing values per sheet.
- Lists every column with its data type and missing count.
- Provides numeric statistics (count, mean, std, min, max) for numeric columns.
- Shows top values for non-numeric columns.

## Setup

```bash
python -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

## Usage

```bash
python app.py path/to/workbook.xlsx
```

Save the output to a file:

```bash
python app.py path/to/workbook.xlsx --output summary.txt
```
