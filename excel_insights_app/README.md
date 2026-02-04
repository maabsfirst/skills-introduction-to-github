# Excel Insights App

This app cleans an Excel dataset, generates charts, and builds a PowerPoint report with key highlights.

## Features
- Removes empty rows/columns and de-duplicates records.
- Drops columns with too many missing values (configurable).
- Produces histograms for numeric columns and bar charts for categorical columns.
- Exports a cleaned Excel file and a PowerPoint report.

## Setup
```bash
python -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

## Usage
```bash
python app.py path/to/input.xlsx --sheet "Sheet1" --output-dir output
```

### Optional arguments
- `--sheet`: Excel sheet name or index.
- `--output-dir`: Directory for cleaned data, charts, and PPTX.
- `--missing-threshold`: Maximum fraction of missing values allowed per column.

## Output
- `output/cleaned_data.xlsx`
- `output/charts/*.png`
- `output/report.pptx`
