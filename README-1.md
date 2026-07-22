# Data Cleaner + Auto Report Generator

A Python tool that takes a messy CSV/Excel file and turns it into:
- A cleaned CSV (duplicates removed, missing values handled, columns standardized)
- A summary Excel report with stats and an auto-generated chart

Built as a freelance-ready portfolio project for data cleaning and reporting gigs.

## Features

- Accepts `.csv`, `.xlsx`, or `.xls` input
- Standardizes column names (lowercase, no spaces)
- Strips extra whitespace from text fields
- Removes exact duplicate rows
- Fills missing numeric values with the column median
- Fills missing text values with `"unknown"`
- Generates a 2-sheet Excel report:
  - **Cleaned Data** — the full cleaned dataset
  - **Summary** — row/column counts, per-column stats, and a bar chart

## Installation

```bash
git clone https://github.com/<your-username>/data-cleaner-report.git
cd data-cleaner-report
pip install -r requirements.txt
```

## Usage

```bash
python data_cleaner.py --input sample_data/messy_data.csv --output cleaned_output
```

This produces:
- `cleaned_output_cleaned.csv`
- `cleaned_output_report.xlsx`

## Example

Input (`sample_data/messy_data.csv`) has duplicate rows, blank prices, and inconsistent
spacing in headers. After running the script, you get a deduplicated CSV and an Excel
report with summary stats and a chart — ready to hand to a client.

## Tech stack

- Python
- pandas
- openpyxl

## Possible extensions

- Support for multiple input files at once
- Config file for custom cleaning rules (e.g. which columns to dedupe on)
- PDF report export
- Command-line flag to choose fill strategy (median / mean / drop)

---

Built by Mohit — open to freelance work on data cleaning, automation, and reporting projects.
