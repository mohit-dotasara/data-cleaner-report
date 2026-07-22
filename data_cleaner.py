"""
Data Cleaner + Auto Report Generator
--------------------------------------
Takes a messy CSV or Excel file, cleans it, and produces:
  1. A cleaned version of the data (CSV)
  2. A summary Excel report (stats + charts)

Usage:
    python data_cleaner.py --input sample_data/messy_data.csv --output cleaned_output

Author: Mohit
"""

import argparse
import os
import sys

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Font, PatternFill
from openpyxl.utils.dataframe import dataframe_to_rows


def load_data(input_path: str) -> pd.DataFrame:
    """Load a CSV or Excel file into a DataFrame."""
    ext = os.path.splitext(input_path)[1].lower()
    if ext == ".csv":
        df = pd.read_csv(input_path)
    elif ext in (".xlsx", ".xls"):
        df = pd.read_excel(input_path)
    else:
        raise ValueError(f"Unsupported file type: {ext}. Use .csv or .xlsx")
    return df


def clean_data(df: pd.DataFrame) -> pd.DataFrame:
    """
    Clean the DataFrame:
      - standardize column names (lowercase, no spaces)
      - strip whitespace from string cells
      - drop exact duplicate rows
      - fill missing numeric values with the column median
      - fill missing text values with 'unknown'
    """
    df = df.copy()

    # Standardize column names
    df.columns = [
        str(c).strip().lower().replace(" ", "_") for c in df.columns
    ]

    # Strip whitespace from text columns
    for col in df.select_dtypes(include=["object", "string"]).columns:
        df[col] = df[col].astype(str).str.strip()
        df[col] = df[col].replace({"nan": pd.NA, "": pd.NA})

    # If a "text" column is actually numeric (e.g. a price column with a
    # blank cell), convert it so it gets a median fill instead of "unknown"
    for col in df.select_dtypes(include=["object", "string"]).columns:
        converted = pd.to_numeric(df[col], errors="coerce")
        non_null = df[col].notna()
        if non_null.any() and converted[non_null].notna().all():
            df[col] = converted

    # Drop exact duplicate rows
    before = len(df)
    df = df.drop_duplicates()
    duplicates_removed = before - len(df)

    # Fill missing values
    for col in df.columns:
        if pd.api.types.is_numeric_dtype(df[col]):
            median_val = df[col].median()
            df[col] = df[col].fillna(median_val)
        else:
            df[col] = df[col].fillna("unknown")

    print(f"Removed {duplicates_removed} duplicate row(s).")
    print(f"Final shape: {df.shape[0]} rows x {df.shape[1]} columns")
    return df


def build_report(df: pd.DataFrame, output_path: str):
    """Build a summary Excel report with stats and a bar chart."""
    wb = Workbook()

    # --- Sheet 1: Cleaned Data ---
    ws_data = wb.active
    ws_data.title = "Cleaned Data"
    for row in dataframe_to_rows(df, index=False, header=True):
        ws_data.append(row)

    header_fill = PatternFill(start_color="1F2937", end_color="1F2937", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)
    for cell in ws_data[1]:
        cell.fill = header_fill
        cell.font = header_font

    # Auto-width columns (rough estimate)
    for col_cells in ws_data.columns:
        length = max(len(str(cell.value)) for cell in col_cells)
        ws_data.column_dimensions[col_cells[0].column_letter].width = min(length + 2, 40)

    # --- Sheet 2: Summary Stats ---
    ws_summary = wb.create_sheet("Summary")
    ws_summary.append(["Metric", "Value"])
    ws_summary.append(["Total rows", df.shape[0]])
    ws_summary.append(["Total columns", df.shape[1]])

    numeric_cols = df.select_dtypes(include="number").columns
    row_ptr = 5
    if len(numeric_cols) > 0:
        ws_summary.append([])
        ws_summary.append(["Column", "Mean", "Min", "Max"])
        chart_start_row = ws_summary.max_row + 1
        for col in numeric_cols:
            ws_summary.append([
                col,
                round(df[col].mean(), 2),
                round(df[col].min(), 2),
                round(df[col].max(), 2),
            ])
        chart_end_row = ws_summary.max_row

        # Bar chart of column means
        chart = BarChart()
        chart.title = "Average value by column"
        chart.y_axis.title = "Mean"
        chart.x_axis.title = "Column"
        data_ref = Reference(ws_summary, min_col=2, min_row=chart_start_row - 1, max_row=chart_end_row)
        cats_ref = Reference(ws_summary, min_col=1, min_row=chart_start_row, max_row=chart_end_row)
        chart.add_data(data_ref, titles_from_data=True)
        chart.set_categories(cats_ref)
        ws_summary.add_chart(chart, f"F{chart_start_row}")

    for cell in ws_summary[1]:
        cell.font = Font(bold=True)

    wb.save(output_path)
    print(f"Report saved to: {output_path}")


def main():
    parser = argparse.ArgumentParser(description="Clean a messy CSV/Excel file and generate a summary report.")
    parser.add_argument("--input", required=True, help="Path to the input .csv or .xlsx file")
    parser.add_argument("--output", default="output", help="Output file prefix (default: 'output')")
    args = parser.parse_args()

    if not os.path.exists(args.input):
        print(f"Error: input file not found: {args.input}")
        sys.exit(1)

    print(f"Loading {args.input} ...")
    df = load_data(args.input)

    print("Cleaning data ...")
    cleaned_df = clean_data(df)

    csv_out = f"{args.output}_cleaned.csv"
    cleaned_df.to_csv(csv_out, index=False)
    print(f"Cleaned CSV saved to: {csv_out}")

    xlsx_out = f"{args.output}_report.xlsx"
    build_report(cleaned_df, xlsx_out)


if __name__ == "__main__":
    main()
