#!/usr/bin/env python3
"""
csv_to_report.py
Simple CSV -> Excel report with summary (for client delivery).
Usage: python csv_to_report.py input.csv output.xlsx
"""
import sys
import pandas as pd

def make_report(csv_path, xlsx_path):
    df = pd.read_csv(csv_path)
    # Basic sanity checks
    if df.empty:
        raise SystemExit("Input CSV is empty.")

    # Example numeric summary: detect numeric columns
    numeric_cols = df.select_dtypes(include='number').columns.tolist()

    # Create summary dataframe
    summary = []
    for col in numeric_cols:
        summary.append({
            'column': col,
            'count': int(df[col].count()),
            'mean': float(df[col].mean()),
            'sum': float(df[col].sum()),
            'min': float(df[col].min()),
            'max': float(df[col].max())
        })
    summary_df = pd.DataFrame(summary)

    # Write to Excel with two sheets
    with pd.ExcelWriter(xlsx_path, engine='openpyxl') as writer:
        df.to_excel(writer, sheet_name='raw_data', index=False)
        summary_df.to_excel(writer, sheet_name='summary', index=False)

    print(f"Report written to {xlsx_path}")

if __name__ == "__main__":
    if len(sys.argv) != 3:
        print("Usage: python csv_to_report.py input.csv output.xlsx")
        sys.exit(1)
    make_report(sys.argv[1], sys.argv[2])
