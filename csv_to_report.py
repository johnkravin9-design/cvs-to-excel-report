#!/usr/bin/env python3
import csv
import sys
from openpyxl import Workbook
from statistics import mean

def csv_to_excel(input_csv, output_xlsx):
    wb = Workbook()

    # Raw Data sheet
    ws_raw = wb.active
    ws_raw.title = "raw_data"

    with open(input_csv, newline='') as f:
        reader = csv.reader(f)
        headers = next(reader)
        ws_raw.append(headers)
        rows = []
        for row in reader:
            ws_raw.append(row)
            rows.append(row)

    # Summary sheet
    ws_summary = wb.create_sheet("summary")

    numeric_data = {}
    for i, h in enumerate(headers[1:], start=1):
        try:
            values = [float(r[i]) for r in rows if r[i]]
            if values:
                numeric_data[h] = {
                    "total": sum(values),
                    "average": mean(values),
                    "min": min(values),
                    "max": max(values)
                }
        except ValueError:
            continue

    ws_summary.append(["Column", "Total", "Average", "Min", "Max"])
    for col, stats in numeric_data.items():
        ws_summary.append([
            col,
            stats["total"],
            stats["average"],
            stats["min"],
            stats["max"]
        ])

    wb.save(output_xlsx)
    print(f"✅ Report generated: {output_xlsx}")

if __name__ == "__main__":
    if len(sys.argv) != 3:
        print("Usage: csv_to_report.py input.csv output.xlsx")
    else:
        csv_to_excel(sys.argv[1], sys.argv[2])
