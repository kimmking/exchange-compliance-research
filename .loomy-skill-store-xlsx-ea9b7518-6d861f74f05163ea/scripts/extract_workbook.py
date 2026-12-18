#!/usr/bin/env python3
"""
Extract workbook structure and data from XLSX files using openpyxl.
Replaces the Node.js extract-workbook.mjs script.
"""

import sys
import json
from pathlib import Path
from openpyxl import load_workbook


def extract_workbook_data(xlsx_path):
    """Extract workbook structure and data as JSON."""
    wb = load_workbook(xlsx_path, data_only=False)

    workbook_data = {
        "sheets": [],
        "sheetNames": wb.sheetnames
    }

    for sheet_name in wb.sheetnames:
        sheet = wb[sheet_name]

        sheet_data = {
            "name": sheet_name,
            "maxRow": sheet.max_row,
            "maxColumn": sheet.max_column,
            "data": [],
            "formulas": []
        }

        # Extract data
        for row in sheet.iter_rows(min_row=1, max_row=sheet.max_row,
                                   min_col=1, max_col=sheet.max_column):
            row_data = []
            for cell in row:
                if cell.value is not None:
                    row_data.append(str(cell.value))
                else:
                    row_data.append("")
            sheet_data["data"].append(row_data)

        # Extract formulas
        for row in sheet.iter_rows():
            for cell in row:
                if cell.data_type == 'f':  # Formula
                    sheet_data["formulas"].append({
                        "cell": cell.coordinate,
                        "formula": cell.value
                    })

        workbook_data["sheets"].append(sheet_data)

    return workbook_data


def main():
    if len(sys.argv) < 2:
        print("Usage: python extract_workbook.py <input.xlsx> [output.json]")
        sys.exit(1)

    input_file = Path(sys.argv[1])

    if not input_file.exists():
        print(f"Error: File not found: {input_file}")
        sys.exit(1)

    # Extract workbook data
    workbook_data = extract_workbook_data(input_file)

    # Output to file or stdout
    json_output = json.dumps(workbook_data, ensure_ascii=False, indent=2)

    if len(sys.argv) >= 3:
        output_file = Path(sys.argv[2])
        output_file.write_text(json_output, encoding='utf-8')
        print(f"Workbook data extracted to: {output_file}")
    else:
        print(json_output)


if __name__ == "__main__":
    main()
