#!/usr/bin/env python3
"""
CSV Comparison Tool
Compares two CSV files by joining on po_razin_id and highlights differences in Excel.

Usage:
    python csv_comparison.py <file1.csv> <file2.csv> [output.xlsx]
"""

import csv
import sys
from collections import defaultdict
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font
from openpyxl.utils import get_column_letter


def read_csv_data(file_path, id_column='po_razin_id'):
    """Read CSV file and return header and data dictionary keyed by ID."""
    data = {}
    with open(file_path, 'r', encoding='utf-8') as f:
        reader = csv.reader(f)
        header = next(reader)

        # Find ID column index
        try:
            id_idx = header.index(id_column)
        except ValueError:
            id_idx = 0  # Default to first column if not found

        for row in reader:
            if row and len(row) > id_idx:
                po_id = row[id_idx]
                # Keep first occurrence only (deduplication)
                if po_id not in data:
                    data[po_id] = row

    return header, data


def analyze_comparison(data1, data2, header1, header2):
    """Analyze differences between two datasets."""
    common_ids = set(data1.keys()) & set(data2.keys())
    only_file1 = set(data1.keys()) - set(data2.keys())
    only_file2 = set(data2.keys()) - set(data1.keys())

    # Compare columns (use shorter header length)
    max_cols = min(len(header1), len(header2))
    differences = defaultdict(int)
    rows_with_diffs = 0

    for po_id in common_ids:
        row1 = data1[po_id]
        row2 = data2[po_id]

        row_has_diff = False
        for col_idx in range(max_cols):
            val1 = row1[col_idx] if col_idx < len(row1) else ''
            val2 = row2[col_idx] if col_idx < len(row2) else ''

            if val1 != val2:
                col_name = header2[col_idx] if col_idx < len(header2) else f"Column_{col_idx}"
                differences[col_name] += 1
                row_has_diff = True

        if row_has_diff:
            rows_with_diffs += 1

    return {
        'common_ids': common_ids,
        'only_file1': only_file1,
        'only_file2': only_file2,
        'rows_with_diffs': rows_with_diffs,
        'differences': differences,
        'max_cols': max_cols
    }


def create_comparison_excel(data1, data2, header1, header2, analysis, output_path):
    """Create Excel file with side-by-side comparison and highlighting."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Comparison"

    # Define styles
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF")
    diff_fill = PatternFill(start_color="FFD966", end_color="FFD966", fill_type="solid")
    file1_header_fill = PatternFill(start_color="70AD47", end_color="70AD47", fill_type="solid")
    file2_header_fill = PatternFill(start_color="ED7D31", end_color="ED7D31", fill_type="solid")

    common_ids = sorted(analysis['common_ids'])
    max_cols = analysis['max_cols']

    # Create headers
    ws.cell(1, 1, "po_razin_id").fill = header_fill
    ws.cell(1, 1).font = header_font

    col_num = 2
    for col_idx in range(max_cols):
        col_name = header2[col_idx] if col_idx < len(header2) else f"Column_{col_idx}"

        # File 1 column header
        ws.cell(1, col_num, f"{col_name} (File1)").fill = file1_header_fill
        ws.cell(1, col_num).font = Font(bold=True, color="FFFFFF")
        col_num += 1

        # File 2 column header
        ws.cell(1, col_num, f"{col_name} (File2)").fill = file2_header_fill
        ws.cell(1, col_num).font = Font(bold=True, color="FFFFFF")
        col_num += 1

    # Add data rows
    row_num = 2
    for po_id in common_ids:
        ws.cell(row_num, 1, po_id)

        row1 = data1[po_id]
        row2 = data2[po_id]

        col_num = 2
        for col_idx in range(max_cols):
            val1 = row1[col_idx] if col_idx < len(row1) else ''
            val2 = row2[col_idx] if col_idx < len(row2) else ''

            # File 1 value
            cell1 = ws.cell(row_num, col_num, val1)
            col_num += 1

            # File 2 value
            cell2 = ws.cell(row_num, col_num, val2)
            col_num += 1

            # Highlight if different
            if val1 != val2:
                cell1.fill = diff_fill
                cell2.fill = diff_fill

        row_num += 1

    # Adjust column widths
    ws.column_dimensions['A'].width = 25
    for col in range(2, col_num):
        ws.column_dimensions[get_column_letter(col)].width = 20

    # Freeze first row and first column
    ws.freeze_panes = 'B2'

    # Save workbook
    wb.save(output_path)


def print_summary(analysis, file1_path, file2_path, output_path):
    """Print summary of comparison results."""
    print("=" * 70)
    print("CSV COMPARISON SUMMARY")
    print("=" * 70)
    print(f"\nFile 1: {file1_path}")
    print(f"File 2: {file2_path}")
    print(f"\nJoin Statistics:")
    print(f"  - Common IDs (can be joined): {len(analysis['common_ids'])}")
    print(f"  - IDs only in File 1: {len(analysis['only_file1'])}")
    print(f"  - IDs only in File 2: {len(analysis['only_file2'])}")

    if analysis['only_file2']:
        print(f"\n  IDs only in File 2: {sorted(list(analysis['only_file2']))[:5]}")
        if len(analysis['only_file2']) > 5:
            print(f"    ... and {len(analysis['only_file2']) - 5} more")

    total_joined = len(analysis['common_ids'])
    rows_with_diffs = analysis['rows_with_diffs']
    rows_matching = total_joined - rows_with_diffs

    print(f"\nComparison Results (first {analysis['max_cols']} columns):")
    print(f"  - Rows with differences: {rows_with_diffs} ({rows_with_diffs/total_joined*100:.1f}%)")
    print(f"  - Matching rows: {rows_matching} ({rows_matching/total_joined*100:.1f}%)")
    print(f"  - Total cell differences: {sum(analysis['differences'].values())}")

    if analysis['differences']:
        print(f"\nTop columns with differences:")
        sorted_diffs = sorted(analysis['differences'].items(), key=lambda x: x[1], reverse=True)
        for col, count in sorted_diffs[:10]:
            print(f"  - {col}: {count} differences")

    print(f"\n{'=' * 70}")
    print(f"Excel file created: {output_path}")
    print(f"  - {total_joined} rows")
    print(f"  - {analysis['max_cols'] * 2 + 1} columns")
    print(f"  - Differences highlighted in yellow")
    print(f"{'=' * 70}")


def main():
    """Main function to run the comparison."""
    if len(sys.argv) < 3:
        print("Usage: python csv_comparison.py <file1.csv> <file2.csv> [output.xlsx]")
        print("\nExample:")
        print("  python csv_comparison.py query1.csv query2.csv comparison.xlsx")
        sys.exit(1)

    file1_path = sys.argv[1]
    file2_path = sys.argv[2]
    output_path = sys.argv[3] if len(sys.argv) > 3 else "comparison_result.xlsx"

    try:
        # Read CSV files
        print("Reading CSV files...")
        header1, data1 = read_csv_data(file1_path)
        header2, data2 = read_csv_data(file2_path)

        print(f"File 1: {len(data1)} unique rows (after deduplication)")
        print(f"File 2: {len(data2)} unique rows")

        # Analyze differences
        print("\nAnalyzing differences...")
        analysis = analyze_comparison(data1, data2, header1, header2)

        # Create Excel file
        print("\nCreating Excel file...")
        create_comparison_excel(data1, data2, header1, header2, analysis, output_path)

        # Print summary
        print_summary(analysis, file1_path, file2_path, output_path)

    except FileNotFoundError as e:
        print(f"Error: File not found - {e}")
        sys.exit(1)
    except Exception as e:
        print(f"Error: {e}")
        import traceback
        traceback.print_exc()
        sys.exit(1)


if __name__ == "__main__":
    main()
