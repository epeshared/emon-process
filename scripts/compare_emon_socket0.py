#!/usr/bin/env python3
"""
EMon comparison tool: compare socket view socket 0 between two EMon Excel files.

Usage:
    python compare_emon_socket0.py <amx_file.xlsx> <avx512_file.xlsx> <label_a> <label_b> <output.xlsx>

Example:
    python compare_emon_socket0.py summary_amx.xlsx summary_avx512.xlsx AMX AVX512 comparison.xlsx
"""

import sys
import pandas as pd
import numpy as np
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import CellIsRule


def compare_emon_socket0(path_a, path_b, label_a, label_b, output_path, sheet='socket view', col_idx=1):
    """
    Compare a specific column from two EMon files.
    
    Args:
        path_a: Path to first EMon Excel file
        path_b: Path to second EMon Excel file
        label_a: Label for first file in output
        label_b: Label for second file in output
        output_path: Path for output Excel
        sheet: Sheet name to compare (default: 'socket view')
        col_idx: Column index for the value column (default: 1 = socket 0)
    """
    df_a = pd.read_excel(path_a, sheet_name=sheet)
    df_b = pd.read_excel(path_b, sheet_name=sheet)

    # Use column position, NOT column name (sample counts differ between runs!)
    a_data = df_a.iloc[:, [0, col_idx]].copy()
    a_data.columns = ['Metric Name', f'{label_a}']

    b_data = df_b.iloc[:, [0, col_idx]].copy()
    b_data.columns = ['Metric Name', f'{label_b}']

    # Use 'left' merge to preserve the original metric order from file A
    merged = pd.merge(a_data, b_data, on='Metric Name', how='left', indicator=True)

    merged[f'Diff ({label_a} - {label_b})'] = merged[f'{label_a}'] - merged[f'{label_b}']

    with np.errstate(divide='ignore', invalid='ignore'):
        ratio = merged[f'{label_a}'] / merged[f'{label_b}']
        ratio = ratio.replace([np.inf, -np.inf], np.nan)
    merged[f'Ratio ({label_a}/{label_b})'] = ratio

    merged['_flag'] = merged.pop('_merge')
    merged.loc[merged['_flag'] == 'both', 'Source'] = 'Both'
    merged.loc[merged['_flag'] == 'left_only', 'Source'] = f'{label_a} only'
    merged.loc[merged['_flag'] == 'right_only', 'Source'] = f'{label_b} only'
    merged.drop(columns=['_flag'], inplace=True)

    # Stats
    both = merged[merged['Source'] == 'Both']
    print(f"Total metrics: {len(merged)}")
    print(f"In both: {len(both)}")
    print(f"{label_a} only: {len(merged[merged['Source']==f'{label_a} only'])}")
    print(f"{label_b} only: {len(merged[merged['Source']==f'{label_b} only'])}")

    # --- Write formatted Excel ---
    wb = Workbook()
    ws = wb.active
    ws.title = f"{label_a} vs {label_b} {sheet}"

    headers = list(merged.columns)
    header_font = Font(bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    center_align = Alignment(horizontal='center', vertical='center')
    thin_border = Border(
        left=Side(style='thin'), right=Side(style='thin'),
        top=Side(style='thin'), bottom=Side(style='thin')
    )

    # Color coding for columns
    col_fills = [
        None,
        PatternFill(start_color="D6E4F0", end_color="D6E4F0", fill_type="solid"),
        PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid"),
        PatternFill(start_color="FCE4EC", end_color="FCE4EC", fill_type="solid"),
        PatternFill(start_color="FFF3E0", end_color="FFF3E0", fill_type="solid"),
        PatternFill(start_color="F3E5F5", end_color="F3E5F5", fill_type="solid"),
    ]
    num_formats = [None, '0.000000', '0.000000', '0.000000', '0.0000', None]
    col_widths = [70, 18, 18, 22, 20, 14]

    for col_idx, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col_idx, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = center_align
        cell.border = thin_border

    for i, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    data_start = 2
    for row_idx, (_, row) in enumerate(merged.iterrows(), data_start):
        for c_idx, val in enumerate(row.tolist(), 1):
            cell = ws.cell(row=row_idx, column=c_idx, value=val)
            cell.border = thin_border
            if c_idx == 1:
                cell.alignment = Alignment(vertical='center', wrap_text=True)
            else:
                cell.alignment = center_align
            if col_fills[c_idx - 1]:
                cell.fill = col_fills[c_idx - 1]
            if num_formats[c_idx - 1] and isinstance(val, (int, float, np.floating)):
                cell.number_format = num_formats[c_idx - 1]

    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(merged) + 1}"

    # Conditional formatting: green if ratio > 1, red if < 1
    ratio_col = 'E'
    ws.conditional_formatting.add(
        f'{ratio_col}{data_start}:{ratio_col}{len(merged)+1}',
        CellIsRule(operator='greaterThan', formula=['1'],
                   fill=PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type='solid'))
    )
    ws.conditional_formatting.add(
        f'{ratio_col}{data_start}:{ratio_col}{len(merged)+1}',
        CellIsRule(operator='lessThan', formula=['1'],
                   fill=PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid'))
    )

    wb.save(output_path)
    print(f"\nSaved: {output_path}")
    return merged


if __name__ == '__main__':
    if len(sys.argv) < 6:
        print(__doc__)
        sys.exit(1)

    path_a, path_b, label_a, label_b, output_path = sys.argv[1:6]
    compare_emon_socket0(path_a, path_b, label_a, label_b, output_path)
