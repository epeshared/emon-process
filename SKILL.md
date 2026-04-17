---
name: emon-analysis
description: Analyze, compare, and manipulate Intel EMon (Event Monitor) profiling output Excel files. Covers file structure, metric comparison across runs, and common analysis patterns.
category: data
---

# EMon Analysis Skill

## Overview
Intel EMon (Event Monitor) generates profiling Excel files containing performance metrics at various granularity levels. This skill covers parsing, comparing, and analyzing EMon outputs.

A ready-to-use comparison script is available at `scripts/compare_emon_socket0.py`.

## EMon File Structure

### Sheet Names
EMon files typically contain these sheets (each with a corresponding `details` and `chart` variant):

| Sheet | Description |
|---|---|
| `system view` | Aggregated metrics across all sockets/cores |
| `socket view` | Per-socket metrics (socket 0, socket 1, ...) |
| `core view` | Per-core metrics |
| `thread view` | Per-thread/CPU metrics |

The `details` sheets contain per-sample raw data. The `chart` sheets are usually empty.

### Column Patterns
- **Column A (index 0)**: Metric name, format: `(Metric post processor X.XX) name (sample #1 - #N)`
  - **WARNING**: `N` varies per run (e.g., `#1 - #807` vs `#1 - #1105`), so column names differ between files. Always use column position `iloc[:, 0]` instead of column name.
- **Column B+**: Values (e.g., `socket 0`, `socket 1` in socket view)

## Common Analysis Patterns

### 1. Compare Two EMon Files (Socket View)

The most common use case: compare AMX vs AVX512, or two different configurations.

```python
import pandas as pd
import numpy as np
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import CellIsRule

def compare_emon_socket0(path_a, path_b, label_a, label_b, output_path, sheet='socket view', col_idx=1):
    """Compare a specific column from two EMon files, preserving file A's metric order."""
    df_a = pd.read_excel(path_a, sheet_name=sheet)
    df_b = pd.read_excel(path_b, sheet_name=sheet)

    # Use column position, NOT column name (sample counts differ!)
    a_data = df_a.iloc[:, [0, col_idx]].copy()
    a_data.columns = ['Metric Name', f'{label_a}']

    b_data = df_b.iloc[:, [0, col_idx]].copy()
    b_data.columns = ['Metric Name', f'{label_b}']

    # Use 'left' merge to preserve the original metric order from file A.
    # 'outer' would reorder rows (by hash), breaking the EMon native grouping.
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
    return merged
```

### 2. Write Formatted Comparison Excel

```python
def write_comparison_excel(merged, output_path, label_a, label_b):
    """Write merged comparison data to a formatted Excel file."""
    wb = Workbook()
    ws = wb.active
    ws.title = f"{label_a} vs {label_b}"

    header_font = Font(bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    thin_border = Border(
        left=Side(style='thin'), right=Side(style='thin'),
        top=Side(style='thin'), bottom=Side(style='thin')
    )
    center_align = Alignment(horizontal='center', vertical='center')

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

    headers = list(merged.columns)
    for col_idx, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col_idx, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = center_align
        cell.border = thin_border

    for i, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    for row_idx, (_, row) in enumerate(merged.iterrows(), 2):
        for c_idx, val in enumerate(row.tolist(), 1):
            cell = ws.cell(row=row_idx, column=c_idx, value=val)
            cell.border = thin_border
            cell.alignment = Alignment(vertical='center', wrap_text=True) if c_idx == 1 else center_align
            if col_fills[c_idx - 1]:
                cell.fill = col_fills[c_idx - 1]
            if num_formats[c_idx - 1] and isinstance(val, (int, float, np.floating)):
                cell.number_format = num_formats[c_idx - 1]

    ws.freeze_panes = 'A2'
    last_col = get_column_letter(len(headers))
    ws.auto_filter.ref = f"A1:{last_col}{len(merged) + 1}"

    # Conditional formatting: green if ratio > 1, red if < 1
    ws.conditional_formatting.add(
        f'E2:E{len(merged)+1}',
        CellIsRule(operator='greaterThan', formula=['1'],
                   fill=PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type='solid'))
    )
    ws.conditional_formatting.add(
        f'E2:E{len(merged)+1}',
        CellIsRule(operator='lessThan', formula=['1'],
                   fill=PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid'))
    )

    wb.save(output_path)
```

### 3. Compare System View

```python
def compare_emon_system(path_a, path_b, label_a, label_b, output_path):
    """Compare system view aggregated metrics."""
    df_a = pd.read_excel(path_a, sheet_name='system view')
    df_b = pd.read_excel(path_b, sheet_name='system view')

    a_data = df_a.iloc[:, [0, 1]].copy()  # col 1 = 'aggregated'
    a_data.columns = ['Metric Name', f'{label_a}']

    b_data = df_b.iloc[:, [0, 1]].copy()
    b_data.columns = ['Metric Name', f'{label_b}']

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
    return merged
```

### 4. Compare Core View (specific core)

```python
def compare_emon_core(path_a, path_b, label_a, label_b, output_path, core_index=0):
    """Compare a specific core across two EMon runs."""
    df_a = pd.read_excel(path_a, sheet_name='core view')
    df_b = pd.read_excel(path_b, sheet_name='core view')

    col_idx = 1 + core_index  # col 0 = name, col 1+ = cores
    a_data = df_a.iloc[:, [0, col_idx]].copy()
    b_data = df_b.iloc[:, [0, col_idx]].copy()
    # Same merge pattern as above
```

### 5. Extract Specific Metrics

```python
def extract_metrics(emon_path, metric_patterns, sheet='socket view'):
    """Extract metrics matching patterns from an EMon file."""
    df = pd.read_excel(emon_path, sheet_name=sheet)
    name_col = df.iloc[:, 0]  # Use position, NOT column name

    mask = name_col.str.contains('|'.join(metric_patterns), case=False, na=False)
    return df[mask]

# Example: extract all CPI and frequency metrics
result = extract_metrics('file.xlsx', ['CPI', 'frequency'], sheet='system view')
```

### 6. Batch Compare Multiple Runs

```python
import glob
import os

def batch_compare(base_path, pattern='**/summary_*.xlsx', sheet='socket view'):
    files = sorted(glob.glob(os.path.join(base_path, pattern), recursive=True))
    results = []
    for f in files:
        df = pd.read_excel(f, sheet_name=sheet)
        name = os.path.basename(os.path.dirname(f))
        results.append({'run': name, 'path': f, 'df': df})
    return results
```

### 7. Top-K Metrics by Difference

```python
def top_diff(merged_df, diff_col, k=20):
    """Show top K metrics with largest absolute difference."""
    merged_df['abs_diff'] = merged_df[diff_col].abs()
    top = merged_df.nlargest(k, 'abs_diff')
    return top[['Metric Name', diff_col, 'abs_diff']]
```

## Key Metric Categories

Common EMon metrics to watch:

| Category | Key Metrics |
|---|---|
| Frequency | `CPU operating frequency`, `uncore frequency` |
| IPC/CPI | `CPI`, `core IPC`, `kernel_CPI` |
| Cache | `L1D MPI`, `L2 MPI`, `LLC MPI`, `L2 demand data read hits` |
| Memory | `memory bandwidth read/write/total`, `NUMA %_Reads to remote DRAM` |
| Branch | `branch mispredict ratio` |
| Power | `package power (watts)` |
| Utilization | `CPU utilization %`, `core c6 residency %` |
| TLB | `DTLB load/store MPI`, `ITLB MPI` |
| UPI/Interconnect | `UPI Data transmit BW`, `UPI Transmit utilization` |
| IO | `IO_bandwidth disk or network reads/writes` |

## Pitfalls

1. **Column name mismatch**: The metric name column contains the sample count (`#1 - #807` vs `#1 - #1105`). Always use `df.iloc[:, 0]` to get the name column, never by name string.
2. **Metric order differs**: Different runs may have metrics in different rows. Always merge on `Metric Name`, never assume row alignment.
3. **Preserve original order**: Use `how='left'` merge (preserving reference file order) instead of `how='outer'`. `outer` reorders rows and breaks the native EMon metric grouping.
4. **Zero division**: Ratio calculations can produce inf/nan when denominator is 0. Handle with `np.errstate`.
5. **Large files**: `details` sheets can have 800+ columns and thousands of rows. Consider reading only needed columns.
6. **Empty chart sheets**: `chart *` sheets are typically empty. Skip them.
7. **NaN values**: Some metrics may be NaN for certain runs (e.g., when event mux overflow occurs).
8. **Both files must have matching metrics**: If using `how='left'`, metrics only in file B will be dropped. Check `Source` column to verify.

## Quick Workflow Checklist

1. Identify which view to compare (system / socket / core / thread)
2. Read both files with `pd.read_excel(..., sheet_name='<view> view')`
3. Extract columns by position: `df.iloc[:, [0, <value_col>]]`
4. Merge with `how='left'` on Metric Name (preserves file A order)
5. Compute Diff and Ratio
6. Write formatted output Excel with conditional formatting
7. Review top differences
