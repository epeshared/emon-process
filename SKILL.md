---
name: emon-analysis
description: Analyze, compare, and manipulate Intel EMon (Event Monitor) profiling output Excel files. Covers file structure, metric comparison across runs, TMA analysis, and common analysis patterns.
category: data
---

# EMon Analysis Skill

## Overview
Intel EMon (Event Monitor) generates profiling Excel files containing performance metrics at various granularity levels. This skill covers parsing, comparing, and analyzing EMon outputs.

A ready-to-use comparison script is available at `scripts/compare_emon_socket0.py`.

## Analysis Principles (CRITICAL -- Read First)

These lessons come from a real case where AMX showed 2.7x higher cache miss rates, 12x higher TLB miss rates, and 1.89x higher CPI than AVX512 -- yet was **1.41x faster** in TPS.

1. **Always start with TPS/latency, never EMON metrics alone**: EMON explains WHY, it doesn't tell you WHICH is faster. Low IPC does NOT mean slow execution. Tile/vector instructions do far more work per instruction.

2. **TMA breakdown > raw metrics**: The TMA (Top-Down Microarchitecture Analysis) category shift is the most important diagnostic signal. If Config A is Core_Bound and Config B is Memory_Bound, the bottleneck has shifted -- this is the key insight, not raw CPI numbers.

3. **Look at miss latency, not just miss rate**: Higher miss rate + lower miss latency = better memory-level parallelism (more outstanding requests in flight). AMX tile loads exploit MLP better than scalar/AVX loads.

4. **Instruction count ≠ work done**: AMX `_tile_dpbf16ps` does a 16×32 matrix multiply in one instruction. Fewer instructions with more work per instruction is the whole point.

5. **Cross-reference EMON with application-level metrics**: Cache miss rate, CPI, bandwidth are meaningless without knowing the actual speedup/latency impact. Always correlate.

## Analysis Workflow

```
1. Measure actual performance (TPS, latency, p99)
   ↓
2. Identify which config wins
   ↓
3. Use EMON to explain WHY:
   a. Check TMA categories (Frontend_Bound, Bad_Spec, Backend_Bound→Memory/Core)
   b. Check bottleneck shift (Core→Memory means compute improved)
   c. Check specific metric groups (cache, TLB, SQ, power license)
   d. Check miss latency vs miss rate (MLP indicator)
   ↓
4. Identify optimization opportunities from the bottleneck
```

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

### 3. TMA (Top-Down Microarchitecture Analysis) Bottleneck Analysis

```python
def analyze_tma_breakdown(emon_path, label='Config A', sheet='system view'):
    """Extract and display TMA category breakdown from an EMon file."""
    df = pd.read_excel(emon_path, sheet_name=sheet)
    name_col = df.iloc[:, 0]
    val_col = df.iloc[:, 1]

    tma_metrics = {}
    patterns = {
        'Frontend_Bound': r'TMA.*Frontend_Bound',
        'Bad_Speculation': r'TMA.*Bad_Spec',
        'Backend_Bound': r'TMA.*Backend_Bound',
        'Memory_Bound': r'TMA.*Memory_Bound',
        'Core_Bound': r'TMA.*Core_Bound',
        'Retiring': r'TMA.*Retiring',
        # Sub-categories
        'FB_Full': r'TMA.*FB_Full',
        'Split_Loads': r'TMA.*Split_Loads',
        'DTLB_Load': r'TMA.*DTLB_Load',
        'SQ_Full': r'TMA.*SQ_Full',
        'Store_Bound': r'TMA.*Store_Bound',
        'MS_Switches': r'TMA.*MS_Switches',
    }
    for name, pattern in patterns.items():
        mask = name_col.str.contains(pattern, case=False, na=False)
        if mask.any():
            tma_metrics[name] = val_col[mask].iloc[0]

    print(f"\nTMA Breakdown -- {label}")
    for k, v in tma_metrics.items():
        print(f"  {k:25s} {v:>10.2f}%")
    return tma_metrics

def compare_tma(path_a, path_b, label_a='A', label_b='B'):
    """Compare TMA breakdown between two configurations."""
    tma_a = analyze_tma_breakdown(path_a, label_a)
    tma_b = analyze_tma_breakdown(path_b, label_b)

    print(f"\n{'TMA Category':<25s} {'A':>10s} {'B':>10s} {'Ratio':>8s}")
    print("-" * 55)
    all_keys = sorted(set(tma_a.keys()) | set(tma_b.keys()))
    for k in all_keys:
        va = tma_a.get(k, 0)
        vb = tma_b.get(k, 0)
        ratio = va / vb if vb else float('inf')
        print(f"  {k:<23s} {va:>10.2f} {vb:>10.2f} {ratio:>8.2f}x")
```

### 4. Compare System View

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

### 5. Compare Core View (specific core)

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

### 6. Extract Specific Metrics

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

### 7. Batch Compare Multiple Runs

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

### 8. Top-K Metrics by Difference

```python
def top_diff(merged_df, diff_col, k=20):
    """Show top K metrics with largest absolute difference."""
    merged_df['abs_diff'] = merged_df[diff_col].abs()
    top = merged_df.nlargest(k, 'abs_diff')
    return top[['Metric Name', diff_col, 'abs_diff']]
```

## Key Metric Categories

| Category | Key Metrics | What to Look For |
|---|---|---|
| Performance | `TPS`, `latency`, `p99` | **Always check first** -- the ground truth |
| IPC/CPI | `CPI`, `core IPC`, `kernel_CPI` | Low IPC ≠ slow; check instruction type |
| TMA Top-Level | `Frontend_Bound`, `Bad_Spec`, `Backend_Bound`, `Retiring` | Bottleneck category shift is the key signal |
| TMA Memory | `Memory_Bound`, `FB_Full`, `Split_Loads`, `DTLB_Load`, `SQ_Full` | Identify memory sub-bottleneck |
| TMA Core | `Core_Bound`, `FP_Div`, `ALU_Op` | Compute limitation |
| Cache | `L1D MPI`, `L2 MPI`, `LLC MPI` | Miss rate per instruction |
| Cache Latency | `L2 data read miss latency`, `CHA IRQ latency` | Miss latency → MLP indicator |
| Memory BW | `memory bandwidth read/write/total` | Bandwidth pressure |
| TLB | `DTLB load/store MPI`, `ITLB MPI`, `STLB hits` | Huge pages may help if DTLB MPI is high |
| Store Queue | `SQ_Full` (TMA), `Store_Bound` (TMA) | Tile store patterns can clog SQ |
| Branch | `branch mispredict ratio`, `BR_MISP_RETIRED` | Speculation quality |
| Power | `package power`, `DRAM power`, `CORE_POWER.LICENSE_*` | Power license → frequency cap |
| UPI/Interconnect | `UPI Data transmit BW`, `UPI Transmit utilization` | Cross-socket traffic |
| Microcode | `MS_Switches` (TMA) | Tile/vector instructions trigger switches |

## Pitfalls

1. **Column name mismatch**: The metric name column contains the sample count (`#1 - #807` vs `#1 - #1105`). Always use `df.iloc[:, 0]` to get the name column, never by name string.
2. **Metric order differs**: Different runs may have metrics in different rows. Always merge on `Metric Name`, never assume row alignment.
3. **Preserve original order**: Use `how='left'` merge (preserving reference file order) instead of `how='outer'`. `outer` reorders rows and breaks the native EMon metric grouping.
4. **Zero division**: Ratio calculations can produce inf/nan when denominator is 0. Handle with `np.errstate`.
5. **Large files**: `details` sheets can have 800+ columns and thousands of rows. Consider reading only needed columns.
6. **Empty chart sheets**: `chart *` sheets are typically empty. Skip them.
7. **NaN values**: Some metrics may be NaN for certain runs (e.g., when event mux overflow occurs).
8. **Both files must have matching metrics**: If using `how='left'`, metrics only in file B will be dropped. Check `Source` column to verify.
9. **Low IPC ≠ slow performance**: Tile/vector instructions (AMX, AVX-512) do much more work per instruction. Always correlate with actual throughput/latency.
10. **TMA category shift is more important than raw values**: If Config A shifts from Core_Bound to Memory_Bound compared to Config B, it means compute improved -- don't conclude "memory is worse" without the context.
11. **SQ_Full is architecture-specific**: AMX `_tile_stored` with small strides can fill the store queue. This doesn't appear as a bottleneck for AVX/SSE code.
12. **CORE_POWER.LICENSE indicates AVX throttling level**: License 0 = no AVX, License 2-3 = AVX2, License 4-5 = AVX-512, License 6 = AMX. Higher license = lower max frequency.
