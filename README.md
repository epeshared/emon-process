# EMon Process

Intel EMon (Event Monitor) profiling analysis skill.

## Files

- `SKILL.md` - Comprehensive guide for analyzing, comparing, and manipulating EMon output files
- `scripts/compare_emon_socket0.py` - Command-line tool to compare two EMon Excel files

## Usage

```bash
python scripts/compare_emon_socket0.py <file1.xlsx> <file2.xlsx> <label1> <label2> <output.xlsx>
```

## Example

```bash
python scripts/compare_emon_socket0.py summary_amx.xlsx summary_avx512.xlsx AMX AVX512 comparison.xlsx
```
