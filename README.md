# sheet-reconciler

CLI utility in Node.js for cleaning, normalizing, and reconciling supplier price lists (`CSV` / `XLSX`) against a reference catalog, exporting a multi-sheet Excel report.

## Features

- **LLM column mapping with heuristic fallback**: maps supplier headers to `sku`, `name`, and `price` via an OpenAI-compatible endpoint (defaulting to `gemini-3.5-flash-lite`), falling back to heuristic matching if unavailable.
- **`.env` priority override**: loads local `.env` and prioritizes configured LLM settings over conflicting system environment variables.
- **Smart header detection**: scans the top rows of a sheet to skip title banners and blank lines.
- **Multi-sheet support**: select a specific tab with `--sheet` or combine tabs with `--all-sheets`.
- **CSV UTF-8 & mojibake repair**: reads UTF-8 CSVs cleanly (stripping BOM) and repairs common Cyrillic mojibake artifacts.
- **Price & SKU normalization**: parses currency symbols (`$`, `₽`, `€`, etc.) and international decimal/thousand separators; normalizes SKU separators (`sku_101` -> `SKU-101`).
- **Summary row filtering & deduplication**: skips common totals (`TOTAL`, `Subtotal`, `Итого`, `Всего`) and removes duplicate SKUs.
- **Multi-sheet XLSX report**: writes `Normalized`, `Price_Changes`, `Unmatched`, and `Missing_In_Supplier`.

## Requirements

- Node.js (v20+ / tested with v24, ES modules)
- Dependencies installed via `npm install` (including `xlsx`)

## Setup

Create a `.env` file in the project root:

```env
GEMINI_API_KEY=your_api_key_here
# Optional overrides:
# LLM_BASE_URL=https://generativelanguage.googleapis.com/v1beta/openai
# LLM_MODEL=gemini-3.5-flash-lite
```

## Usage

```bash
node reconcile.js --catalog catalog.csv --supplier supplier_dirty.csv --out result.xlsx --min-diff-pct 15
```

### Flags

| Flag | Default | Description |
| --- | --- | --- |
| `--catalog` | `catalog.csv` | Reference catalog file (`CSV` or `XLSX`) |
| `--supplier` | `supplier_dirty.csv` | Supplier price list (`CSV` or `XLSX`) |
| `--out` | `result.xlsx` | Output Excel workbook path |
| `--sheet` | auto (highest-scoring sheet) | Prefer a specific sheet name in the supplier workbook |
| `--all-sheets` | `false` | Merge rows across supplier sheets (best when sheets share the same header structure) |
| `--min-diff-pct` | `15` | Minimum absolute percentage delta required to list in `Price_Changes` |

## Output Workbook

- **`Normalized`**: matched items with catalog/supplier names, prices, and `diff_pct`.
- **`Price_Changes`**: matched items where `abs(diff_pct) >= --min-diff-pct`.
- **`Unmatched`**: supplier SKUs not found in the catalog.
- **`Missing_In_Supplier`**: catalog SKUs absent from the supplier file.

## Known Limitations

- **`--all-sheets` with heterogeneous headers**: merging multi-sheet workbooks where tabs have different column names (for example, `Vendor SKU` on tab 1 and `Артикул` on tab 2) is not yet normalized per sheet before unioning. Per-sheet canonical normalization is planned for `v0.5.0`.
