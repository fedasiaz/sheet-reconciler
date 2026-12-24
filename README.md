node -e "import('fs').then(f=>f.writeFileSync('README.md', String.raw`# sheet-reconciler

CLI utility to clean, normalize, and reconcile dirty CSV/XLSX product catalogs against supplier price lists.

- LLM column mapping (gemini-3.5-flash-lite via OpenAI-compatible endpoint) with deterministic heuristic fallback.
- Deterministic processing in Node.js: deduplication, SKU normalization, price diffing with noise threshold, and 4-sheet Excel report generation.

## Quick start

npm install

Create .env:
GEMINI_API_KEY=your_api_key

Run:
node reconcile.js --catalog catalog.csv --supplier supplier_dirty.csv --out result.xlsx --min-diff-pct 15

## Output sheets
1. Normalized — cleaned supplier items matched with catalog
2. Price_Changes — items exceeding --min-diff-pct
3. Unmatched — supplier rows not found in catalog
4. Missing_In_Supplier — catalog items absent in supplier list
` + '\n','utf8'))"