import fs from 'fs';
import path from 'path';
import XLSX from 'xlsx';

const OVERRIDE_KEYS = new Set([
  'GEMINI_API_KEY',
  'LLM_API_KEY',
  'LLM_BASE_URL',
  'LLM_MODEL',
]);

function loadDotEnv(envPath = '.env') {
  if (!fs.existsSync(envPath)) return;
  const raw = fs.readFileSync(envPath, 'utf8').replace(/^\uFEFF/, '');
  for (const line of raw.split(/\r?\n/)) {
    const trimmed = line.trim();
    if (!trimmed || trimmed.startsWith('#')) continue;
    const eqIdx = trimmed.indexOf('=');
    if (eqIdx === -1) continue;
    const key = trimmed.slice(0, eqIdx).trim();
    let val = trimmed.slice(eqIdx + 1).trim();
    if (
      (val.startsWith('"') && val.endsWith('"')) ||
      (val.startsWith("'") && val.endsWith("'"))
    ) {
      val = val.slice(1, -1);
    }
    if (OVERRIDE_KEYS.has(key) || !process.env[key] || !process.env[key].trim()) {
      process.env[key] = val;
    }
  }
}

function parseArgs(argv) {
  const args = {
    catalog: 'catalog.csv',
    supplier: 'supplier_dirty.csv',
    out: 'result.xlsx',
    sheet: '',
    allSheets: false,
    priceCol: '',
    noFallbackPrice: false,
    minDiffPct: 15,
  };
  for (let i = 2; i < argv.length; i++) {
    const a = argv[i];
    const next = argv[i + 1];
    if (a === '--catalog' && next) { args.catalog = next; i++; }
    else if (a === '--supplier' && next) { args.supplier = next; i++; }
    else if (a === '--out' && next) { args.out = next; i++; }
    else if (a === '--sheet' && next) { args.sheet = next; i++; }
    else if (a === '--all-sheets') { args.allSheets = true; }
    else if (a === '--price-col' && next) { args.priceCol = next; i++; }
    else if (a === '--no-fallback-price') { args.noFallbackPrice = true; }
    else if (a === '--min-diff-pct' && next) { args.minDiffPct = Number(next) || 0; i++; }
  }
  return args;
}

function fixMojibake(value) {
  if (typeof value !== 'string') return value;
  if (!/[ÐÑ][\x80-\xBF\u0080-\u00FF]/.test(value)) return value;
  try {
    const fixed = Buffer.from(value, 'latin1').toString('utf8');
    if (/[а-яА-ЯёЁ]/.test(fixed) && !fixed.includes('\uFFFD')) {
      return fixed;
    }
  } catch {
    // ignore invalid sequence
  }
  return value;
}

function parsePrice(raw) {
  if (typeof raw === 'number') return Number.isFinite(raw) ? raw : null;
  if (raw == null) return null;

  let s = fixMojibake(String(raw))
    .replace(/[\u00A0\u202F]/g, ' ')
    .replace(/[₽$€£¥₹]/g, '')
    .replace(/\b(USD|EUR|RUB|RUR)\b/gi, '')
    .trim();

  if (!s) return null;

  s = s.replace(/[^0-9.,-]/g, '');
  if (!s || s === '-' || s === '.' || s === ',') return null;

  const hasDot = s.includes('.');
  const hasComma = s.includes(',');

  if (hasDot && hasComma) {
    if (s.lastIndexOf(',') > s.lastIndexOf('.')) {
      s = s.replace(/\./g, '').replace(',', '.');
    } else {
      s = s.replace(/,/g, '');
    }
  } else if (hasComma) {
    const parts = s.split(',');
    if (parts.length === 2 && parts[1].length > 0 && parts[1].length <= 2) {
      s = parts[0].replace(/\s+/g, '') + '.' + parts[1];
    } else {
      s = s.replace(/,/g, '');
    }
  }

  s = s.replace(/\s+/g, '');
  const n = Number(s);
  return Number.isFinite(n) ? n : null;
}

function normalizeSku(raw) {
  if (raw == null) return '';
  return fixMojibake(String(raw))
    .trim()
    .toUpperCase()
    .replace(/[\s_]+/g, '-')
    .replace(/-+/g, '-')
    .replace(/^-|-$/g, '');
}

const SUMMARY_TOKENS = new Set([
  'total',
  'subtotal',
  'grand total',
  'grand-total',
  'итого',
  'итог',
  'всего',
  'summary',
]);

function isSummaryRow(sku, name) {
  const s = fixMojibake(String(sku || '')).trim().toLowerCase().replace(/\s+/g, ' ');
  const n = fixMojibake(String(name || '')).trim().toLowerCase().replace(/\s+/g, ' ');

  if (SUMMARY_TOKENS.has(s)) return true;
  if (!s && SUMMARY_TOKENS.has(n)) return true;
  if (/^(total|subtotal|grand[\s-]?total|итого|итог|всего|summary)([\s:.-]|$)/.test(s)) return true;
  if (!s && /^(total|subtotal|grand[\s-]?total|итого|итог|всего|summary)([\s:.-]|$)/.test(n)) return true;
  return false;
}

function scoreHeaderRow(row) {
  const cells = row.map((c) => fixMojibake(String(c ?? '')).trim().toLowerCase());
  const nonEmpty = cells.filter(Boolean).length;
  if (nonEmpty < 2) return -1;
  let score = nonEmpty;
  const hints = ['sku', 'art', 'арт', 'code', 'код', 'name', 'desc', 'наим', 'товар', 'price', 'cost', 'цена', 'прайс'];
  for (const c of cells) {
    if (hints.some((h) => c.includes(h))) score += 3;
  }
  return score;
}

function readWorkbookSmart(filePath) {
  const ext = path.extname(filePath).toLowerCase();
  if (ext === '.csv') {
    const text = fs.readFileSync(filePath, 'utf8').replace(/^\uFEFF/, '');
    return XLSX.read(text, { type: 'string', raw: false });
  }
  return XLSX.read(filePath, { raw: false });
}

function parseSingleWorksheet(ws, name) {
  const matrix = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
  const scanLimit = Math.min(matrix.length, 25);

  let headerIdx = 0;
  let bestRowScore = -1;
  for (let i = 0; i < scanLimit; i++) {
    const sc = scoreHeaderRow(matrix[i]);
    if (sc > bestRowScore) {
      bestRowScore = sc;
      headerIdx = i;
    }
  }

  const headers = (matrix[headerIdx] || []).map((h, idx) =>
    fixMojibake(String(h || `col_${idx}`)).trim()
  );
  const dataRows = [];
  for (let r = headerIdx + 1; r < matrix.length; r++) {
    const rowArr = matrix[r];
    if (!rowArr.some((v) => String(v ?? '').trim() !== '')) continue;
    const obj = {};
    headers.forEach((h, c) => {
      const val = rowArr[c] ?? '';
      obj[h] = typeof val === 'string' ? fixMojibake(val) : val;
    });
    dataRows.push(obj);
  }

  return {
    sheetName: name,
    headerRowIndex: headerIdx,
    headers,
    rows: dataRows,
    score: bestRowScore + Math.min(dataRows.length, 50) * 0.1,
  };
}

function readWorkbookSheets(filePath, preferredSheet = '', allSheets = false) {
  const wb = readWorkbookSmart(filePath);
  const sheetNames = preferredSheet && wb.SheetNames.includes(preferredSheet)
    ? [preferredSheet]
    : wb.SheetNames;

  const parsedSheets = sheetNames.map((name) => parseSingleWorksheet(wb.Sheets[name], name));

  if (allSheets) {
    return {
      mode: 'all',
      sheets: parsedSheets,
      label: parsedSheets
        .map((s) => `${s.sheetName}@row${s.headerRowIndex}(${s.rows.length})`)
        .join(', '),
      totalRows: parsedSheets.reduce((acc, s) => acc + s.rows.length, 0),
    };
  }

  let best = parsedSheets[0] || { sheetName: '', headerRowIndex: 0, headers: [], rows: [], score: -1 };
  for (const s of parsedSheets) {
    if (s.score > best.score) best = s;
  }

  return {
    mode: 'single',
    sheets: [best],
    label: best.sheetName,
    totalRows: best.rows.length,
  };
}

function heuristicMap(headers) {
  const find = (patterns) =>
    headers.find((h) => patterns.some((p) => h.toLowerCase().includes(p))) || headers[0] || '';
  return {
    sku: find(['sku', 'арт', 'art', 'code', 'id', 'vendor']),
    name: find(['name', 'title', 'desc', 'наим', 'товар', 'item']),
    price: find(['price', 'cost', 'цена', 'amount', 'usd', 'rub']),
  };
}

function findPriceCandidates(headers, primaryCol) {
  const hints = ['price', 'cost', 'цена', 'amount', 'usd', 'rub', 'eur'];
  const candidates = headers.filter((h) => hints.some((k) => h.toLowerCase().includes(k)));
  const ordered = [];
  if (primaryCol && headers.includes(primaryCol)) ordered.push(primaryCol);
  for (const c of candidates) {
    if (!ordered.includes(c)) ordered.push(c);
  }
  return ordered;
}

async function mapColumnsWithLlm(headers, sampleRows) {
  const apiKey = (process.env.GEMINI_API_KEY || process.env.LLM_API_KEY || '').trim();
  if (!apiKey) throw new Error('Missing GEMINI_API_KEY / LLM_API_KEY');

  const baseUrl = (
    process.env.LLM_BASE_URL || 'https://generativelanguage.googleapis.com/v1beta/openai'
  ).replace(/\/+$/, '');
  const model = (process.env.LLM_MODEL || 'gemini-3.5-flash-lite').trim();

  const prompt = [
    'Map supplier spreadsheet headers to canonical keys: sku, name, price.',
    'Return ONLY a JSON object with exact keys {"sku":"...","name":"...","price":"..."} using header names from the list.',
    `Headers: ${JSON.stringify(headers)}`,
    `Sample rows: ${JSON.stringify(sampleRows.slice(0, 3))}`,
  ].join('\n');

  const res = await fetch(`${baseUrl}/chat/completions`, {
    method: 'POST',
    headers: {
      'Content-Type': 'application/json',
      Authorization: `Bearer ${apiKey}`,
    },
    body: JSON.stringify({
      model,
      temperature: 0,
      messages: [{ role: 'user', content: prompt }],
    }),
  });

  const text = await res.text();
  if (!res.ok) throw new Error(`HTTP ${res.status}: ${text}`);

  const parsed = JSON.parse(text);
  const content = parsed?.choices?.[0]?.message?.content || '';
  const match = content.match(/\{[\s\S]*\}/);
  if (!match) throw new Error(`Invalid LLM JSON: ${content}`);

  const map = JSON.parse(match[0]);
  for (const k of ['sku', 'name', 'price']) {
    if (!headers.includes(map[k])) {
      throw new Error(`Mapped column "${map[k]}" not in headers`);
    }
  }
  return { mapping: map, source: `llm (${model})` };
}

async function resolveSheetMapping(sheet, cache, explicitPriceCol = '') {
  const key = `${explicitPriceCol}::${JSON.stringify(sheet.headers)}`;
  if (cache.has(key)) return cache.get(key);

  let mapping = heuristicMap(sheet.headers);
  let source = 'heuristic (fallback)';

  try {
    const llmRes = await mapColumnsWithLlm(sheet.headers, sheet.rows);
    mapping = llmRes.mapping;
    source = llmRes.source;
  } catch (err) {
    console.error(`LLM mapping failed for "${sheet.sheetName}" (${err.message}), falling back to heuristic.`);
  }

  if (explicitPriceCol) {
    const matchedHeader = sheet.headers.find(
      (h) => h.toLowerCase() === explicitPriceCol.toLowerCase()
    );
    if (matchedHeader) {
      mapping = { ...mapping, price: matchedHeader };
      source = `${source} + --price-col`;
    } else {
      console.error(`Warning: --price-col "${explicitPriceCol}" not found on sheet "${sheet.sheetName}", keeping "${mapping.price}".`);
    }
  }

  const entry = { mapping, source };
  cache.set(key, entry);
  return entry;
}

function resolveRowPrice(row, primaryCol, candidates, allowFallback) {
  const primaryVal = parsePrice(row[primaryCol]);
  if (primaryVal != null) {
    return { price: primaryVal, source: primaryCol, usedFallback: false };
  }
  if (allowFallback) {
    for (const col of candidates) {
      if (col === primaryCol) continue;
      const val = parsePrice(row[col]);
      if (val != null) {
        return { price: val, source: `${col} (fallback)`, usedFallback: true };
      }
    }
  }
  return { price: null, source: primaryCol, usedFallback: false };
}

function writeWorkbook(outPath, sheets) {
  const wb = XLSX.utils.book_new();
  for (const [name, rows] of Object.entries(sheets)) {
    const ws = XLSX.utils.json_to_sheet(rows.length ? rows : [{}]);
    XLSX.utils.book_append_sheet(wb, ws, name);
  }
  XLSX.writeFile(wb, outPath);
}

async function main() {
  loadDotEnv('.env');
  const args = parseArgs(process.argv);

  const catalogWb = readWorkbookSheets(args.catalog);
  const supplierWb = readWorkbookSheets(args.supplier, args.sheet, args.allSheets);

  const catalogSheet = catalogWb.sheets[0];
  console.log(`Catalog sheet: "${catalogSheet.sheetName}" (header row ${catalogSheet.headerRowIndex}, rows: ${catalogSheet.rows.length})`);
  console.log(`Supplier sheet: "${supplierWb.label}" (rows: ${supplierWb.totalRows})`);

  const catalogMap = heuristicMap(catalogSheet.headers);
  const mappingCache = new Map();
  const normalizedSupplierRows = [];

  for (const sheet of supplierWb.sheets) {
    const { mapping, source } = await resolveSheetMapping(sheet, mappingCache, args.priceCol);
    console.log(`Supplier mapping [${sheet.sheetName}] (${source}):`, mapping);

    const candidates = findPriceCandidates(sheet.headers, mapping.price);

    for (const row of sheet.rows) {
      const resolved = resolveRowPrice(row, mapping.price, candidates, !args.noFallbackPrice);
      normalizedSupplierRows.push({
        sheet: sheet.sheetName,
        rawSku: String(row[mapping.sku] ?? '').trim(),
        name: String(row[mapping.name] ?? '').trim(),
        price: resolved.price,
        priceSource: resolved.source,
        usedFallback: resolved.usedFallback,
      });
    }
  }

  const catalogBySku = new Map();
  let summaryRowsSkipped = 0;

  for (const row of catalogSheet.rows) {
    const rawSku = String(row[catalogMap.sku] ?? '').trim();
    const name = String(row[catalogMap.name] ?? '').trim();
    if (isSummaryRow(rawSku, name)) {
      summaryRowsSkipped++;
      continue;
    }
    const sku = normalizeSku(rawSku);
    if (!sku) continue;
    catalogBySku.set(sku, {
      sku,
      name,
      price: parsePrice(row[catalogMap.price]),
    });
  }

  const seenSkus = new Set();
  let duplicatesRemoved = 0;
  let invalidSupplierPrices = 0;
  let fallbackPricesUsed = 0;
  const normalized = [];
  const unmatched = [];
  const priceChanges = [];
  let noisyChangesIgnored = 0;
  const matchedCatalogSkus = new Set();

  for (const row of normalizedSupplierRows) {
    if (isSummaryRow(row.rawSku, row.name)) {
      summaryRowsSkipped++;
      continue;
    }
    const sku = normalizeSku(row.rawSku);
    if (!sku) continue;
    if (seenSkus.has(sku)) {
      duplicatesRemoved++;
      continue;
    }
    seenSkus.add(sku);

    const supplierPrice = row.price;
    if (supplierPrice == null) invalidSupplierPrices++;
    if (row.usedFallback) fallbackPricesUsed++;

    const catItem = catalogBySku.get(sku);

    if (!catItem) {
      unmatched.push({
        sku,
        name: row.name,
        supplier_price: supplierPrice ?? '',
        price_source: row.priceSource,
        sheet: row.sheet,
      });
      continue;
    }

    matchedCatalogSkus.add(sku);
    const catalogPrice = catItem.price;
    let diffPct = null;
    if (catalogPrice && catalogPrice > 0 && supplierPrice != null) {
      diffPct = ((supplierPrice - catalogPrice) / catalogPrice) * 100;
    }

    normalized.push({
      sku,
      catalog_name: catItem.name,
      supplier_name: row.name,
      catalog_price: catalogPrice ?? '',
      supplier_price: supplierPrice ?? '',
      price_source: row.priceSource,
      diff_pct: diffPct == null ? '' : Number(diffPct.toFixed(2)),
      sheet: row.sheet,
    });

    if (diffPct != null) {
      if (Math.abs(diffPct) >= args.minDiffPct) {
        priceChanges.push({
          sku,
          name: row.name || catItem.name,
          catalog_price: catalogPrice ?? '',
          supplier_price: supplierPrice ?? '',
          price_source: row.priceSource,
          diff_pct: Number(diffPct.toFixed(2)),
          sheet: row.sheet,
        });
      } else {
        noisyChangesIgnored++;
      }
    }
  }

  const missingInSupplier = [];
  for (const [sku, catItem] of catalogBySku.entries()) {
    if (!matchedCatalogSkus.has(sku)) {
      missingInSupplier.push({
        sku,
        name: catItem.name,
        catalog_price: catItem.price ?? '',
      });
    }
  }

  const outAbs = path.resolve(args.out);
  writeWorkbook(outAbs, {
    Normalized: normalized,
    Price_Changes: priceChanges,
    Unmatched: unmatched,
    Missing_In_Supplier: missingInSupplier,
  });

  console.log(`Summary rows skipped: ${summaryRowsSkipped}`);
  console.log(`Duplicates removed: ${duplicatesRemoved}`);
  console.log(`Invalid/missing supplier prices: ${invalidSupplierPrices}`);
  console.log(`Fallback prices used: ${fallbackPricesUsed}`);
  console.log(`Price changes: ${priceChanges.length} (min diff: ${args.minDiffPct}%)`);
  console.log(`Noisy changes ignored: ${noisyChangesIgnored}`);
  console.log(`Unmatched items: ${unmatched.length}`);
  console.log(`Missing in supplier: ${missingInSupplier.length}`);
  console.log(`Output written: ${outAbs}`);
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});