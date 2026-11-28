import Papa from 'papaparse';
import * as XLSX from 'xlsx';
import {
  CleaningReport,
  DEFAULT_NORMALIZATION_OPTIONS,
  LongRecord,
  MetricsRow,
  NormalizationOptions,
  ProcessedFile,
  SheetCleaningResult,
} from '../types/normalizer';

const METRICS_ALIASES: Record<string, string[]> = {
  Ano: ['ano', 'year', 'fiscal_year', 'ano_documento', 'exercicio', 'fy'],
  'CURRENT ASSETS': [
    'current assets',
    'total current assets',
    'ativo circulante',
    'ativos circulantes',
  ],
  'Cash and cash equivalents': [
    'cash and cash equivalents',
    'cash & cash equivalents',
    'caixa e equivalentes',
    'caixa e equivalentes de caixa',
  ],
  'Current Liabilities': [
    'current liabilities',
    'total current liabilities',
    'passivo circulante',
    'passivos circulantes',
  ],
  EBITDA: ['ebitda', 'adjusted ebitda'],
  'NET INCOME': [
    'net income',
    'consolidated net income',
    'net attributable income',
    'recurring net income',
    'lucro liquido',
  ],
  'Operating Income': ['operating income', 'ebit', 'resultado operacional'],
  Sales: ['sales', 'consolidated sales', 'net sales', 'revenue', 'receita', 'vendas'],
  'Operational Working Capital Reported': [
    'operational working capital reported',
    'operational working capital',
    'operating working capital',
    'capital de giro operacional',
  ],
};

function stripAccents(value: string): string {
  return value.normalize('NFD').replace(/[\u0300-\u036f]/g, '');
}

export function normalizeCellText(val: unknown): string {
  if (val === null || val === undefined) return '';
  return String(val).replace(/[\r\n\t]+/g, ' ').trim();
}

export function isBlankCell(val: unknown): boolean {
  const s = normalizeCellText(val);
  if (!s) return true;
  if (/^(nan|none|null|na)$/i.test(s)) return true;
  if (/^[-=_*~.\s]{3,}$/.test(s)) return true;
  return false;
}

/**
 * Locale-aware number parser supporting:
 * - EN/US: "46,568.50"
 * - PT/EU: "46.568,50", "14,3%"
 * - Accounting negative: "(511)" -> -511
 */
export function parseNumberLocale(raw: unknown): number | null {
  if (raw === null || raw === undefined) return null;
  if (typeof raw === 'number') {
    return Number.isFinite(raw) ? Number(raw.toFixed(4)) : null;
  }

  const s = String(raw).trim();
  if (!s || /^(nan|none|null|n\/a|n\.s\.|-|---|—)$/i.test(s)) {
    return null;
  }

  const isNeg = (s.startsWith('(') && s.endsWith(')')) || s.startsWith('-');
  // Reject text labels with words or multi-value delimiters (e.g., "Sales (1.1)", "2025 | 2024")
  if (/[|;\/]/.test(s)) return null;

  const cleaned = s
    .replace(/\u00a0/g, ' ')
    .replace(/^(?:EUR|USD|BRL|€|\$)\s*/i, '')
    .replace(/\s*(?:%|€|\$|m|bn|million|billion|eur)\.?$/i, '')
    .replace(/^[()]+|[()]+$/g, '')
    .trim();

  if (!/^[+-]?\d[\d.,\s]*$/.test(cleaned)) return null;
  let token = cleaned.replace(/\s+/g, '');
  if (!token) return null;

  const hasDot = token.includes('.');
  const hasComma = token.includes(',');

  if (hasDot && hasComma) {
    if (token.lastIndexOf(',') > token.lastIndexOf('.')) {
      token = token.replace(/\./g, '').replace(',', '.');
    } else {
      token = token.replace(/,/g, '');
    }
  } else if (hasComma) {
    const parts = token.split(',');
    if (parts.length === 2 && (parts[1].length === 1 || parts[1].length === 2)) {
      token = token.replace(',', '.');
    } else if (parts.length >= 2 && parts.slice(1).every((p) => p.length === 3)) {
      token = token.replace(/,/g, '');
    } else {
      token = token.replace(',', '.');
    }
  } else if (hasDot) {
    const parts = token.split('.');
    if (parts.length > 2 && parts.slice(1).every((p) => p.length === 3)) {
      token = token.replace(/\./g, '');
    }
  }

  const parsed = Number(token);
  if (!Number.isFinite(parsed)) return null;
  const rounded = Number(parsed.toFixed(4));
  return isNeg ? -Math.abs(rounded) : rounded;
}

export function detectCsvDelimiter(text: string): string {
  const sampleLines = text
    .split(/\r?\n/)
    .map((l) => l.trim())
    .filter(Boolean)
    .slice(0, 20);

  let bestSep = ',';
  let bestScore = -1;
  for (const sep of [';', ',', '\t', '|']) {
    const counts = sampleLines.map((ln) => ln.split(sep).length - 1);
    const maxCount = Math.max(0, ...counts);
    if (maxCount > 0) {
      const consistent = counts.filter((c) => c === counts[0] && c > 0).length;
      const total = counts.reduce((acc, c) => acc + c, 0);
      const score = consistent * 10 + total;
      if (score > bestScore) {
        bestScore = score;
        bestSep = sep;
      }
    }
  }
  return bestSep;
}

export function parseRawCsvMatrix(text: string): string[][] {
  const cleanText = text.replace(/^\uFEFF/, '');
  const delimiter = detectCsvDelimiter(cleanText);
  const parsed = Papa.parse<string[]>(cleanText, {
    delimiter,
    header: false,
    skipEmptyLines: false,
  });

  const rows = (parsed.data || []).map((row) =>
    Array.isArray(row) ? row.map((cell) => normalizeCellText(cell)) : [normalizeCellText(row)]
  );
  const maxCols = rows.reduce((m, r) => Math.max(m, r.length), 0);
  return rows.map((r) => [...r, ...Array(Math.max(0, maxCols - r.length)).fill('')]);
}

export function parseWorkbookMatrices(buffer: ArrayBuffer): Array<{ sheetName: string; matrix: string[][] }> {
  const wb = XLSX.read(buffer, { type: 'array', cellDates: false });
  return wb.SheetNames.map((sheetName) => {
    const ws = wb.Sheets[sheetName];
    const matrix = XLSX.utils.sheet_to_json<unknown[]>(ws, {
      header: 1,
      defval: '',
      blankrows: true,
      raw: false,
    });
    const maxCols = matrix.reduce((m, r) => Math.max(m, r.length), 0);
    const normalized = matrix.map((r) => {
      const padded = [...r, ...Array(Math.max(0, maxCols - r.length)).fill('')];
      return padded.map((cell) => normalizeCellText(cell));
    });
    return { sheetName, matrix: normalized };
  });
}

function isDataCell(val: string): boolean {
  if (!val) return false;
  if (parseNumberLocale(val) !== null && !/^20\d{2}$/.test(val)) return true;
  // Multi-value numeric cell like "46568 | 47944 | -2.9%" or "51197  5337"
  const parts = val.split(/\s*[|;\t]\s*|\s{2,}/).filter(Boolean);
  if (parts.length >= 2) {
    const numParts = parts.filter((p) => parseNumberLocale(p) !== null && !/^20\d{2}$/.test(p));
    if (numParts.length >= Math.ceil(parts.length / 2)) return true;
  }
  return false;
}

function detectHeaderRowIndex(rows: string[][], maxScan = 15): number {
  let bestIdx = 0;
  let bestScore = -1;
  const limit = Math.min(rows.length, maxScan);

  for (let idx = 0; idx < limit; idx++) {
    const nonEmpty = rows[idx].map(normalizeCellText).filter((v) => !isBlankCell(v));
    if (nonEmpty.length < 2) continue;

    // Stop scanning once we hit a clear numeric data row (header must come before data)
    const secondary = rows[idx].slice(1).map(normalizeCellText).filter((v) => !isBlankCell(v));
    const dataHits = secondary.filter((v) => isDataCell(v)).length;
    if (secondary.length > 0 && dataHits / secondary.length >= 0.5 && bestScore >= 0) {
      break;
    }

    const uniqueRatio = new Set(nonEmpty.map((v) => v.toLowerCase())).size / nonEmpty.length;
    const textTokens = nonEmpty.filter(
      (v) => /[A-Za-zÀ-ÿ]/.test(v) && !isDataCell(v)
    ).length;
    const yearTokens = nonEmpty.filter((v) => /\b20\d{2}\b/.test(v) && !isDataCell(v)).length;
    const numericOnly = nonEmpty.filter((v) => isDataCell(v)).length;

    const score =
      (nonEmpty.length * 1.5 + textTokens * 2.0 + yearTokens * 2.5 - numericOnly * 2.2) *
      (0.5 + 0.5 * uniqueRatio);

    if (score > bestScore) {
      bestScore = score;
      bestIdx = idx;
    }
  }
  return bestIdx;
}

function detectSplitDelimiter(values: string[]): RegExp | null {
  const sample = values.filter((v) => v.length > 0).slice(0, 50);
  if (sample.length === 0) return null;

  const candidateRegexes: Array<{ test: RegExp; split: RegExp }> = [
    { test: /\s*\|\s*/, split: /\s*\|\s*/ },
    { test: /\s*;\s*/, split: /\s*;\s*/ },
    { test: /\t+/, split: /\t+/ },
    { test: /\s+\/\s+/, split: /\s+\/\s+/ },
    { test: /\s{2,}/, split: /\s{2,}/ },
  ];

  for (const cand of candidateRegexes) {
    const hits = sample.filter((v) => cand.test.test(v)).length;
    if (hits / sample.length >= 0.4) {
      return cand.split;
    }
  }

  const multiNumHits = sample.filter((v) =>
    /^[+-]?\(?\d[\d.,]*\)?%?\s+[+-]?\(?\d[\d.,]*\)?%?/.test(v)
  ).length;
  if (multiNumHits / sample.length >= 0.4) {
    return /\s+/;
  }

  return null;
}

export function normalizeTableMatrix(
  rawMatrix: string[][],
  sourceName: string,
  sheetName: string,
  options: NormalizationOptions = DEFAULT_NORMALIZATION_OPTIONS
): SheetCleaningResult {
  const maxColsInitial = rawMatrix.reduce((m, r) => Math.max(m, r.length), 0);
  const report: CleaningReport = {
    sourceName,
    sheetName,
    originalRows: rawMatrix.length,
    originalCols: maxColsInitial,
    cleanedRows: 0,
    cleanedCols: 0,
    emptyRowsRemoved: 0,
    emptyColsRemoved: 0,
    unnamedColsFixed: 0,
    headerRowPromoted: 0,
    columnsSplit: [],
    numericCellsParsed: 0,
    warnings: [],
  };

  if (rawMatrix.length === 0 || maxColsInitial === 0) {
    return { sheetName, rawMatrix, headers: [], rows: [], report };
  }

  let work = rawMatrix.map((row) => {
    const padded = [...row, ...Array(maxColsInitial - row.length).fill('')];
    return padded.map((cell) => (isBlankCell(cell) ? '' : normalizeCellText(cell)));
  });

  // 1. Remove 100% empty rows & columns
  if (options.dropEmptyRows) {
    const before = work.length;
    work = work.filter((row) => row.some((c) => c !== ''));
    report.emptyRowsRemoved += before - work.length;
  }

  if (work.length === 0) {
    return { sheetName, rawMatrix, headers: [], rows: [], report };
  }

  if (options.dropEmptyCols) {
    const colCount = work[0].length;
    const validCols = Array.from({ length: colCount }, (_, c) => c).filter((c) =>
      work.some((r) => r[c] !== '')
    );
    report.emptyColsRemoved += colCount - validCols.length;
    work = work.map((r) => validCols.map((c) => r[c]));
  }

  if (work.length === 0 || work[0].length === 0) {
    return { sheetName, rawMatrix, headers: [], rows: [], report };
  }

  // 2. Promote true header row (and merge sub-header year row if applicable)
  const hdrIdx = options.promoteHeader ? detectHeaderRowIndex(work) : 0;
  report.headerRowPromoted = hdrIdx;
  let rawHeaders = [...work[hdrIdx]];
  let bodyRows = work.slice(hdrIdx + 1);

  if (options.promoteHeader && bodyRows.length > 0) {
    const firstBody = bodyRows[0];
    const yearHits = firstBody
      .slice(1)
      .filter((v) => v !== '' && /^20\d{2}(?:\s*\(.*\))?$/.test(v)).length;
    const unnamedHits = rawHeaders
      .slice(1)
      .filter((h) => h === '' || /^unnamed:\s*\d+$/i.test(h)).length;

    if (yearHits >= 1 && unnamedHits >= 1) {
      rawHeaders = rawHeaders.map((h, idx) => {
        const cleanH = /^unnamed:\s*\d+$/i.test(h) ? '' : h;
        const sub = firstBody[idx] || '';
        if (cleanH && sub && !cleanH.includes(sub)) return `${cleanH} ${sub}`.trim();
        return sub || cleanH;
      });
      bodyRows = bodyRows.slice(1);
    }
  }

  // 3. Fix unnamed / blank / duplicate column names
  const seen: Record<string, number> = {};
  let headers = rawHeaders.map((h, cIdx) => {
    let name = h.trim();
    const isUnnamed = !name || /^unnamed:\s*\d+$/i.test(name);
    if (isUnnamed && options.fixUnnamedCols) {
      report.unnamedColsFixed += 1;
      const colVals = bodyRows.map((r) => r[cIdx] || '').filter(Boolean);
      const textShare =
        colVals.length > 0
          ? colVals.filter((v) => /[A-Za-zÀ-ÿ]/.test(v)).length / colVals.length
          : 0;
      const unitShare =
        colVals.length > 0
          ? colVals.filter((v) => /^(eur|usd|brl|%|€|\$|eur milhoes|eur millions|in € millions)$/i.test(v)).length /
            colVals.length
          : 0;
      if (unitShare >= 0.5) {
        name = 'unidade';
      } else if (cIdx === 0 && textShare > 0.5) {
        name = 'campo_metrica';
      } else {
        name = `coluna_${cIdx + 1}`;
      }
    } else if (!name) {
      name = `Unnamed: ${cIdx}`;
    }

    if (seen[name]) {
      seen[name] += 1;
      return `${name}_${seen[name]}`;
    }
    seen[name] = 1;
    return name;
  });

  // Drop residual empty rows/cols after header promotion
  if (options.dropEmptyRows) {
    const before = bodyRows.length;
    bodyRows = bodyRows.filter((r) => r.some((c) => c !== ''));
    report.emptyRowsRemoved += before - bodyRows.length;
  }
  if (options.dropEmptyCols && bodyRows.length > 0) {
    const validCols = Array.from({ length: headers.length }, (_, c) => c).filter((c) =>
      bodyRows.some((r) => (r[c] || '') !== '')
    );
    report.emptyColsRemoved += headers.length - validCols.length;
    headers = validCols.map((c) => headers[c]);
    bodyRows = bodyRows.map((r) => validCols.map((c) => r[c] || ''));
  }

  // 4. Split footnote references and concatenated multi-value columns
  if (options.extractFootnoteRefs && headers.length > 0) {
    for (let c = 0; c < headers.length; c++) {
      const colNameLow = headers[c].toLowerCase();
      if (
        (c === 0 || /(metric|campo|descri|indicador|item|conta)/.test(colNameLow)) &&
        !headers.includes('nota_referencia')
      ) {
        const vals = bodyRows.map((r) => r[c] || '').filter(Boolean);
        const noteHits = vals.filter((v) => /\(\d+(?:\.\d+)*\)\s*$/.test(v)).length;
        if (vals.length > 0 && noteHits / vals.length >= 0.15) {
          const notesCol = bodyRows.map((r) => {
            const m = (r[c] || '').match(/(\(\d+(?:\.\d+)*\))\s*$/);
            return m ? m[1] : '';
          });
          bodyRows = bodyRows.map((r, rIdx) => {
            const updatedMetric = (r[c] || '').replace(/\s*\(\d+(?:\.\d+)*\)\s*$/, '').trim();
            return [...r.slice(0, c), updatedMetric, notesCol[rIdx], ...r.slice(c + 1)];
          });
          headers = [...headers.slice(0, c + 1), 'nota_referencia', ...headers.slice(c + 1)];
          report.columnsSplit.push(`${headers[c]} -> (${headers[c]}, nota_referencia)`);
          break;
        }
      }
    }
  }

  if (options.splitConcatenatedCols) {
    let colIdx = 0;
    while (colIdx < headers.length) {
      const colVals = bodyRows.map((r) => r[colIdx] || '');
      const splitRegex = detectSplitDelimiter(colVals);
      if (splitRegex) {
        const splitRows = colVals.map((v) =>
          v
            ? v
                .split(splitRegex)
                .map((part) => (isBlankCell(part) ? '' : part.trim()))
            : ['']
        );
        const maxParts = Math.max(1, ...splitRows.map((p) => p.length));
        if (maxParts > 1) {
          const oldHeader = headers[colIdx];
          const headerSplitRegex = splitRegex.source === '\\s+' ? /\s{2,}/ : splitRegex;
          const headerParts = oldHeader.split(headerSplitRegex).map((p) => p.trim());
          const newHeaders: string[] = [];
          for (let p = 0; p < maxParts; p++) {
            let candidate =
              p < headerParts.length && headerParts[p]
                ? headerParts[p]
                : `${oldHeader}_parte_${p + 1}`;
            while (
              (headers.includes(candidate) && candidate !== oldHeader) ||
              newHeaders.includes(candidate)
            ) {
              candidate = `${candidate}_${p + 1}`;
            }
            newHeaders.push(candidate);
          }

          headers = [...headers.slice(0, colIdx), ...newHeaders, ...headers.slice(colIdx + 1)];
          bodyRows = bodyRows.map((r, rIdx) => {
            const parts = splitRows[rIdx];
            const paddedParts = [...parts, ...Array(maxParts - parts.length).fill('')];
            return [...r.slice(0, colIdx), ...paddedParts, ...r.slice(colIdx + 1)];
          });
          report.columnsSplit.push(`${oldHeader} -> ${newHeaders.join(', ')}`);
          colIdx += maxParts;
          continue;
        }
      }
      colIdx += 1;
    }
  }

  // Collapse any remaining multi-space gaps inside final headers & cells
  headers = headers.map((h) => h.replace(/\s+/g, ' ').trim());
  bodyRows = bodyRows.map((r) => r.map((c) => c.replace(/\s+/g, ' ').trim()));

  // 5. Remove footnote/noise rows where secondary columns are completely blank
  if (headers.length >= 2) {
    const before = bodyRows.length;
    bodyRows = bodyRows.filter((r) => {
      const restEmpty = r.slice(1).every((c) => c === '');
      if (!restEmpty) return true;
      const first = (r[0] || '').toLowerCase();
      if (!first) return false;
      return !/^(source:|fonte:|note:|nota:|\*)/.test(first);
    });
    report.emptyRowsRemoved += before - bodyRows.length;
  }

  // 6. Optional numeric standardization count + clean formatting
  if (options.normalizeLocaleNumbers) {
    bodyRows = bodyRows.map((r) =>
      r.map((cell, idx) => {
        if (idx === 0 || !cell) return cell;
        if (/^20\d{2}$/.test(cell)) return cell;
        const num = parseNumberLocale(cell);
        if (num !== null && !/[A-Za-zÀ-ÿ]{3,}/.test(cell)) {
          report.numericCellsParsed += 1;
        }
        return cell;
      })
    );
  }

  report.cleanedRows = bodyRows.length;
  report.cleanedCols = headers.length;

  return {
    sheetName,
    rawMatrix,
    headers,
    rows: bodyRows,
    report,
  };
}

export function processCsvFile(
  fileName: string,
  text: string,
  source: ProcessedFile['source'],
  options: NormalizationOptions = DEFAULT_NORMALIZATION_OPTIONS,
  meta?: { driveFileId?: string; folderPath?: string }
): ProcessedFile {
  const rawMatrix = parseRawCsvMatrix(text);
  const sheet = normalizeTableMatrix(rawMatrix, fileName, 'CSV', options);
  return {
    id: `${source}-${fileName}-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
    fileName,
    fileType: 'csv',
    source,
    driveFileId: meta?.driveFileId,
    folderPath: meta?.folderPath,
    sheets: [sheet],
    processedAt: new Date().toISOString(),
  };
}

export function processWorkbookFile(
  fileName: string,
  buffer: ArrayBuffer,
  source: ProcessedFile['source'],
  fileType: 'xlsx' | 'gsheet' = 'xlsx',
  options: NormalizationOptions = DEFAULT_NORMALIZATION_OPTIONS,
  meta?: { driveFileId?: string; folderPath?: string }
): ProcessedFile {
  const rawSheets = parseWorkbookMatrices(buffer);
  const sheets = rawSheets.map(({ sheetName, matrix }) =>
    normalizeTableMatrix(matrix, fileName, sheetName, options)
  );
  return {
    id: `${source}-${fileName}-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
    fileName,
    fileType,
    source,
    driveFileId: meta?.driveFileId,
    folderPath: meta?.folderPath,
    sheets,
    processedAt: new Date().toISOString(),
  };
}

function roundNullable(val: number | null, decimals = 2): number | null {
  if (val === null || !Number.isFinite(val)) return null;
  return Number(val.toFixed(decimals));
}

export function extractMetricsFromProcessedFiles(files: ProcessedFile[]): MetricsRow[] {
  const byYear = new Map<number, Partial<MetricsRow>>();

  for (const file of files) {
    for (const sheet of file.sheets) {
      if (sheet.headers.length === 0 || sheet.rows.length === 0) continue;

      // Strategy A: Wide table where "Ano" is a column
      const colMapping: Record<number, keyof MetricsRow> = {};
      sheet.headers.forEach((h, idx) => {
        const norm = stripAccents(h).toLowerCase().trim();
        for (const [canonical, aliases] of Object.entries(METRICS_ALIASES)) {
          if (aliases.includes(norm)) {
            colMapping[idx] = canonical as keyof MetricsRow;
            break;
          }
        }
      });

      const yearColIdx = Object.entries(colMapping).find(([, k]) => k === 'Ano')?.[0];
      if (yearColIdx !== undefined && Object.keys(colMapping).length >= 3) {
        const yIdx = Number(yearColIdx);
        for (const row of sheet.rows) {
          const yr = parseNumberLocale(row[yIdx]);
          if (yr === null || yr < 2000 || yr > 2100) continue;
          const intYear = Math.trunc(yr);
          const current = byYear.get(intYear) ?? { Ano: intYear };
          for (const [cIdxStr, canonical] of Object.entries(colMapping)) {
            if (canonical === 'Ano') continue;
            const val = parseNumberLocale(row[Number(cIdxStr)]);
            if (val !== null) {
              (current as Record<string, number | null>)[canonical] = val;
            }
          }
          byYear.set(intYear, current);
        }
        continue;
      }

      // Strategy B: Financial statement matrix where rows are metrics and columns are years (e.g. 2025, 2024)
      const yearColumns: Array<{ colIdx: number; year: number }> = [];
      sheet.headers.forEach((h, idx) => {
        if (idx === 0) return;
        if (/%|change|var/i.test(h)) return;
        const m = h.match(/\b(20\d{2})\b/);
        if (m) {
          yearColumns.push({ colIdx: idx, year: Number(m[1]) });
        }
      });

      if (yearColumns.length > 0) {
        for (const row of sheet.rows) {
          const metricNorm = stripAccents(row[0] || '').toLowerCase().trim();
          let targetCanonical: keyof MetricsRow | null = null;
          for (const [canonical, aliases] of Object.entries(METRICS_ALIASES)) {
            if (canonical === 'Ano') continue;
            if (aliases.includes(metricNorm)) {
              targetCanonical = canonical as keyof MetricsRow;
              break;
            }
          }
          if (!targetCanonical) continue;

          for (const { colIdx, year } of yearColumns) {
            const val = parseNumberLocale(row[colIdx]);
            if (val !== null) {
              const current = byYear.get(year) ?? { Ano: year };
              (current as Record<string, number | null>)[targetCanonical] = val;
              byYear.set(year, current);
            }
          }
        }
      }
    }
  }

  const sortedYears = Array.from(byYear.keys()).sort((a, b) => a - b);
  let prevSales: number | null = null;

  return sortedYears.map((yr) => {
    const raw = byYear.get(yr)!;
    const currentAssets = raw['CURRENT ASSETS'] ?? null;
    const cash = raw['Cash and cash equivalents'] ?? null;
    const currentLiabilities = raw['Current Liabilities'] ?? null;
    const ebitda = raw.EBITDA ?? null;
    const netIncome = raw['NET INCOME'] ?? null;
    const operatingIncome = raw['Operating Income'] ?? null;
    const sales = raw.Sales ?? null;
    const owc = raw['Operational Working Capital Reported'] ?? null;

    const nwc =
      currentAssets !== null && currentLiabilities !== null
        ? roundNullable(currentAssets - currentLiabilities, 2)
        : null;
    const ebitdaMargin =
      ebitda !== null && sales !== null && sales !== 0
        ? roundNullable((ebitda / sales) * 100, 2)
        : null;
    const opMargin =
      operatingIncome !== null && sales !== null && sales !== 0
        ? roundNullable((operatingIncome / sales) * 100, 2)
        : null;
    const netMargin =
      netIncome !== null && sales !== null && sales !== 0
        ? roundNullable((netIncome / sales) * 100, 2)
        : null;
    const yoyGrowth =
      sales !== null && prevSales !== null && prevSales !== 0
        ? roundNullable(((sales - prevSales) / prevSales) * 100, 2)
        : null;
    const currentRatio =
      currentAssets !== null && currentLiabilities !== null && currentLiabilities !== 0
        ? roundNullable(currentAssets / currentLiabilities, 2)
        : null;

    if (sales !== null) {
      prevSales = sales;
    }

    return {
      Ano: yr,
      'CURRENT ASSETS': currentAssets,
      'Cash and cash equivalents': cash,
      'Current Liabilities': currentLiabilities,
      EBITDA: ebitda,
      'NET INCOME': netIncome,
      'Operating Income': operatingIncome,
      Sales: sales,
      'Operational Working Capital Reported': owc,
      'Net Working Capital': nwc,
      'Margem EBITDA (%)': ebitdaMargin,
      'Margem Operacional (%)': opMargin,
      'Margem Líquida (%)': netMargin,
      'Crescimento Receita YoY (%)': yoyGrowth,
      'Liquidez Corrente (x)': currentRatio,
    };
  });
}

export function buildLongRecordsFromProcessedFiles(files: ProcessedFile[]): LongRecord[] {
  const records: LongRecord[] = [];
  let regId = 1;

  for (const file of files) {
    const fileYearMatch = file.fileName.match(/\b(20\d{2})\b/);
    const defaultYear = fileYearMatch ? Number(fileYearMatch[1]) : null;

    for (const sheet of file.sheets) {
      if (sheet.headers.length < 2 || sheet.rows.length === 0) continue;

      // If it's already in long format, pass through normalized rows cleanly
      const lowerHeaders = sheet.headers.map((h) => h.toLowerCase());
      if (lowerHeaders.includes('campo_original') && lowerHeaders.includes('valor_original')) {
        const idxCampo = lowerHeaders.indexOf('campo_original');
        const idxNota = lowerHeaders.indexOf('nota_referencia');
        const idxCab = lowerHeaders.indexOf('cabecalho_coluna');
        const idxVal = lowerHeaders.indexOf('valor_original');
        const idxAno = lowerHeaders.indexOf('ano_documento');
        const idxSec = lowerHeaders.indexOf('secao_origem');
        const idxUnit = lowerHeaders.indexOf('unidade_original');

        sheet.rows.forEach((row, rIdx) => {
          const campo = (row[idxCampo] || '').trim().toLowerCase();
          const valOrig = (row[idxVal] || '').trim();
          if (!campo || !valOrig) return;
          const numVal = parseNumberLocale(valOrig);
          const ano = idxAno >= 0 ? parseNumberLocale(row[idxAno]) : defaultYear;

          records.push({
            id_registro: regId++,
            arquivo_origem: file.fileName,
            ano_documento: ano !== null ? Math.trunc(ano) : defaultYear,
            pagina_origem: 1,
            tabela_origem: idxSec >= 0 && row[idxSec] ? row[idxSec].toLowerCase() : sheet.sheetName.toLowerCase(),
            secao_origem: idxSec >= 0 && row[idxSec] ? row[idxSec].toLowerCase() : sheet.sheetName.toLowerCase(),
            ordem_linha_pagina: rIdx + 1,
            campo_original: campo,
            nota_referencia: idxNota >= 0 ? row[idxNota] || '' : '',
            posicao_coluna: 1,
            cabecalho_coluna: idxCab >= 0 && row[idxCab] ? row[idxCab].toLowerCase() : 'valor',
            valor_original: valOrig,
            valor_numerico: numVal,
            unidade_original:
              idxUnit >= 0 && row[idxUnit]
                ? row[idxUnit]
                : valOrig.includes('%')
                ? '%'
                : 'eur milhoes',
            observacao_extracao: 'normalizado automaticamente via pandas normalizer',
            status_validacao: numVal !== null ? 'validado_estruturalmente' : 'revisar_valor',
            confianca_extracao: numVal !== null ? 'alta' : 'media',
          });
        });
        continue;
      }

      const hasNoteCol = sheet.headers[1] === 'nota_referencia';
      const dataStartCol = hasNoteCol ? 2 : 1;

      sheet.rows.forEach((row, rIdx) => {
        const rawMetric = (row[0] || '').trim();
        if (!rawMetric) return;
        const noteMatch = rawMetric.match(/(\([0-9.]+\))$/);
        const notaRef = hasNoteCol ? row[1] || '' : noteMatch ? noteMatch[1] : '';
        const campo = rawMetric.replace(/\s*\([0-9.]+\)\s*$/, '').trim().toLowerCase();
        if (!campo) return;

        for (let c = dataStartCol; c < sheet.headers.length; c++) {
          const valOrig = (row[c] || '').trim();
          if (!valOrig || /^(-|---|n\/a|n\.s\.|—)$/i.test(valOrig)) continue;

          const colHeader = sheet.headers[c] || `coluna_${c + 1}`;
          const colYearMatch = colHeader.match(/\b(20\d{2})\b/);
          const rowYear = colYearMatch ? Number(colYearMatch[1]) : defaultYear;
          const numVal = parseNumberLocale(valOrig);
          const unit = valOrig.includes('%') || colHeader.includes('%') ? '%' : 'eur milhoes';

          records.push({
            id_registro: regId++,
            arquivo_origem: file.fileName,
            ano_documento: rowYear,
            pagina_origem: 1,
            tabela_origem: sheet.sheetName.toLowerCase(),
            secao_origem: sheet.sheetName.toLowerCase(),
            ordem_linha_pagina: rIdx + 1,
            campo_original: campo,
            nota_referencia: notaRef,
            posicao_coluna: c - dataStartCol + 1,
            cabecalho_coluna: colHeader.toLowerCase(),
            valor_original: valOrig,
            valor_numerico: numVal,
            unidade_original: unit,
            observacao_extracao: 'extração e normalização estrutural compatibilizada',
            status_validacao: numVal !== null ? 'validado_estruturalmente' : 'revisar_valor',
            confianca_extracao: numVal !== null ? 'alta' : 'media',
          });
        }
      });
    }
  }

  return records;
}

export function exportSheetToCsvString(headers: string[], rows: string[][]): string {
  const csv = Papa.unparse({ fields: headers, data: rows });
  return `\uFEFF${csv}`;
}

export function exportProcessedFileToXlsxBuffer(file: ProcessedFile): Uint8Array {
  const wb = XLSX.utils.book_new();
  for (const sheet of file.sheets) {
    const aoa = [sheet.headers, ...sheet.rows];
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    const safeName = sheet.sheetName.slice(0, 31) || 'Dados';
    XLSX.utils.book_append_sheet(wb, ws, safeName);
  }
  return XLSX.write(wb, { type: 'array', bookType: 'xlsx' }) as Uint8Array;
}

export function exportMetricsWorkbookBuffer(metrics: MetricsRow[]): Uint8Array {
  const wb = XLSX.utils.book_new();
  const wsMetrics = XLSX.utils.json_to_sheet(metrics);
  XLSX.utils.book_append_sheet(wb, wsMetrics, 'Métricas e Margens');

  const notas = [
    { Item: 'Atualização Automática', Descrição: `Normalizado em ${new Date().toISOString()}` },
    { Item: 'Net Working Capital', Descrição: 'CURRENT ASSETS - Current Liabilities' },
    { Item: 'Margem EBITDA', Descrição: 'EBITDA / Sales' },
    { Item: 'Margem Operacional', Descrição: 'Operating Income / Sales' },
    { Item: 'Margem Líquida', Descrição: 'NET INCOME / Sales' },
    { Item: 'Liquidez Corrente', Descrição: 'CURRENT ASSETS / Current Liabilities' },
  ];
  const wsNotas = XLSX.utils.json_to_sheet(notas);
  XLSX.utils.book_append_sheet(wb, wsNotas, 'Notas e Fórmulas');
  return XLSX.write(wb, { type: 'array', bookType: 'xlsx' }) as Uint8Array;
}

export function exportLongWorkbookBuffer(records: LongRecord[]): Uint8Array {
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.json_to_sheet(records);
  XLSX.utils.book_append_sheet(wb, ws, 'dados padronizados');
  return XLSX.write(wb, { type: 'array', bookType: 'xlsx' }) as Uint8Array;
}
