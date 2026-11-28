import test from 'node:test';
import assert from 'node:assert/strict';
import {
  buildLongRecordsFromProcessedFiles,
  extractMetricsFromProcessedFiles,
  normalizeTableMatrix,
  parseNumberLocale,
  parseRawCsvMatrix,
  processCsvFile,
  processWorkbookFile,
} from './pandasNormalizer';
import { SAMPLE_MESSY_DATASETS } from './sampleFixtures';

test('parseNumberLocale handles EN, PT/EU, percentages and accounting negatives', () => {
  assert.equal(parseNumberLocale('46,568.50'), 46568.5);
  assert.equal(parseNumberLocale('24.180,50'), 24180.5);
  assert.equal(parseNumberLocale('14,3%'), 14.3);
  assert.equal(parseNumberLocale('(511)'), -511);
  assert.equal(parseNumberLocale('---'), null);
});

test('normalizeTableMatrix removes empty rows/cols, fixes Unnamed headers, and splits pipe-concatenated columns', () => {
  const csvSample = SAMPLE_MESSY_DATASETS[0].buildContent() as string;
  const rawMatrix = parseRawCsvMatrix(csvSample);
  const res = normalizeTableMatrix(rawMatrix, 'saint_gobain_tables_sujo.csv', 'CSV');

  assert.equal(res.report.emptyRowsRemoved >= 4, true);
  assert.equal(res.report.unnamedColsFixed, 2);
  assert.equal(res.headers.includes('campo_metrica'), true);
  assert.equal(res.headers.includes('nota_referencia'), true);
  assert.equal(res.headers.includes('unidade'), true);
  assert.equal(res.headers.includes('2025'), true);
  assert.equal(res.headers.includes('2024'), true);
  assert.equal(res.headers.includes('Variacao YoY'), true);

  assert.equal(res.rows.length, 4);
  assert.deepEqual(res.rows[0], ['Sales', '(1.1)', 'eur milhoes', '47210', '46568', '+1.4%']);
});

test('processWorkbookFile promotes merged year subheaders and removes empty columns', () => {
  const xlsxSample = SAMPLE_MESSY_DATASETS[1].buildContent() as ArrayBuffer;
  const processed = processWorkbookFile('balanco_patrimonial_bruto.xlsx', xlsxSample, 'sample');
  const sheet = processed.sheets[0];

  assert.equal(sheet.report.emptyColsRemoved >= 1, true);
  assert.equal(sheet.headers.includes('2025'), true);
  assert.equal(sheet.headers.includes('2024'), true);
  assert.equal(sheet.headers.includes('2023'), true);
  assert.equal(sheet.headers.includes('nota_referencia'), true);
  assert.equal(sheet.rows.length, 4);
  assert.equal(sheet.rows[0][0], 'CURRENT ASSETS');
  assert.equal(sheet.rows[0][1], '(6.4)');
  assert.equal(sheet.rows[0][2], '24.180,50');
});

test('processCsvFile splits space-separated multi-numeric column and preserves multi-word headers', () => {
  const spaceSample = SAMPLE_MESSY_DATASETS[2].buildContent() as string;
  const processed = processCsvFile('metricas_consolidadas_juntas.csv', spaceSample, 'sample');
  const sheet = processed.sheets[0];

  assert.deepEqual(sheet.headers, ['Ano', 'Sales', 'Operating Income', 'EBITDA', 'NET INCOME']);
  assert.equal(sheet.rows.length, 3);
  assert.deepEqual(sheet.rows[0], ['2022', '51197', '5337', '7120', '3001']);
});

test('extractMetricsFromProcessedFiles and buildLongRecordsFromProcessedFiles unify cleaned tables', () => {
  const processedFiles = SAMPLE_MESSY_DATASETS.map((ds) => {
    const content = ds.buildContent();
    return ds.fileType === 'csv'
      ? processCsvFile(ds.fileName, content as string, 'sample')
      : processWorkbookFile(ds.fileName, content as ArrayBuffer, 'sample');
  });

  const metrics = extractMetricsFromProcessedFiles(processedFiles);
  assert.equal(metrics.length >= 3, true);
  const fy2022 = metrics.find((m) => m.Ano === 2022);
  assert.ok(fy2022);
  assert.equal(fy2022['Operating Income'], 5337);
  assert.equal(fy2022.EBITDA, 7120);
  assert.equal(fy2022['NET INCOME'], 3001);

  const fy2024 = metrics.find((m) => m.Ano === 2024);
  assert.ok(fy2024);
  assert.equal(fy2024.Sales, 46568);
  assert.equal(fy2024['CURRENT ASSETS'], 23410);
  assert.equal(fy2024['Current Liabilities'], 16980);
  assert.equal(fy2024['Net Working Capital'], 6430);

  const longRecords = buildLongRecordsFromProcessedFiles(processedFiles);
  assert.equal(longRecords.length > 10, true);
  assert.equal(
    longRecords.every((r) => r.campo_original.length > 0 && r.valor_original.length > 0),
    true
  );
});
