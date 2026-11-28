export interface NormalizationOptions {
  dropEmptyRows: boolean;
  dropEmptyCols: boolean;
  promoteHeader: boolean;
  fixUnnamedCols: boolean;
  splitConcatenatedCols: boolean;
  extractFootnoteRefs: boolean;
  normalizeLocaleNumbers: boolean;
}

export const DEFAULT_NORMALIZATION_OPTIONS: NormalizationOptions = {
  dropEmptyRows: true,
  dropEmptyCols: true,
  promoteHeader: true,
  fixUnnamedCols: true,
  splitConcatenatedCols: true,
  extractFootnoteRefs: true,
  normalizeLocaleNumbers: true,
};

export interface CleaningReport {
  sourceName: string;
  sheetName: string;
  originalRows: number;
  originalCols: number;
  cleanedRows: number;
  cleanedCols: number;
  emptyRowsRemoved: number;
  emptyColsRemoved: number;
  unnamedColsFixed: number;
  headerRowPromoted: number;
  columnsSplit: string[];
  numericCellsParsed: number;
  warnings: string[];
}

export interface SheetCleaningResult {
  sheetName: string;
  rawMatrix: string[][];
  headers: string[];
  rows: string[][];
  report: CleaningReport;
}

export interface ProcessedFile {
  id: string;
  fileName: string;
  fileType: 'csv' | 'xlsx' | 'gsheet';
  source: 'local' | 'drive' | 'sample';
  driveFileId?: string;
  folderPath?: string;
  sheets: SheetCleaningResult[];
  processedAt: string;
}

export interface MetricsRow {
  Ano: number;
  'CURRENT ASSETS': number | null;
  'Cash and cash equivalents': number | null;
  'Current Liabilities': number | null;
  EBITDA: number | null;
  'NET INCOME': number | null;
  'Operating Income': number | null;
  Sales: number | null;
  'Operational Working Capital Reported': number | null;
  'Net Working Capital': number | null;
  'Margem EBITDA (%)': number | null;
  'Margem Operacional (%)': number | null;
  'Margem Líquida (%)': number | null;
  'Crescimento Receita YoY (%)': number | null;
  'Liquidez Corrente (x)': number | null;
}

export interface LongRecord {
  id_registro: number;
  arquivo_origem: string;
  ano_documento: number | null;
  pagina_origem: number;
  tabela_origem: string;
  secao_origem: string;
  ordem_linha_pagina: number;
  campo_original: string;
  nota_referencia: string;
  posicao_coluna: number;
  cabecalho_coluna: string;
  valor_original: string;
  valor_numerico: number | null;
  unidade_original: string;
  observacao_extracao: string;
  status_validacao: 'validado_estruturalmente' | 'revisar_valor';
  confianca_extracao: 'alta' | 'media';
}

export interface DriveFileItem {
  id: string;
  name: string;
  mimeType: string;
  size?: string;
  modifiedTime?: string;
  folderPath: string;
  isFolder: boolean;
  isSupportedData: boolean;
  isGoogleSheet: boolean;
}
