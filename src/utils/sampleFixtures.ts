import * as XLSX from 'xlsx';

export interface SampleDataset {
  fileName: string;
  fileType: 'csv' | 'xlsx';
  folderPath: string;
  description: string;
  buildContent: () => string | ArrayBuffer;
}

export const SAMPLE_MESSY_DATASETS: SampleDataset[] = [
  {
    fileName: 'saint_gobain_tables_sujo.csv',
    fileType: 'csv',
    folderPath: '1.Extração de valores fundamentais',
    description: 'CSV com linhas vazias, cabeçalho deslocado, colunas Unnamed e valores concatenados por pipe.',
    buildContent: () => [
      ';;;',
      'Relatório Anual Saint-Gobain - Tabela Extraída;;;',
      ';;;',
      'Unnamed: 0;Unnamed: 1;2025 | 2024 | Variacao YoY',
      'Sales (1.1);eur milhoes;47210 | 46568 | +1.4%',
      '---;---;---',
      'Operating Income (2.1);eur milhoes;5412 | 5304 | +2.0%',
      ';;;',
      'EBITDA (2.3);eur milhoes;7380 | 7210 | +2.4%',
      'NET INCOME (3.1);eur milhoes;2940 | 2854 | +3.0%',
      'Fonte: Press Release FY2025;;;',
    ].join('\n'),
  },
  {
    fileName: 'balanco_patrimonial_bruto.xlsx',
    fileType: 'xlsx',
    folderPath: '1.Extração de valores fundamentais',
    description: 'Planilha XLSX com linhas em branco no topo, colunas sem nome e subcabeçalho de anos misturado.',
    buildContent: () => {
      const aoa: (string | number | null)[][] = [
        [null, null, null, null, null],
        ['Consolidated Balance Sheet', null, null, null, null],
        [null, null, null, null, null],
        ['', 'Unnamed: 1', null, 'Unnamed: 3', ''],
        ['(in € millions)', '2025', null, '2024', '2023'],
        ['CURRENT ASSETS (6.4)', '24.180,50', null, '23.410,00', '22.890,00'],
        [null, null, null, null, null],
        ['Cash and cash equivalents (8.1)', '8.940,00', null, '8.120,00', '7.650,00'],
        ['Current Liabilities (6.5)', '17.320,00', null, '16.980,00', '16.410,00'],
        ['Operational Working Capital', '5.840,00', null, '5.620,00', '5.490,00'],
        ['---', '---', null, '---', '---'],
      ];
      const wb = XLSX.utils.book_new();
      const ws = XLSX.utils.aoa_to_sheet(aoa);
      XLSX.utils.book_append_sheet(wb, ws, 'Balance Sheet');
      return XLSX.write(wb, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer;
    },
  },
  {
    fileName: 'metricas_consolidadas_juntas.csv',
    fileType: 'csv',
    folderPath: '2.Tratamento de valores',
    description: 'CSV com múltiplas métricas numéricas agrupadas em uma única coluna por espaços e linhas nulas.',
    buildContent: () => [
      '',
      'Ano,Sales  Operating Income  EBITDA  NET INCOME',
      '2022,51197  5337  7120  3001',
      '',
      '2023,47944  5251  7098  2669',
      '2024,46568  5304  7210  2854',
      ',',
    ].join('\n'),
  },
];
