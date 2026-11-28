import React, { useMemo, useRef, useState } from 'react';
import { Download, FileSpreadsheet, FolderOpen, Search, Trash2, Upload } from 'lucide-react';
import {
  NormalizationOptions,
  ProcessedFile,
} from '../types/normalizer';
import {
  exportProcessedFileToXlsxBuffer,
  exportSheetToCsvString,
} from '../utils/pandasNormalizer';

interface CleaningWorkspaceProps {
  files: ProcessedFile[];
  selectedFileId: string | null;
  onSelectFile: (id: string) => void;
  onRemoveFile: (id: string) => void;
  onUploadFiles: (fileList: FileList) => void;
  onLoadSamples: () => void;
  onOpenDriveTab: () => void;
  options: NormalizationOptions;
  onChangeOptions: (next: NormalizationOptions) => void;
}

function triggerDownload(blob: Blob, filename: string) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  URL.revokeObjectURL(url);
}

export const CleaningWorkspace: React.FC<CleaningWorkspaceProps> = ({
  files,
  selectedFileId,
  onSelectFile,
  onRemoveFile,
  onUploadFiles,
  onLoadSamples,
  onOpenDriveTab,
  options,
  onChangeOptions,
}) => {
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const [selectedSheetIdx, setSelectedSheetIdx] = useState(0);
  const [viewMode, setViewMode] = useState<'clean' | 'raw' | 'report'>('clean');
  const [searchQuery, setSearchQuery] = useState('');
  const [isDragging, setIsDragging] = useState(false);

  const activeFile = useMemo(
    () => files.find((f) => f.id === selectedFileId) ?? files[0] ?? null,
    [files, selectedFileId]
  );

  const activeSheet = useMemo(() => {
    if (!activeFile || activeFile.sheets.length === 0) return null;
    const safeIdx = selectedSheetIdx < activeFile.sheets.length ? selectedSheetIdx : 0;
    return activeFile.sheets[safeIdx];
  }, [activeFile, selectedSheetIdx]);

  const filteredCleanRows = useMemo(() => {
    if (!activeSheet) return [];
    const q = searchQuery.trim().toLowerCase();
    if (!q) return activeSheet.rows;
    return activeSheet.rows.filter((row) =>
      row.some((cell) => cell.toLowerCase().includes(q))
    );
  }, [activeSheet, searchQuery]);

  const handleToggle = (key: keyof NormalizationOptions) => {
    onChangeOptions({ ...options, [key]: !options[key] });
  };

  const handleDrop = (e: React.DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    setIsDragging(false);
    if (e.dataTransfer.files && e.dataTransfer.files.length > 0) {
      onUploadFiles(e.dataTransfer.files);
    }
  };

  const handleExportCsv = () => {
    if (!activeFile || !activeSheet) return;
    const csvStr = exportSheetToCsvString(activeSheet.headers, activeSheet.rows);
    const base = activeFile.fileName.replace(/\.[^.]+$/, '');
    triggerDownload(
      new Blob([csvStr], { type: 'text/csv;charset=utf-8;' }),
      `${base}_normalizado.csv`
    );
  };

  const handleExportXlsx = () => {
    if (!activeFile) return;
    const buf = exportProcessedFileToXlsxBuffer(activeFile);
    const base = activeFile.fileName.replace(/\.[^.]+$/, '');
    triggerDownload(
      new Blob([buf as BlobPart], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      }),
      `${base}_normalizado.xlsx`
    );
  };

  const ruleControls: Array<{ key: keyof NormalizationOptions; label: string }> = [
    { key: 'dropEmptyRows', label: 'Remover linhas vazias' },
    { key: 'dropEmptyCols', label: 'Remover colunas vazias' },
    { key: 'promoteHeader', label: 'Promover cabeçalho real' },
    { key: 'fixUnnamedCols', label: 'Renomear colunas Unnamed' },
    { key: 'splitConcatenatedCols', label: 'Desmembrar colunas juntas' },
    { key: 'extractFootnoteRefs', label: 'Separar notas (x.y)' },
    { key: 'normalizeLocaleNumbers', label: 'Padronizar números EN/PT' },
  ];

  return (
    <div className="space-y-6">
      {/* Rule Engine Controls */}
      <section className="bg-white border border-slate-200 rounded-lg p-5">
        <div className="flex flex-col lg:flex-row lg:items-center lg:justify-between gap-4 pb-4 border-b border-slate-200">
          <div>
            <h2 className="text-base font-semibold text-slate-900">
              Regras de Limpeza e Normalização Estrutural (Pandas)
            </h2>
            <p className="text-sm text-slate-600 mt-0.5">
              Alterar qualquer regra reprocessa automaticamente todos os arquivos carregados na fila.
            </p>
          </div>
          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <input
              ref={fileInputRef}
              type="file"
              accept=".csv,.xlsx,.xls"
              multiple
              className="hidden"
              onChange={(e) => {
                if (e.target.files && e.target.files.length > 0) {
                  onUploadFiles(e.target.files);
                  e.target.value = '';
                }
              }}
            />
            <button
              type="button"
              onClick={() => fileInputRef.current?.click()}
              className="inline-flex items-center gap-2 px-4 py-2 text-sm font-medium text-slate-700 bg-white border border-slate-300 rounded-md hover:bg-slate-50 transition-colors whitespace-nowrap shrink-0"
            >
              <Upload className="w-4 h-4" aria-hidden="true" />
              Enviar CSV / XLSX
            </button>
            <button
              type="button"
              onClick={onOpenDriveTab}
              className="inline-flex items-center gap-2 px-4 py-2 text-sm font-medium text-slate-700 bg-white border border-slate-300 rounded-md hover:bg-slate-50 transition-colors whitespace-nowrap shrink-0"
            >
              <FolderOpen className="w-4 h-4" aria-hidden="true" />
              Importar do Drive
            </button>
            <button
              type="button"
              onClick={onLoadSamples}
              className="inline-flex items-center gap-2 px-4 py-2 text-sm font-medium text-white bg-blue-700 rounded-md hover:bg-blue-800 transition-colors whitespace-nowrap shrink-0"
            >
              Carregar Lote de Exemplo
            </button>
          </div>
        </div>

        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3 pt-4">
          {ruleControls.map((rule) => (
            <label
              key={rule.key}
              className="flex items-center gap-2.5 text-sm text-slate-700 cursor-pointer select-none py-1"
            >
              <input
                type="checkbox"
                checked={options[rule.key]}
                onChange={() => handleToggle(rule.key)}
                className="w-4 h-4 rounded border-slate-300 text-blue-700 focus:ring-blue-700"
              />
              <span>{rule.label}</span>
            </label>
          ))}
        </div>
      </section>

      {files.length === 0 ? (
        <div
          onDragOver={(e) => {
            e.preventDefault();
            setIsDragging(true);
          }}
          onDragLeave={() => setIsDragging(false)}
          onDrop={handleDrop}
          className={`bg-white border border-dashed rounded-lg p-12 text-center transition-colors ${
            isDragging ? 'border-blue-600 bg-blue-50/40' : 'border-slate-300'
          }`}
        >
          <FileSpreadsheet className="w-10 h-10 text-slate-400 mx-auto mb-3" aria-hidden="true" />
          <h3 className="text-lg font-semibold text-slate-900">
            Nenhum arquivo CSV ou XLSX carregado ainda
          </h3>
          <p className="text-sm text-slate-600 max-w-xl mx-auto mt-1.5">
            Arraste suas planilhas sujas para cá, conecte sua pasta do Google Drive ou carregue o lote de exemplo
            com linhas vazias, colunas Unnamed e células concatenadas para testar a normalização imediatamente.
          </p>
          <div className="mt-6 flex flex-wrap items-center justify-center gap-3">
            <button
              type="button"
              onClick={onLoadSamples}
              className="px-4 py-2 text-sm font-medium text-white bg-blue-700 rounded-md hover:bg-blue-800 transition-colors whitespace-nowrap shrink-0"
            >
              Carregar Lote de Exemplo
            </button>
            <button
              type="button"
              onClick={() => fileInputRef.current?.click()}
              className="px-4 py-2 text-sm font-medium text-slate-700 bg-white border border-slate-300 rounded-md hover:bg-slate-50 transition-colors whitespace-nowrap shrink-0"
            >
              Selecionar Arquivos Locais
            </button>
          </div>
        </div>
      ) : (
        <div
          className="grid grid-cols-1 lg:grid-cols-12 gap-6 items-start"
          onDragOver={(e) => {
            e.preventDefault();
            setIsDragging(true);
          }}
          onDragLeave={() => setIsDragging(false)}
          onDrop={handleDrop}
        >
          {/* File Queue */}
          <aside className="lg:col-span-4 bg-white border border-slate-200 rounded-lg overflow-hidden">
            <div className="px-4 py-3 border-b border-slate-200 flex items-center justify-between">
              <h3 className="text-sm font-semibold text-slate-900">
                Arquivos na Fila ({files.length})
              </h3>
              <button
                type="button"
                onClick={() => fileInputRef.current?.click()}
                className="text-xs font-medium text-blue-700 hover:text-blue-800 whitespace-nowrap shrink-0"
              >
                + Adicionar
              </button>
            </div>
            <ul className="divide-y divide-slate-200">
              {files.map((f) => {
                const isSelected = activeFile?.id === f.id;
                const totalRemoved = f.sheets.reduce(
                  (acc, s) => acc + s.report.emptyRowsRemoved,
                  0
                );
                const totalSplit = f.sheets.reduce(
                  (acc, s) => acc + s.report.columnsSplit.length,
                  0
                );
                const totalUnnamed = f.sheets.reduce(
                  (acc, s) => acc + s.report.unnamedColsFixed,
                  0
                );
                return (
                  <li
                    key={f.id}
                    className={`flex items-start justify-between gap-2 px-4 py-3 transition-colors ${
                      isSelected ? 'bg-blue-50/70' : 'hover:bg-slate-50'
                    }`}
                  >
                    <button
                      type="button"
                      onClick={() => {
                        onSelectFile(f.id);
                        setSelectedSheetIdx(0);
                      }}
                      className="text-left flex-1 min-w-0"
                    >
                      <div className="text-sm font-medium text-slate-900 truncate">
                        {f.fileName}
                      </div>
                      <div className="text-xs text-slate-500 mt-0.5 flex flex-wrap items-center gap-1.5 tabular-nums">
                        <span>{f.fileType.toUpperCase()}</span>
                        <span aria-hidden="true">·</span>
                        <span>{f.sheets.length} aba(s)</span>
                        <span aria-hidden="true">·</span>
                        <span>-{totalRemoved} vazias</span>
                        <span aria-hidden="true">·</span>
                        <span>{totalUnnamed} unnamed</span>
                        <span aria-hidden="true">·</span>
                        <span>{totalSplit} splits</span>
                      </div>
                    </button>
                    <button
                      type="button"
                      onClick={() => onRemoveFile(f.id)}
                      aria-label={`Remover ${f.fileName}`}
                      className="p-1.5 text-slate-400 hover:text-red-600 rounded transition-colors shrink-0"
                    >
                      <Trash2 className="w-4 h-4" aria-hidden="true" />
                    </button>
                  </li>
                );
              })}
            </ul>
          </aside>

          {/* Main Before / After Inspector */}
          <div className="lg:col-span-8 bg-white border border-slate-200 rounded-lg overflow-hidden">
            {activeFile && activeSheet ? (
              <>
                <div className="px-5 py-4 border-b border-slate-200 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-4">
                  <div className="min-w-0">
                    <h3 className="text-base font-semibold text-slate-900 truncate">
                      {activeFile.fileName}
                    </h3>
                    <p className="text-xs text-slate-500 mt-0.5 tabular-nums">
                      Original: {activeSheet.report.originalRows}×{activeSheet.report.originalCols}
                      <span className="mx-1.5" aria-hidden="true">·</span>
                      Limpo: {activeSheet.report.cleanedRows}×{activeSheet.report.cleanedCols}
                      <span className="mx-1.5" aria-hidden="true">·</span>
                      Cabeçalho promovido: linha {activeSheet.report.headerRowPromoted + 1}
                    </p>
                  </div>

                  <div className="flex items-center gap-2 shrink-0">
                    <button
                      type="button"
                      onClick={handleExportCsv}
                      className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-md hover:bg-slate-50 transition-colors whitespace-nowrap shrink-0"
                    >
                      <Download className="w-3.5 h-3.5" aria-hidden="true" />
                      CSV Limpo
                    </button>
                    <button
                      type="button"
                      onClick={handleExportXlsx}
                      className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-white bg-blue-700 rounded-md hover:bg-blue-800 transition-colors whitespace-nowrap shrink-0"
                    >
                      <Download className="w-3.5 h-3.5" aria-hidden="true" />
                      XLSX Limpo
                    </button>
                  </div>
                </div>

                {/* Sheet Tabs + View Switch + Search */}
                <div className="px-5 py-3 bg-slate-50 border-b border-slate-200 flex flex-wrap items-center justify-between gap-3">
                  <div className="flex flex-wrap items-center gap-2">
                    {activeFile.sheets.length > 1 && (
                      <div className="flex items-center gap-1.5 mr-2">
                        <label htmlFor="sheet-select" className="text-xs font-medium text-slate-600">
                          Aba:
                        </label>
                        <select
                          id="sheet-select"
                          value={selectedSheetIdx}
                          onChange={(e) => setSelectedSheetIdx(Number(e.target.value))}
                          className="text-xs bg-white border border-slate-300 rounded px-2 py-1 text-slate-800"
                        >
                          {activeFile.sheets.map((s, idx) => (
                            <option key={s.sheetName} value={idx}>
                              {s.sheetName}
                            </option>
                          ))}
                        </select>
                      </div>
                    )}

                    <div className="inline-flex items-center gap-1 p-0.5 bg-slate-200/70 rounded-md">
                      <button
                        type="button"
                        onClick={() => setViewMode('clean')}
                        className={`px-3 py-1 text-xs font-medium rounded transition-colors whitespace-nowrap shrink-0 ${
                          viewMode === 'clean'
                            ? 'bg-white text-slate-900 shadow-xs'
                            : 'text-slate-600 hover:text-slate-900'
                        }`}
                      >
                        Resultado Limpo
                      </button>
                      <button
                        type="button"
                        onClick={() => setViewMode('raw')}
                        className={`px-3 py-1 text-xs font-medium rounded transition-colors whitespace-nowrap shrink-0 ${
                          viewMode === 'raw'
                            ? 'bg-white text-slate-900 shadow-xs'
                            : 'text-slate-600 hover:text-slate-900'
                        }`}
                      >
                        Bruto Original
                      </button>
                      <button
                        type="button"
                        onClick={() => setViewMode('report')}
                        className={`px-3 py-1 text-xs font-medium rounded transition-colors whitespace-nowrap shrink-0 ${
                          viewMode === 'report'
                            ? 'bg-white text-slate-900 shadow-xs'
                            : 'text-slate-600 hover:text-slate-900'
                        }`}
                      >
                        Diagnóstico
                      </button>
                    </div>
                  </div>

                  {viewMode === 'clean' && (
                    <div className="relative">
                      <Search
                        className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2"
                        aria-hidden="true"
                      />
                      <input
                        type="search"
                        value={searchQuery}
                        onChange={(e) => setSearchQuery(e.target.value)}
                        placeholder="Filtrar linhas..."
                        aria-label="Filtrar linhas normalizadas"
                        className="pl-8 pr-3 py-1 text-xs bg-white border border-slate-300 rounded-md w-48 focus:outline-none focus:border-blue-600"
                      />
                    </div>
                  )}
                </div>

                {viewMode === 'clean' && (
                  <div className="overflow-x-auto max-h-[460px]">
                    {activeSheet.headers.length === 0 ? (
                      <div className="p-8 text-center text-sm text-slate-500">
                        Esta aba não possui linhas ou colunas preenchidas após a limpeza.
                      </div>
                    ) : (
                      <table className="w-full text-left border-collapse text-xs">
                        <thead className="bg-slate-50 sticky top-0 border-b border-slate-200">
                          <tr>
                            <th className="py-2.5 px-3 font-medium text-slate-500 border-r border-slate-200 w-10 text-right tabular-nums">
                              #
                            </th>
                            {activeSheet.headers.map((h, i) => (
                              <th
                                key={`${h}-${i}`}
                                className="py-2.5 px-3 font-semibold text-slate-800 border-r border-slate-200 last:border-r-0 whitespace-nowrap"
                              >
                                {h}
                              </th>
                            ))}
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-100">
                          {filteredCleanRows.slice(0, 200).map((row, rIdx) => (
                            <tr key={rIdx} className="hover:bg-slate-50/80">
                              <td className="py-2 px-3 text-slate-400 border-r border-slate-100 text-right font-mono tabular-nums">
                                {rIdx + 1}
                              </td>
                              {activeSheet.headers.map((_, cIdx) => {
                                const val = row[cIdx] || '';
                                const looksNum =
                                  cIdx > 0 && /^[-+(€$]?\d[\d.,\s%)]*$/.test(val);
                                return (
                                  <td
                                    key={cIdx}
                                    className={`py-2 px-3 border-r border-slate-100 last:border-r-0 whitespace-nowrap ${
                                      looksNum
                                        ? 'text-right font-mono tabular-nums text-slate-800'
                                        : 'text-slate-700'
                                    }`}
                                  >
                                    {val || <span className="text-slate-300">—</span>}
                                  </td>
                                );
                              })}
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    )}
                  </div>
                )}

                {viewMode === 'raw' && (
                  <div className="overflow-x-auto max-h-[460px]">
                    <table className="w-full text-left border-collapse text-xs font-mono">
                      <thead className="bg-slate-50 sticky top-0 border-b border-slate-200">
                        <tr>
                          <th className="py-2 px-3 text-slate-500 border-r border-slate-200 w-12 text-right">
                            Linha
                          </th>
                          {Array.from(
                            { length: activeSheet.report.originalCols },
                            (_, idx) => (
                              <th
                                key={idx}
                                className="py-2 px-3 text-slate-600 border-r border-slate-200 last:border-r-0 whitespace-nowrap"
                              >
                                Col {idx + 1}
                              </th>
                            )
                          )}
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-100">
                        {activeSheet.rawMatrix.slice(0, 150).map((row, rIdx) => {
                          const isAllBlank = row.every((c) => !c.trim());
                          return (
                            <tr
                              key={rIdx}
                              className={isAllBlank ? 'bg-red-50/50 text-red-700' : ''}
                            >
                              <td className="py-1.5 px-3 text-slate-400 border-r border-slate-100 text-right tabular-nums">
                                {rIdx + 1}
                              </td>
                              {Array.from(
                                { length: activeSheet.report.originalCols },
                                (_, cIdx) => (
                                  <td
                                    key={cIdx}
                                    className="py-1.5 px-3 border-r border-slate-100 last:border-r-0 whitespace-nowrap"
                                  >
                                    {row[cIdx] ? (
                                      row[cIdx]
                                    ) : (
                                      <span className="text-slate-300">(vazio)</span>
                                    )}
                                  </td>
                                )
                              )}
                            </tr>
                          );
                        })}
                      </tbody>
                    </table>
                  </div>
                )}

                {viewMode === 'report' && (
                  <div className="p-5 space-y-5 text-sm">
                    <div className="grid grid-cols-2 sm:grid-cols-4 gap-4">
                      <div className="border border-slate-200 rounded-md p-3">
                        <div className="text-xs text-slate-500">Linhas Vazias Removidas</div>
                        <div className="text-xl font-semibold text-slate-900 font-mono tabular-nums mt-1">
                          {activeSheet.report.emptyRowsRemoved}
                        </div>
                      </div>
                      <div className="border border-slate-200 rounded-md p-3">
                        <div className="text-xs text-slate-500">Colunas Vazias Removidas</div>
                        <div className="text-xl font-semibold text-slate-900 font-mono tabular-nums mt-1">
                          {activeSheet.report.emptyColsRemoved}
                        </div>
                      </div>
                      <div className="border border-slate-200 rounded-md p-3">
                        <div className="text-xs text-slate-500">Colunas Unnamed Corrigidas</div>
                        <div className="text-xl font-semibold text-slate-900 font-mono tabular-nums mt-1">
                          {activeSheet.report.unnamedColsFixed}
                        </div>
                      </div>
                      <div className="border border-slate-200 rounded-md p-3">
                        <div className="text-xs text-slate-500">Números Padronizados</div>
                        <div className="text-xl font-semibold text-slate-900 font-mono tabular-nums mt-1">
                          {activeSheet.report.numericCellsParsed}
                        </div>
                      </div>
                    </div>

                    <div className="border-t border-slate-200 pt-4">
                      <h4 className="text-sm font-semibold text-slate-900 mb-2">
                        Desmembramentos Automáticos Aplicados
                      </h4>
                      {activeSheet.report.columnsSplit.length === 0 ? (
                        <p className="text-xs text-slate-500">
                          Nenhuma coluna concatenada exigiu desmembramento nesta aba.
                        </p>
                      ) : (
                        <ul className="space-y-1.5 text-xs font-mono text-slate-700">
                          {activeSheet.report.columnsSplit.map((splitInfo, i) => (
                            <li key={i} className="py-1 px-2.5 bg-slate-50 border border-slate-200 rounded">
                              {splitInfo}
                            </li>
                          ))}
                        </ul>
                      )}
                    </div>
                  </div>
                )}
              </>
            ) : null}
          </div>
        </div>
      )}
    </div>
  );
};
