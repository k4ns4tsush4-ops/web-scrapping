import React, { useCallback, useEffect, useMemo, useState } from 'react';
import { User } from 'firebase/auth';
import JSZip from 'jszip';
import {
  buildLongRecordsFromProcessedFiles,
  exportLongWorkbookBuffer,
  exportMetricsWorkbookBuffer,
  exportProcessedFileToXlsxBuffer,
  exportSheetToCsvString,
  extractMetricsFromProcessedFiles,
  processCsvFile,
  processWorkbookFile,
} from './utils/pandasNormalizer';
import { SAMPLE_MESSY_DATASETS } from './utils/sampleFixtures';
import {
  DEFAULT_NORMALIZATION_OPTIONS,
  DriveFileItem,
  NormalizationOptions,
  ProcessedFile,
} from './types/normalizer';
import {
  initDriveAuth,
  signInWithGoogleDrive,
  signOutGoogleDrive,
} from './services/driveAuth';
import { downloadDriveFile } from './services/driveApi';
import { CleaningWorkspace } from './components/CleaningWorkspace';
import { DriveBrowserPanel } from './components/DriveBrowserPanel';
import { ConsolidatedSchemaView } from './components/ConsolidatedSchemaView';
import { PythonCodeView } from './components/PythonCodeView';
import normalizadorPy from '../python/normalizador_pandas.py?raw';
import scrappingCompatPy from '../python/scrapping_compat.py?raw';

type ActiveTab = 'cleaning' | 'drive' | 'schema' | 'python';

interface RawLoadedInput {
  id: string;
  fileName: string;
  fileType: 'csv' | 'xlsx' | 'gsheet';
  source: 'local' | 'drive' | 'sample';
  content: string | ArrayBuffer;
  driveFileId?: string;
  folderPath?: string;
}

export default function App() {
  const [activeTab, setActiveTab] = useState<ActiveTab>('cleaning');
  const [rawInputs, setRawInputs] = useState<RawLoadedInput[]>([]);
  const [selectedFileId, setSelectedFileId] = useState<string | null>(null);
  const [options, setOptions] = useState<NormalizationOptions>(
    DEFAULT_NORMALIZATION_OPTIONS
  );

  // Google Drive Auth State
  const [user, setUser] = useState<User | null>(null);
  const [accessToken, setAccessToken] = useState<string | null>(null);
  const [isLoggingIn, setIsLoggingIn] = useState(false);
  const [isImportingDrive, setIsImportingDrive] = useState(false);
  const [statusMessage, setStatusMessage] = useState<{
    kind: 'info' | 'error';
    text: string;
  } | null>(null);

  useEffect(() => {
    const unsubscribe = initDriveAuth(
      (authedUser, token) => {
        setUser(authedUser);
        setAccessToken(token);
      },
      () => {
        setUser(null);
        setAccessToken(null);
      }
    );
    return () => unsubscribe();
  }, []);

  const handleLoadSamples = useCallback(() => {
    const loaded: RawLoadedInput[] = SAMPLE_MESSY_DATASETS.map((ds, idx) => ({
      id: `sample-${ds.fileName}-${idx}`,
      fileName: ds.fileName,
      fileType: ds.fileType,
      source: 'sample',
      content: ds.buildContent(),
      folderPath: ds.folderPath,
    }));
    setRawInputs(loaded);
    setSelectedFileId(loaded[0]?.id ?? null);
    setStatusMessage({
      kind: 'info',
      text: `${loaded.length} arquivos de exemplo carregados e normalizados automaticamente.`,
    });
  }, []);

  useEffect(() => {
    const params = new URLSearchParams(window.location.search);
    if (params.get('autostart') === '1') {
      handleLoadSamples();
    }
  }, [handleLoadSamples]);

  const processedFiles: ProcessedFile[] = useMemo(() => {
    return rawInputs.map((item) => {
      if (item.fileType === 'csv') {
        return processCsvFile(
          item.fileName,
          item.content as string,
          item.source,
          options,
          { driveFileId: item.driveFileId, folderPath: item.folderPath }
        );
      }
      return processWorkbookFile(
        item.fileName,
        item.content as ArrayBuffer,
        item.source,
        item.fileType,
        options,
        { driveFileId: item.driveFileId, folderPath: item.folderPath }
      );
    });
  }, [rawInputs, options]);

  // Keep original IDs stable across option re-runs so selection persists
  const filesWithStableIds = useMemo(() => {
    return processedFiles.map((pf, idx) => ({
      ...pf,
      id: rawInputs[idx]?.id ?? pf.id,
    }));
  }, [processedFiles, rawInputs]);

  const metrics = useMemo(
    () => extractMetricsFromProcessedFiles(filesWithStableIds),
    [filesWithStableIds]
  );

  const longRecords = useMemo(
    () => buildLongRecordsFromProcessedFiles(filesWithStableIds),
    [filesWithStableIds]
  );

  const summaryStats = useMemo(() => {
    let emptyRowsRemoved = 0;
    let unnamedFixed = 0;
    let columnsSplit = 0;
    for (const f of filesWithStableIds) {
      for (const s of f.sheets) {
        emptyRowsRemoved += s.report.emptyRowsRemoved;
        unnamedFixed += s.report.unnamedColsFixed;
        columnsSplit += s.report.columnsSplit.length;
      }
    }
    return {
      filesCount: filesWithStableIds.length,
      emptyRowsRemoved,
      unnamedFixed,
      columnsSplit,
    };
  }, [filesWithStableIds]);

  const handleUploadLocalFiles = async (fileList: FileList) => {
    const additions: RawLoadedInput[] = [];
    for (const file of Array.from(fileList)) {
      const low = file.name.toLowerCase();
      if (low.endsWith('.csv')) {
        const text = await file.text();
        additions.push({
          id: `local-${file.name}-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
          fileName: file.name,
          fileType: 'csv',
          source: 'local',
          content: text,
        });
      } else if (low.endsWith('.xlsx') || low.endsWith('.xls')) {
        const buf = await file.arrayBuffer();
        additions.push({
          id: `local-${file.name}-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
          fileName: file.name,
          fileType: 'xlsx',
          source: 'local',
          content: buf,
        });
      }
    }
    if (additions.length > 0) {
      setRawInputs((prev) => [...prev, ...additions]);
      setSelectedFileId(additions[0].id);
      setStatusMessage({
        kind: 'info',
        text: `${additions.length} arquivo(s) local(is) importado(s) e normalizado(s).`,
      });
    }
  };

  const handleRemoveFile = (id: string) => {
    setRawInputs((prev) => {
      const next = prev.filter((f) => f.id !== id);
      if (selectedFileId === id) {
        setSelectedFileId(next[0]?.id ?? null);
      }
      return next;
    });
  };

  const handleGoogleSignIn = async () => {
    setIsLoggingIn(true);
    setStatusMessage(null);
    try {
      const res = await signInWithGoogleDrive();
      if (res) {
        setUser(res.user);
        setAccessToken(res.accessToken);
        setStatusMessage({
          kind: 'info',
          text: `Conectado ao Google Drive como ${res.user.email || res.user.displayName}.`,
        });
      }
    } catch (err) {
      setStatusMessage({
        kind: 'error',
        text: err instanceof Error ? err.message : 'Falha na autenticação com o Google Drive.',
      });
    } finally {
      setIsLoggingIn(false);
    }
  };

  const handleGoogleSignOut = async () => {
    await signOutGoogleDrive();
    setUser(null);
    setAccessToken(null);
  };

  const handleImportDriveFiles = async (items: DriveFileItem[]) => {
    if (!accessToken) {
      setStatusMessage({
        kind: 'error',
        text: 'Conecte-se com sua conta Google antes de importar arquivos do Drive.',
      });
      return;
    }

    setIsImportingDrive(true);
    setStatusMessage(null);
    const additions: RawLoadedInput[] = [];

    try {
      for (const item of items) {
        const downloaded = await downloadDriveFile(item, accessToken);
        const id = `drive-${item.id}-${Date.now()}`;
        if (downloaded.kind === 'csv') {
          additions.push({
            id,
            fileName: item.name,
            fileType: 'csv',
            source: 'drive',
            content: downloaded.text,
            driveFileId: item.id,
            folderPath: item.folderPath,
          });
        } else {
          const finalName = item.isGoogleSheet && !item.name.endsWith('.xlsx')
            ? `${item.name}.xlsx`
            : item.name;
          additions.push({
            id,
            fileName: finalName,
            fileType: item.isGoogleSheet ? 'gsheet' : 'xlsx',
            source: 'drive',
            content: downloaded.buffer,
            driveFileId: item.id,
            folderPath: item.folderPath,
          });
        }
      }

      if (additions.length > 0) {
        setRawInputs((prev) => [...prev, ...additions]);
        setSelectedFileId(additions[0].id);
        setActiveTab('cleaning');
        setStatusMessage({
          kind: 'info',
          text: `${additions.length} arquivo(s) importado(s) do Google Drive e limpo(s) com sucesso.`,
        });
      }
    } catch (err) {
      setStatusMessage({
        kind: 'error',
        text: err instanceof Error ? err.message : 'Erro ao baixar arquivos do Google Drive.',
      });
    } finally {
      setIsImportingDrive(false);
    }
  };

  const handleExportBundleZip = async () => {
    const zip = new JSZip();
    const pyFolder = zip.folder('python');
    pyFolder?.file('normalizador_pandas.py', normalizadorPy);
    pyFolder?.file('scrapping_compat.py', scrappingCompatPy);

    if (filesWithStableIds.length > 0) {
      const cleanFolder = zip.folder('dados_normalizados');
      for (const pf of filesWithStableIds) {
        const baseName = pf.fileName.replace(/\.[^.]+$/, '');
        if (pf.fileType === 'csv' && pf.sheets[0]) {
          cleanFolder?.file(
            `${baseName}_normalizado.csv`,
            exportSheetToCsvString(pf.sheets[0].headers, pf.sheets[0].rows)
          );
        } else {
          cleanFolder?.file(
            `${baseName}_normalizado.xlsx`,
            exportProcessedFileToXlsxBuffer(pf)
          );
        }
      }

      const consolidated = zip.folder('consolidado_pipeline');
      if (metrics.length > 0) {
        consolidated?.file(
          'metricas_e_margens_2020_2025.xlsx',
          exportMetricsWorkbookBuffer(metrics)
        );
      }
      if (longRecords.length > 0) {
        consolidated?.file(
          'Dados_padronizados_corrigidos.xlsx',
          exportLongWorkbookBuffer(longRecords)
        );
      }
    }

    const blob = await zip.generateAsync({ type: 'blob' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = 'saint_gobain_etl_normalizado.zip';
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
  };

  const navItems: Array<{ id: ActiveTab; label: string }> = [
    { id: 'cleaning', label: 'Limpeza' },
    { id: 'drive', label: 'Google Drive' },
    { id: 'schema', label: 'Esquema' },
    { id: 'python', label: 'Código Pandas' },
  ];

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 flex flex-col">
      {/* Top Bar Contract: 3 zones separated by gap-8 on desktop, accessible nav on mobile */}
      <header className="bg-white border-b border-slate-200 sticky top-0 z-30">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 h-14 sm:h-16 flex items-center justify-between gap-4 md:gap-8">
          <a
            href="#top"
            onClick={(e) => {
              e.preventDefault();
              setActiveTab('cleaning');
            }}
            className="text-base sm:text-lg font-bold tracking-tight text-slate-900 whitespace-nowrap shrink-0"
          >
            Saint-Gobain ETL
          </a>

          <nav aria-label="Navegação principal" className="hidden md:flex items-center gap-6">
            {navItems.map((item) => {
              const isActive = activeTab === item.id;
              return (
                <button
                  key={item.id}
                  type="button"
                  onClick={() => setActiveTab(item.id)}
                  aria-current={isActive ? 'page' : undefined}
                  className={`text-sm font-medium py-5 border-b-2 transition-colors whitespace-nowrap shrink-0 ${
                    isActive
                      ? 'border-blue-700 text-blue-700'
                      : 'border-transparent text-slate-600 hover:text-slate-900'
                  }`}
                >
                  {item.label}
                </button>
              );
            })}
          </nav>

          <div className="shrink-0">
            <button
              type="button"
              onClick={handleExportBundleZip}
              className="px-3 sm:px-4 py-2 text-xs font-medium text-white bg-blue-700 rounded-md hover:bg-blue-800 transition-colors whitespace-nowrap shrink-0"
            >
              Exportar Pacote ZIP
            </button>
          </div>
        </div>

        <nav
          aria-label="Navegação principal móvel"
          className="md:hidden border-t border-slate-200 px-4 flex items-center gap-4 overflow-x-auto"
        >
          {navItems.map((item) => {
            const isActive = activeTab === item.id;
            return (
              <button
                key={item.id}
                type="button"
                onClick={() => setActiveTab(item.id)}
                aria-current={isActive ? 'page' : undefined}
                className={`text-xs font-medium py-2.5 border-b-2 transition-colors whitespace-nowrap shrink-0 ${
                  isActive
                    ? 'border-blue-700 text-blue-700'
                    : 'border-transparent text-slate-600 hover:text-slate-900'
                }`}
              >
                {item.label}
              </button>
            );
          })}
        </nav>
      </header>

      <main className="max-w-7xl w-full mx-auto px-6 py-8 space-y-6 flex-1">
        {/* Page Heading + KPI Summary Strip */}
        <section className="space-y-5">
          <div>
            <h1 className="text-2xl font-bold tracking-tight text-slate-900 text-balance">
              Limpeza Estrutural e Normalização de Planilhas Financeiras
            </h1>
            <p className="text-sm text-slate-600 mt-1 max-w-3xl">
              Remove linhas e colunas vazias, corrige cabeçalhos Unnamed, desmembra colunas concatenadas e gera saídas padronizadas compatíveis com pandas para o pipeline Saint-Gobain.
            </p>
          </div>

          <div className="grid grid-cols-2 lg:grid-cols-4 gap-4">
            <div className="bg-white border border-slate-200 rounded-lg px-4 py-3.5">
              <div className="text-xs text-slate-500">Arquivos Processados</div>
              <div className="text-2xl font-semibold text-slate-900 font-mono tabular-nums mt-1">
                {summaryStats.filesCount}
              </div>
            </div>
            <div className="bg-white border border-slate-200 rounded-lg px-4 py-3.5">
              <div className="text-xs text-slate-500">Linhas Vazias Removidas</div>
              <div className="text-2xl font-semibold text-slate-900 font-mono tabular-nums mt-1">
                {summaryStats.emptyRowsRemoved}
              </div>
            </div>
            <div className="bg-white border border-slate-200 rounded-lg px-4 py-3.5">
              <div className="text-xs text-slate-500">Colunas Unnamed Corrigidas</div>
              <div className="text-2xl font-semibold text-slate-900 font-mono tabular-nums mt-1">
                {summaryStats.unnamedFixed}
              </div>
            </div>
            <div className="bg-white border border-slate-200 rounded-lg px-4 py-3.5">
              <div className="text-xs text-slate-500">Colunas Desmembradas</div>
              <div className="text-2xl font-semibold text-slate-900 font-mono tabular-nums mt-1">
                {summaryStats.columnsSplit}
              </div>
            </div>
          </div>
        </section>

        {statusMessage && (
          <div
            role={statusMessage.kind === 'error' ? 'alert' : 'status'}
            className={`px-4 py-3 text-sm rounded-md border flex items-center justify-between gap-4 ${
              statusMessage.kind === 'error'
                ? 'bg-red-50 border-red-200 text-red-800'
                : 'bg-blue-50 border-blue-200 text-blue-900'
            }`}
          >
            <span>{statusMessage.text}</span>
            <button
              type="button"
              onClick={() => setStatusMessage(null)}
              className="text-xs font-medium underline shrink-0"
            >
              Dispensar
            </button>
          </div>
        )}

        {activeTab === 'cleaning' && (
          <CleaningWorkspace
            files={filesWithStableIds}
            selectedFileId={selectedFileId}
            onSelectFile={setSelectedFileId}
            onRemoveFile={handleRemoveFile}
            onUploadFiles={handleUploadLocalFiles}
            onLoadSamples={handleLoadSamples}
            onOpenDriveTab={() => setActiveTab('drive')}
            options={options}
            onChangeOptions={setOptions}
          />
        )}

        {activeTab === 'drive' && (
          <DriveBrowserPanel
            user={user}
            accessToken={accessToken}
            isLoggingIn={isLoggingIn}
            onSignIn={handleGoogleSignIn}
            onSignOut={handleGoogleSignOut}
            onImportDriveFiles={handleImportDriveFiles}
            isImporting={isImportingDrive}
          />
        )}

        {activeTab === 'schema' && (
          <ConsolidatedSchemaView metrics={metrics} longRecords={longRecords} />
        )}

        {activeTab === 'python' && <PythonCodeView />}
      </main>
    </div>
  );
}
