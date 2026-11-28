import React, { useState } from 'react';
import { User } from 'firebase/auth';
import { Download, Folder, FileSpreadsheet, LogOut, RefreshCw } from 'lucide-react';
import { DriveFileItem } from '../types/normalizer';
import {
  DEFAULT_DRIVE_FOLDER_URL,
  extractDriveFolderId,
  listDriveFolderRecursive,
} from '../services/driveApi';
import { GoogleSignInButton } from './GoogleSignInButton';

interface DriveBrowserPanelProps {
  user: User | null;
  accessToken: string | null;
  isLoggingIn: boolean;
  onSignIn: () => void;
  onSignOut: () => void;
  onImportDriveFiles: (items: DriveFileItem[]) => Promise<void>;
  isImporting: boolean;
}

export const DriveBrowserPanel: React.FC<DriveBrowserPanelProps> = ({
  user,
  accessToken,
  isLoggingIn,
  onSignIn,
  onSignOut,
  onImportDriveFiles,
  isImporting,
}) => {
  const [folderUrl, setFolderUrl] = useState(DEFAULT_DRIVE_FOLDER_URL);
  const [items, setItems] = useState<DriveFileItem[]>([]);
  const [isLoading, setIsLoading] = useState(false);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);
  const [hasFetched, setHasFetched] = useState(false);

  const handleLoadFolder = async () => {
    if (!accessToken) {
      setErrorMsg('Conecte sua conta Google antes de listar os arquivos do Drive.');
      return;
    }
    const folderId = extractDriveFolderId(folderUrl);
    if (!folderId) {
      setErrorMsg('Informe o link ou ID válido da pasta do Google Drive.');
      return;
    }

    setErrorMsg(null);
    setIsLoading(true);
    try {
      const found = await listDriveFolderRecursive(folderId, accessToken);
      setItems(found);
      setHasFetched(true);
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : 'Erro ao acessar a pasta do Google Drive.');
    } finally {
      setIsLoading(false);
    }
  };

  const supportedDataFiles = items.filter((item) => item.isSupportedData);

  return (
    <div className="space-y-6">
      <section className="bg-white border border-slate-200 rounded-lg p-6">
        <div className="flex flex-col lg:flex-row lg:items-center lg:justify-between gap-4 pb-5 border-b border-slate-200">
          <div>
            <h2 className="text-base font-semibold text-slate-900">
              Conexão com a Pasta do Google Drive
            </h2>
            <p className="text-sm text-slate-600 mt-0.5">
              Leia diretamente os arquivos CSV, XLSX e Planilhas Google da sua pasta para executar a limpeza e normalização em lote.
            </p>
          </div>

          {user && accessToken ? (
            <div className="flex items-center gap-3 shrink-0">
              <span className="text-xs text-slate-600 truncate max-w-[220px]">
                {user.email || user.displayName}
              </span>
              <button
                type="button"
                onClick={onSignOut}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-md hover:bg-slate-50 transition-colors whitespace-nowrap shrink-0"
              >
                <LogOut className="w-3.5 h-3.5" aria-hidden="true" />
                Desconectar
              </button>
            </div>
          ) : (
            <div className="shrink-0">
              <GoogleSignInButton
                onClick={onSignIn}
                disabled={isLoggingIn}
                label={isLoggingIn ? 'Conectando...' : 'Sign in with Google'}
              />
            </div>
          )}
        </div>

        <div className="pt-5 flex flex-col sm:flex-row items-stretch sm:items-end gap-3">
          <div className="flex-1">
            <label
              htmlFor="drive-folder-url"
              className="block text-xs font-medium text-slate-700 mb-1.5"
            >
              URL ou ID da Pasta no Google Drive
            </label>
            <input
              id="drive-folder-url"
              type="text"
              value={folderUrl}
              onChange={(e) => setFolderUrl(e.target.value)}
              placeholder="https://drive.google.com/drive/folders/..."
              className="w-full px-3 py-2 text-sm font-mono bg-white border border-slate-300 rounded-md focus:outline-none focus:border-blue-600"
            />
          </div>
          <button
            type="button"
            onClick={handleLoadFolder}
            disabled={isLoading || !accessToken}
            className="inline-flex items-center justify-center gap-2 px-4 py-2 text-sm font-medium text-white bg-blue-700 rounded-md hover:bg-blue-800 disabled:bg-slate-300 disabled:cursor-not-allowed transition-colors whitespace-nowrap shrink-0"
          >
            <RefreshCw className={`w-4 h-4 ${isLoading ? 'animate-spin' : ''}`} aria-hidden="true" />
            {isLoading ? 'Listando Pasta...' : 'Listar Arquivos da Pasta'}
          </button>
        </div>

        {errorMsg && (
          <div
            role="alert"
            className="mt-4 px-4 py-3 text-sm text-red-800 bg-red-50 border border-red-200 rounded-md"
          >
            {errorMsg}
          </div>
        )}
      </section>

      {hasFetched && (
        <section className="bg-white border border-slate-200 rounded-lg overflow-hidden">
          <div className="px-5 py-4 border-b border-slate-200 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
            <div>
              <h3 className="text-sm font-semibold text-slate-900">
                Arquivos Encontrados ({items.length})
              </h3>
              <p className="text-xs text-slate-500 mt-0.5 tabular-nums">
                {supportedDataFiles.length} arquivo(s) CSV, XLSX ou Planilhas Google compatíveis para limpeza
              </p>
            </div>
            {supportedDataFiles.length > 0 && (
              <button
                type="button"
                disabled={isImporting}
                onClick={() => onImportDriveFiles(supportedDataFiles)}
                className="inline-flex items-center gap-2 px-4 py-2 text-xs font-medium text-white bg-blue-700 rounded-md hover:bg-blue-800 disabled:bg-slate-400 transition-colors whitespace-nowrap shrink-0"
              >
                <Download className="w-3.5 h-3.5" aria-hidden="true" />
                {isImporting
                  ? 'Importando e Normalizando...'
                  : `Importar e Normalizar Todos (${supportedDataFiles.length})`}
              </button>
            )}
          </div>

          {items.length === 0 ? (
            <div className="p-8 text-center text-sm text-slate-500">
              Nenhum arquivo encontrado nesta pasta. Verifique se você possui permissão de leitura na pasta informada.
            </div>
          ) : (
            <div className="overflow-x-auto">
              <table className="w-full text-left border-collapse text-xs">
                <thead className="bg-slate-50 border-b border-slate-200">
                  <tr>
                    <th className="py-2.5 px-4 font-semibold text-slate-700">Nome</th>
                    <th className="py-2.5 px-4 font-semibold text-slate-700">Subpasta</th>
                    <th className="py-2.5 px-4 font-semibold text-slate-700">Tipo</th>
                    <th className="py-2.5 px-4 font-semibold text-slate-700 text-right">Ação</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {items.map((item) => (
                    <tr key={item.id} className="hover:bg-slate-50">
                      <td className="py-2.5 px-4 font-medium text-slate-900 flex items-center gap-2">
                        {item.isFolder ? (
                          <Folder className="w-4 h-4 text-slate-400 shrink-0" aria-hidden="true" />
                        ) : (
                          <FileSpreadsheet className="w-4 h-4 text-blue-700 shrink-0" aria-hidden="true" />
                        )}
                        <span className="truncate max-w-md">{item.name}</span>
                      </td>
                      <td className="py-2.5 px-4 text-slate-500">{item.folderPath}</td>
                      <td className="py-2.5 px-4 text-slate-600 font-mono">
                        {item.isFolder
                          ? 'Pasta'
                          : item.isGoogleSheet
                          ? 'Google Sheets'
                          : item.name.split('.').pop()?.toUpperCase() || 'Arquivo'}
                      </td>
                      <td className="py-2.5 px-4 text-right">
                        {item.isSupportedData ? (
                          <button
                            type="button"
                            disabled={isImporting}
                            onClick={() => onImportDriveFiles([item])}
                            className="px-3 py-1 text-xs font-medium text-blue-700 border border-blue-200 rounded hover:bg-blue-50 transition-colors whitespace-nowrap shrink-0"
                          >
                            Importar e Limpar
                          </button>
                        ) : (
                          <span className="text-slate-400">—</span>
                        )}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
        </section>
      )}
    </div>
  );
};
