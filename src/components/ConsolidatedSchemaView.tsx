import React, { useState } from 'react';
import { Download } from 'lucide-react';
import { LongRecord, MetricsRow } from '../types/normalizer';
import {
  exportLongWorkbookBuffer,
  exportMetricsWorkbookBuffer,
} from '../utils/pandasNormalizer';

interface ConsolidatedSchemaViewProps {
  metrics: MetricsRow[];
  longRecords: LongRecord[];
}

function downloadBuffer(buf: Uint8Array, filename: string) {
  const blob = new Blob([buf as BlobPart], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  URL.revokeObjectURL(url);
}

function fmtNum(val: number | null, suffix = ''): string {
  if (val === null || !Number.isFinite(val)) return '—';
  return `${val.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}${suffix}`;
}

export const ConsolidatedSchemaView: React.FC<ConsolidatedSchemaViewProps> = ({
  metrics,
  longRecords,
}) => {
  const [activeSchema, setActiveSchema] = useState<'metrics' | 'long'>('metrics');

  return (
    <div className="space-y-6">
      <section className="bg-white border border-slate-200 rounded-lg overflow-hidden">
        <div className="px-5 py-4 border-b border-slate-200 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-4">
          <div className="inline-flex items-center gap-1 p-1 bg-slate-100 rounded-md">
            <button
              type="button"
              onClick={() => setActiveSchema('metrics')}
              className={`px-3 py-1.5 text-xs font-medium rounded transition-colors whitespace-nowrap shrink-0 ${
                activeSchema === 'metrics'
                  ? 'bg-white text-slate-900 shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              Métricas e Margens ({metrics.length} anos)
            </button>
            <button
              type="button"
              onClick={() => setActiveSchema('long')}
              className={`px-3 py-1.5 text-xs font-medium rounded transition-colors whitespace-nowrap shrink-0 ${
                activeSchema === 'long'
                  ? 'bg-white text-slate-900 shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              Dados Padronizados Long ({longRecords.length} registros)
            </button>
          </div>

          <div className="flex items-center gap-2 shrink-0">
            {activeSchema === 'metrics' ? (
              <button
                type="button"
                disabled={metrics.length === 0}
                onClick={() =>
                  downloadBuffer(
                    exportMetricsWorkbookBuffer(metrics),
                    'metricas_e_margens_2020_2025.xlsx'
                  )
                }
                className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-medium text-white bg-blue-700 rounded-md hover:bg-blue-800 disabled:bg-slate-300 transition-colors whitespace-nowrap shrink-0"
              >
                <Download className="w-3.5 h-3.5" aria-hidden="true" />
                Baixar metricas_e_margens_2020_2025.xlsx
              </button>
            ) : (
              <button
                type="button"
                disabled={longRecords.length === 0}
                onClick={() =>
                  downloadBuffer(
                    exportLongWorkbookBuffer(longRecords),
                    'Dados_padronizados_corrigidos.xlsx'
                  )
                }
                className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-medium text-white bg-blue-700 rounded-md hover:bg-blue-800 disabled:bg-slate-300 transition-colors whitespace-nowrap shrink-0"
              >
                <Download className="w-3.5 h-3.5" aria-hidden="true" />
                Baixar Dados_padronizados_corrigidos.xlsx
              </button>
            )}
          </div>
        </div>

        {activeSchema === 'metrics' ? (
          metrics.length === 0 ? (
            <div className="p-10 text-center text-sm text-slate-500">
              Carregue planilhas com anos e indicadores financeiros (Sales, EBITDA, Current Assets, etc.) para visualizar a consolidação automática.
            </div>
          ) : (
            <div className="overflow-x-auto">
              <table className="w-full text-left border-collapse text-xs">
                <thead className="bg-slate-50 border-b border-slate-200">
                  <tr>
                    <th className="py-2.5 px-3 font-semibold text-slate-800">Ano</th>
                    <th className="py-2.5 px-3 font-semibold text-slate-800 text-right">Sales</th>
                    <th className="py-2.5 px-3 font-semibold text-slate-800 text-right">Operating Income</th>
                    <th className="py-2.5 px-3 font-semibold text-slate-800 text-right">EBITDA</th>
                    <th className="py-2.5 px-3 font-semibold text-slate-800 text-right">NET INCOME</th>
                    <th className="py-2.5 px-3 font-semibold text-slate-800 text-right">CURRENT ASSETS</th>
                    <th className="py-2.5 px-3 font-semibold text-slate-800 text-right">Current Liabilities</th>
                    <th className="py-2.5 px-3 font-semibold text-slate-800 text-right">Net Working Capital</th>
                    <th className="py-2.5 px-3 font-semibold text-slate-800 text-right">Margem EBITDA</th>
                    <th className="py-2.5 px-3 font-semibold text-slate-800 text-right">Liquidez Corrente</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 font-mono tabular-nums">
                  {metrics.map((row) => (
                    <tr key={row.Ano} className="hover:bg-slate-50">
                      <td className="py-2.5 px-3 font-semibold text-slate-900">{row.Ano}</td>
                      <td className="py-2.5 px-3 text-right text-slate-800">{fmtNum(row.Sales)}</td>
                      <td className="py-2.5 px-3 text-right text-slate-800">{fmtNum(row['Operating Income'])}</td>
                      <td className="py-2.5 px-3 text-right text-slate-800">{fmtNum(row.EBITDA)}</td>
                      <td className="py-2.5 px-3 text-right text-slate-800">{fmtNum(row['NET INCOME'])}</td>
                      <td className="py-2.5 px-3 text-right text-slate-800">{fmtNum(row['CURRENT ASSETS'])}</td>
                      <td className="py-2.5 px-3 text-right text-slate-800">{fmtNum(row['Current Liabilities'])}</td>
                      <td className="py-2.5 px-3 text-right text-slate-800">{fmtNum(row['Net Working Capital'])}</td>
                      <td className="py-2.5 px-3 text-right text-slate-800">{fmtNum(row['Margem EBITDA (%)'], '%')}</td>
                      <td className="py-2.5 px-3 text-right text-slate-800">{fmtNum(row['Liquidez Corrente (x)'], 'x')}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )
        ) : longRecords.length === 0 ? (
          <div className="p-10 text-center text-sm text-slate-500">
            Nenhum registro longo padronizado disponível. Importe ou carregue planilhas na aba Limpeza.
          </div>
        ) : (
          <div className="overflow-x-auto max-h-[480px]">
            <table className="w-full text-left border-collapse text-xs">
              <thead className="bg-slate-50 sticky top-0 border-b border-slate-200">
                <tr>
                  <th className="py-2.5 px-3 font-semibold text-slate-800 text-right">ID</th>
                  <th className="py-2.5 px-3 font-semibold text-slate-800">Arquivo Origem</th>
                  <th className="py-2.5 px-3 font-semibold text-slate-800 text-right">Ano</th>
                  <th className="py-2.5 px-3 font-semibold text-slate-800">Campo Original</th>
                  <th className="py-2.5 px-3 font-semibold text-slate-800">Nota</th>
                  <th className="py-2.5 px-3 font-semibold text-slate-800">Cabeçalho Coluna</th>
                  <th className="py-2.5 px-3 font-semibold text-slate-800 text-right">Valor Numérico</th>
                  <th className="py-2.5 px-3 font-semibold text-slate-800">Unidade</th>
                  <th className="py-2.5 px-3 font-semibold text-slate-800">Validação</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {longRecords.slice(0, 200).map((rec) => (
                  <tr key={rec.id_registro} className="hover:bg-slate-50">
                    <td className="py-2 px-3 text-right font-mono tabular-nums text-slate-500">
                      {rec.id_registro}
                    </td>
                    <td className="py-2 px-3 text-slate-700 whitespace-nowrap">{rec.arquivo_origem}</td>
                    <td className="py-2 px-3 text-right font-mono tabular-nums text-slate-800">
                      {rec.ano_documento ?? '—'}
                    </td>
                    <td className="py-2 px-3 font-medium text-slate-900">{rec.campo_original}</td>
                    <td className="py-2 px-3 font-mono text-slate-500">{rec.nota_referencia || '—'}</td>
                    <td className="py-2 px-3 text-slate-700">{rec.cabecalho_coluna}</td>
                    <td className="py-2 px-3 text-right font-mono tabular-nums text-slate-900">
                      {rec.valor_numerico !== null ? rec.valor_numerico : '—'}
                    </td>
                    <td className="py-2 px-3 text-slate-600">{rec.unidade_original}</td>
                    <td className="py-2 px-3">
                      <span
                        className={
                          rec.status_validacao === 'validado_estruturalmente'
                            ? 'text-green-700 font-medium'
                            : 'text-amber-700 font-medium'
                        }
                      >
                        {rec.status_validacao === 'validado_estruturalmente'
                          ? 'Validado'
                          : 'Revisar valor'}
                      </span>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </section>
    </div>
  );
};
