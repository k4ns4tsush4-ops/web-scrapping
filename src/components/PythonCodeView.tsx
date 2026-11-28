import React, { useState } from 'react';
import { Check, Copy, Download } from 'lucide-react';
import normalizadorPy from '../../python/normalizador_pandas.py?raw';
import scrappingCompatPy from '../../python/scrapping_compat.py?raw';

const FIXES_APPLIED = [
  {
    title: 'Correção de Regex Corrompida (\\x08 -> \\b)',
    detail:
      'As linhas 108, 112, 210 e 373 do script original continham o caractere de controle ASCII backspace (0x08) em vez de \\b (word boundary), impedindo o reconhecimento de anos e meses.',
  },
  {
    title: 'Eliminação Automática de Linhas/Colunas Vazias e Unnamed',
    detail:
      'O novo módulo normalizador_pandas.py padroniza nulos/separadores (---, nan, vazios), executa dropna(how="all") nos dois eixos, promove a linha real de cabeçalho e substitui colunas Unnamed.',
  },
  {
    title: 'Desmembramento de Células e Colunas Juntas',
    detail:
      'Valores concatenados por pipes (|), ponto e vírgula (;), barras (/), múltiplos espaços (46568  47944) e notas de rodapé (Goodwill (6.1)) são separados em colunas independentes.',
  },
  {
    title: 'Parser Numérico Locale-Aware (EN e PT/EU)',
    detail:
      'parse_number_locale trata corretamente milhares e decimais em inglês (46,568.50), português/europeu (24.180,50) e negativos contábeis entre parênteses (511), evitando multiplicar decimais por 100.',
  },
  {
    title: 'Merge Seguro com Suporte a --normalize-dir',
    detail:
      'merge_and_sync_project_files limpa planilhas CSV/XLSX antigas antes do upsert e impede que strings vazias sobrescrevam dados válidos durante o groupby().first().',
  },
];

function downloadTextFile(content: string, filename: string) {
  const blob = new Blob([content], { type: 'text/x-python;charset=utf-8;' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  URL.revokeObjectURL(url);
}

export const PythonCodeView: React.FC = () => {
  const [activeFile, setActiveFile] = useState<'normalizador' | 'scraper'>('normalizador');
  const [copied, setCopied] = useState(false);

  const code = activeFile === 'normalizador' ? normalizadorPy : scrappingCompatPy;
  const filename = activeFile === 'normalizador' ? 'normalizador_pandas.py' : 'scrapping_compat.py';

  const handleCopy = async () => {
    await navigator.clipboard.writeText(code);
    setCopied(true);
    setTimeout(() => setCopied(false), 1800);
  };

  return (
    <div className="space-y-6">
      <section className="bg-white border border-slate-200 rounded-lg p-6">
        <h2 className="text-base font-semibold text-slate-900 pb-4 border-b border-slate-200">
          Correções Aplicadas ao Código Python (Pandas)
        </h2>
        <div className="pt-4 grid grid-cols-1 md:grid-cols-2 gap-x-8 gap-y-5">
          {FIXES_APPLIED.map((item, idx) => (
            <div key={idx}>
              <h3 className="text-sm font-semibold text-slate-900">
                0{idx + 1}. {item.title}
              </h3>
              <p className="text-xs text-slate-600 mt-1 leading-relaxed">{item.detail}</p>
            </div>
          ))}
        </div>
      </section>

      <section className="bg-white border border-slate-200 rounded-lg overflow-hidden">
        <div className="px-5 py-3.5 border-b border-slate-200 flex flex-wrap items-center justify-between gap-3">
          <div className="inline-flex items-center gap-1 p-1 bg-slate-100 rounded-md">
            <button
              type="button"
              onClick={() => setActiveFile('normalizador')}
              className={`px-3 py-1.5 text-xs font-medium rounded transition-colors whitespace-nowrap shrink-0 ${
                activeFile === 'normalizador'
                  ? 'bg-white text-slate-900 shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              normalizador_pandas.py
            </button>
            <button
              type="button"
              onClick={() => setActiveFile('scraper')}
              className={`px-3 py-1.5 text-xs font-medium rounded transition-colors whitespace-nowrap shrink-0 ${
                activeFile === 'scraper'
                  ? 'bg-white text-slate-900 shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              scrapping_compat.py
            </button>
          </div>

          <div className="flex items-center gap-2 shrink-0">
            <button
              type="button"
              onClick={handleCopy}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-md hover:bg-slate-50 transition-colors whitespace-nowrap shrink-0"
            >
              {copied ? (
                <>
                  <Check className="w-3.5 h-3.5 text-green-700" aria-hidden="true" />
                  Copiado
                </>
              ) : (
                <>
                  <Copy className="w-3.5 h-3.5" aria-hidden="true" />
                  Copiar Código
                </>
              )}
            </button>
            <button
              type="button"
              onClick={() => downloadTextFile(code, filename)}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-white bg-blue-700 rounded-md hover:bg-blue-800 transition-colors whitespace-nowrap shrink-0"
            >
              <Download className="w-3.5 h-3.5" aria-hidden="true" />
              Baixar {filename}
            </button>
          </div>
        </div>

        <pre className="p-5 bg-slate-950 text-slate-100 text-xs font-mono overflow-x-auto max-h-[520px] leading-relaxed">
          <code>{code}</code>
        </pre>
      </section>
    </div>
  );
};
