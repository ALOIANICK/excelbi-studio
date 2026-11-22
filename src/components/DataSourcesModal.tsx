import React, { useState } from 'react';
import {
  CheckCircle2,
  Database,
  FileSpreadsheet,
  RefreshCw,
  Upload,
  X,
} from 'lucide-react';
import { WorkbookSheet } from '../types/dashboard';
import { parseExcelFileToSheets } from '../services/workbookIO';
import { readAllExcelSheets } from '../services/excelBridge';

interface Props {
  sheets: WorkbookSheet[];
  excelConnected: boolean;
  onSyncExcel?: () => Promise<WorkbookSheet[]>;
  onUpdateSheets: (sheets: WorkbookSheet[]) => void;
  onClose: () => void;
}

export const DataSourcesModal: React.FC<Props> = ({
  sheets,
  excelConnected,
  onSyncExcel,
  onUpdateSheets,
  onClose,
}) => {
  const [previewId, setPreviewId] = useState<string>(sheets[0]?.id ?? '');
  const [loading, setLoading] = useState(false);
  const [statusMsg, setStatusMsg] = useState('');

  const previewSheet = sheets.find((s) => s.id === previewId) ?? sheets[0];

  const toggleIntegrated = (id: string) => {
    onUpdateSheets(
      sheets.map((s) => (s.id === id ? { ...s, integrated: !s.integrated } : s)),
    );
  };

  const handleSyncExcel = async () => {
    setLoading(true);
    setStatusMsg('');
    try {
      const liveSheets = onSyncExcel ? await onSyncExcel() : await readAllExcelSheets();
      onUpdateSheets(liveSheets);
      if (liveSheets[0]) setPreviewId(liveSheets[0].id);
      setStatusMsg(`✅ ${liveSheets.length} aba(s) sincronizada(s) direto do Microsoft Excel!`);
    } catch (err) {
      setStatusMsg(err instanceof Error ? err.message : 'Erro ao ler abas do Excel.');
    } finally {
      setLoading(false);
    }
  };

  const handleImportFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setLoading(true);
    setStatusMsg('');
    try {
      const parsed = await parseExcelFileToSheets(file);
      if (parsed.length === 0) {
        setStatusMsg('Nenhuma aba com dados encontrada no arquivo.');
      } else {
        onUpdateSheets(parsed);
        setPreviewId(parsed[0].id);
        setStatusMsg(`✅ Arquivo "${file.name}" importado com ${parsed.length} aba(s)!`);
      }
    } catch (err) {
      setStatusMsg(err instanceof Error ? err.message : 'Erro ao importar arquivo Excel.');
    } finally {
      setLoading(false);
    }
  };

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/70 p-4 backdrop-blur-sm">
      <div className="flex max-h-[88vh] w-full max-w-5xl flex-col overflow-hidden rounded-2xl border border-slate-700/80 bg-slate-950 text-slate-100 shadow-2xl">
        {/* Header */}
        <div className="flex items-center justify-between border-b border-slate-800 px-5 py-4">
          <div className="flex items-center gap-3">
            <div className="flex h-10 w-10 items-center justify-center rounded-xl bg-cyan-500/15 text-cyan-400">
              <Database className="h-5 w-5" />
            </div>
            <div>
              <h2 className="text-base font-bold text-white">
                Integração de Abas do Excel
              </h2>
              <p className="text-xs text-slate-400">
                Escolha exatamente quais abas da planilha serão conectadas aos gráficos, matrizes e fórmulas do Dashboard.
              </p>
            </div>
          </div>
          <button
            onClick={onClose}
            className="rounded-lg p-1.5 text-slate-400 hover:bg-slate-800 hover:text-white"
          >
            <X className="h-5 w-5" />
          </button>
        </div>

        {/* Action bar */}
        <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-800 bg-slate-900/50 px-5 py-3">
          <div className="flex flex-wrap items-center gap-2">
            {excelConnected && (
              <button
                onClick={handleSyncExcel}
                disabled={loading}
                className="flex items-center gap-1.5 rounded-xl bg-emerald-600 px-3.5 py-2 text-xs font-semibold text-white hover:bg-emerald-500 disabled:opacity-60"
              >
                <RefreshCw className={`h-3.5 w-3.5 ${loading ? 'animate-spin' : ''}`} />
                Sincronizar Abas do Excel Atual
              </button>
            )}

            <label className="flex cursor-pointer items-center gap-1.5 rounded-xl bg-indigo-600 px-3.5 py-2 text-xs font-semibold text-white hover:bg-indigo-500">
              <Upload className="h-3.5 w-3.5" />
              Importar Planilha (.xlsx / .xls / .csv)
              <input
                type="file"
                accept=".xlsx,.xls,.csv"
                onChange={handleImportFile}
                className="hidden"
              />
            </label>
          </div>

          {statusMsg && <span className="text-xs text-emerald-300">{statusMsg}</span>}
        </div>

        {/* Body split */}
        <div className="grid min-h-0 flex-1 grid-cols-1 md:grid-cols-12">
          {/* Left: Sheet checklist */}
          <div className="space-y-2 overflow-y-auto border-r border-slate-800 p-4 md:col-span-4">
            <div className="text-[11px] font-semibold tracking-wider text-slate-400 uppercase">
              Abas Disponíveis ({sheets.length})
            </div>
            {sheets.map((s) => {
              const isPreview = previewSheet?.id === s.id;
              return (
                <div
                  key={s.id}
                  onClick={() => setPreviewId(s.id)}
                  className={`cursor-pointer rounded-xl border p-3 transition ${
                    isPreview
                      ? 'border-indigo-500 bg-indigo-500/12'
                      : 'border-slate-800 bg-slate-900/60 hover:border-slate-700'
                  }`}
                >
                  <div className="flex items-start justify-between gap-2">
                    <div className="flex items-center gap-2 min-w-0">
                      <FileSpreadsheet className="h-4 w-4 shrink-0 text-emerald-400" />
                      <span className="truncate text-sm font-semibold text-white">
                        {s.name}
                      </span>
                    </div>
                    <input
                      type="checkbox"
                      checked={s.integrated}
                      onClick={(e) => e.stopPropagation()}
                      onChange={() => toggleIntegrated(s.id)}
                      className="mt-0.5 h-4 w-4 accent-indigo-500"
                      title="Integrar esta aba no Dashboard"
                    />
                  </div>
                  <div className="mt-1.5 flex items-center justify-between text-[11px] text-slate-400">
                    <span>
                      {s.rows.length} linhas • {s.columns.length} colunas
                    </span>
                    {s.integrated && (
                      <span className="inline-flex items-center gap-1 text-emerald-400 font-medium">
                        <CheckCircle2 className="h-3 w-3" /> Integrada
                      </span>
                    )}
                  </div>
                </div>
              );
            })}
          </div>

          {/* Right: Preview table */}
          <div className="flex min-h-0 flex-col p-4 md:col-span-8">
            {previewSheet ? (
              <>
                <div className="mb-3 flex flex-wrap items-center justify-between gap-2">
                  <div>
                    <h3 className="text-sm font-bold text-white">
                      Prévia da Aba: {previewSheet.name}
                    </h3>
                    <div className="mt-1 flex flex-wrap gap-1.5">
                      {previewSheet.columns.map((c) => (
                        <span
                          key={c.name}
                          className="rounded-md border border-slate-700 bg-slate-900 px-2 py-0.5 text-[10px] text-slate-300"
                        >
                          {c.name}{' '}
                          <span className="text-indigo-400">({c.type})</span>
                        </span>
                      ))}
                    </div>
                  </div>
                </div>

                <div className="min-h-0 flex-1 overflow-auto rounded-xl border border-slate-800">
                  <table className="w-full border-collapse text-xs">
                    <thead>
                      <tr className="sticky top-0 bg-slate-900 text-left text-slate-400">
                        {previewSheet.columns.map((c) => (
                          <th
                            key={c.name}
                            className="border-b border-slate-800 px-3 py-2 font-semibold whitespace-nowrap"
                          >
                            {c.name}
                          </th>
                        ))}
                      </tr>
                    </thead>
                    <tbody>
                      {previewSheet.rows.slice(0, 25).map((row, idx) => (
                        <tr
                          key={idx}
                          className="border-b border-slate-800/60 hover:bg-slate-900/60"
                        >
                          {previewSheet.columns.map((c) => (
                            <td
                              key={c.name}
                              className="px-3 py-1.5 text-slate-200 whitespace-nowrap"
                            >
                              {String(row[c.name] ?? '')}
                            </td>
                          ))}
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </>
            ) : (
              <div className="flex h-full items-center justify-center text-sm text-slate-500">
                Selecione uma aba para visualizar os dados.
              </div>
            )}
          </div>
        </div>

        {/* Footer */}
        <div className="flex items-center justify-between border-t border-slate-800 bg-slate-900/50 px-5 py-3">
          <span className="text-xs text-slate-400">
            {sheets.filter((s) => s.integrated).length} de {sheets.length} aba(s) integrada(s) ao Dashboard.
          </span>
          <button
            onClick={onClose}
            className="rounded-xl bg-indigo-600 px-5 py-2 text-xs font-semibold text-white hover:bg-indigo-500"
          >
            Concluir & Aplicar
          </button>
        </div>
      </div>
    </div>
  );
};
