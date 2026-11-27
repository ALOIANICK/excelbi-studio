import React, { useState } from 'react';
import {
  CheckCircle2,
  Download,
  FileSpreadsheet,
  Globe,
  Lock,
  Save,
  ShieldCheck,
  X,
} from 'lucide-react';
import { DashboardProject } from '../types/dashboard';
import { exportProjectToExcelFile } from '../services/workbookIO';
import { downloadStandaloneHtml } from '../services/htmlExporter';
import { saveProjectToExcelWorkbook } from '../services/excelBridge';
import { encryptJsonPayload } from '../services/cryptoService';

interface Props {
  project: DashboardProject;
  excelConnected: boolean;
  sessionPassword: string;
  onRequestSecurityModal: () => void;
  onClose: () => void;
}

export const ExportModal: React.FC<Props> = ({
  project,
  excelConnected,
  sessionPassword,
  onRequestSecurityModal,
  onClose,
}) => {
  const [manualPassword, setManualPassword] = useState(sessionPassword);
  const [busy, setBusy] = useState<string | null>(null);
  const [feedback, setFeedback] = useState<string>('');

  const effectivePassword = manualPassword || sessionPassword;
  const needsPasswordWarning = project.security.enabled && !effectivePassword;

  const runAction = async (key: string, fn: () => Promise<void>, successText: string) => {
    setBusy(key);
    setFeedback('');
    try {
      await fn();
      setFeedback(successText);
    } catch (err) {
      setFeedback(err instanceof Error ? `Erro: ${err.message}` : 'Erro ao exportar.');
    } finally {
      setBusy(null);
    }
  };

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/75 p-4 backdrop-blur-sm">
      <div className="w-full max-w-3xl overflow-hidden rounded-2xl border border-slate-700/80 bg-slate-950 text-slate-100 shadow-2xl">
        <div className="flex items-center justify-between border-b border-slate-800 px-5 py-4">
          <div className="flex items-center gap-3">
            <div className="flex h-10 w-10 items-center justify-center rounded-xl bg-emerald-500/15 text-emerald-400">
              <Download className="h-5 w-5" />
            </div>
            <div>
              <h2 className="text-base font-bold text-white">
                Publicar, Salvar & Enviar Dashboard
              </h2>
              <p className="text-xs text-slate-400">
                Escolha entre salvar a versão completa com as bases ou gerar uma cópia só com o Dashboard para enviar com segurança.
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

        <div className="space-y-4 p-5">
          {/* Security status banner */}
          <div className="flex flex-wrap items-center justify-between gap-3 rounded-xl border border-slate-800 bg-slate-900/70 px-4 py-3">
            <div className="flex items-center gap-2.5">
              {project.security.enabled ? (
                <ShieldCheck className="h-5 w-5 text-emerald-400" />
              ) : (
                <Lock className="h-5 w-5 text-slate-400" />
              )}
              <div>
                <div className="text-xs font-semibold text-white">
                  {project.security.enabled
                    ? 'Proteção por Senha AES-256 ATIVA'
                    : 'Sem senha configurada (Acesso Livre)'}
                </div>
                <div className="text-[11px] text-slate-400">
                  {project.security.enabled
                    ? `Com Bases: ${project.security.applyToWithBases ? 'Protegido' : 'Livre'} • Só o Dash: ${project.security.applyToDashOnly ? 'Protegido' : 'Livre'}`
                    : 'Você pode adicionar uma tela de senha antes de exportar.'}
                </div>
              </div>
            </div>

            <button
              onClick={() => {
                onClose();
                onRequestSecurityModal();
              }}
              className="rounded-lg border border-slate-700 bg-slate-800 px-3 py-1.5 text-xs font-medium text-slate-200 hover:border-emerald-500/50"
            >
              Configurar Senha
            </button>
          </div>

          {needsPasswordWarning && (
            <div className="rounded-xl border border-amber-500/40 bg-amber-500/10 p-3">
              <div className="mb-1.5 text-xs font-semibold text-amber-300">
                Confirme a senha de criptografia para gerar os arquivos protegidos:
              </div>
              <input
                type="password"
                value={manualPassword}
                onChange={(e) => setManualPassword(e.target.value)}
                placeholder="Digite a senha configurada..."
                className="w-full rounded-lg border border-amber-500/40 bg-slate-950 px-3 py-2 text-xs text-white outline-none"
              />
            </div>
          )}

          {/* 3 Export Cards */}
          <div className="grid grid-cols-1 gap-3 md:grid-cols-3">
            {/* Option 1: Standalone Interactive HTML (Só o Dash) */}
            <div className="flex flex-col justify-between rounded-2xl border border-indigo-500/40 bg-indigo-500/8 p-4">
              <div>
                <div className="mb-2 flex items-center justify-between">
                  <div className="flex h-9 w-9 items-center justify-center rounded-xl bg-indigo-500/20 text-indigo-300">
                    <Globe className="h-5 w-5" />
                  </div>
                  <span className="rounded-full bg-indigo-500/25 px-2 py-0.5 text-[10px] font-bold text-indigo-200">
                    MELHOR P/ ENVIO
                  </span>
                </div>
                <h3 className="text-sm font-bold text-white">
                  Só o Dash — Interativo (.html)
                </h3>
                <p className="mt-1.5 text-xs leading-relaxed text-slate-300">
                  Arquivo único <strong>100% offline</strong> sem as bases originais. Qualquer gestor abre no navegador com gráficos interativos, filtros, regressões e <strong>tela de senha AES-256</strong> sem instalar nada!
                </p>
              </div>
              <button
                disabled={busy !== null || needsPasswordWarning}
                onClick={() =>
                  runAction(
                    'html',
                    () =>
                      downloadStandaloneHtml(project, {
                        password: effectivePassword,
                        includeRawSheets: false,
                      }),
                    '✅ Dashboard Interativo (.html) gerado com sucesso!',
                  )
                }
                className="mt-4 w-full rounded-xl bg-indigo-600 py-2.5 text-xs font-semibold text-white transition hover:bg-indigo-500 disabled:opacity-50"
              >
                {busy === 'html' ? 'Gerando .html...' : 'Baixar Só o Dash (.html)'}
              </button>
            </div>

            {/* Option 2: Excel Só o Dash (Sem Bases) */}
            <div className="flex flex-col justify-between rounded-2xl border border-cyan-500/35 bg-cyan-500/6 p-4">
              <div>
                <div className="mb-2 flex items-center justify-between">
                  <div className="flex h-9 w-9 items-center justify-center rounded-xl bg-cyan-500/20 text-cyan-300">
                    <FileSpreadsheet className="h-5 w-5" />
                  </div>
                  <span className="rounded-full bg-cyan-500/20 px-2 py-0.5 text-[10px] font-bold text-cyan-200">
                    SEM BASES
                  </span>
                </div>
                <h3 className="text-sm font-bold text-white">
                  Cópia Excel Só o Dash (.xlsx)
                </h3>
                <p className="mt-1.5 text-xs leading-relaxed text-slate-300">
                  Cria um novo arquivo <code>.xlsx</code> contendo <strong>somente o Dashboard</strong> (KPIs, matrizes, regressões e estado embutido), removendo 100% das abas com dados brutos originais.
                </p>
              </div>
              <button
                disabled={busy !== null || needsPasswordWarning}
                onClick={() =>
                  runAction(
                    'xlsx-dash',
                    () =>
                      exportProjectToExcelFile(project, {
                        mode: 'dash-only',
                        password: effectivePassword,
                      }),
                    '✅ Cópia .xlsx Só o Dash (sem bases) baixada!',
                  )
                }
                className="mt-4 w-full rounded-xl bg-cyan-600 py-2.5 text-xs font-semibold text-white transition hover:bg-cyan-500 disabled:opacity-50"
              >
                {busy === 'xlsx-dash' ? 'Gerando .xlsx...' : 'Baixar .xlsx Só o Dash'}
              </button>
            </div>

            {/* Option 3: Excel Completo Com Bases */}
            <div className="flex flex-col justify-between rounded-2xl border border-emerald-500/35 bg-emerald-500/6 p-4">
              <div>
                <div className="mb-2 flex items-center justify-between">
                  <div className="flex h-9 w-9 items-center justify-center rounded-xl bg-emerald-500/20 text-emerald-300">
                    <Save className="h-5 w-5" />
                  </div>
                  <span className="rounded-full bg-emerald-500/20 px-2 py-0.5 text-[10px] font-bold text-emerald-200">
                    COMPLETO
                  </span>
                </div>
                <h3 className="text-sm font-bold text-white">
                  Excel Completo + Bases (.xlsx)
                </h3>
                <p className="mt-1.5 text-xs leading-relaxed text-slate-300">
                  Salva o Dashboard ao lado das abas originais integradas (com suporte a ocultar abas da base como <code>VeryHidden</code> quando a senha estiver ativa).
                </p>
              </div>
              <button
                disabled={busy !== null || needsPasswordWarning}
                onClick={() =>
                  runAction(
                    'xlsx-full',
                    () =>
                      exportProjectToExcelFile(project, {
                        mode: 'with-bases',
                        password: effectivePassword,
                      }),
                    '✅ Arquivo completo .xlsx (Dash + Bases) baixado!',
                  )
                }
                className="mt-4 w-full rounded-xl bg-emerald-600 py-2.5 text-xs font-semibold text-white transition hover:bg-emerald-500 disabled:opacity-50"
              >
                {busy === 'xlsx-full' ? 'Salvando .xlsx...' : 'Salvar .xlsx Com Bases'}
              </button>
            </div>
          </div>

          {/* Direct save inside Excel if running as Add-in */}
          {excelConnected && (
            <button
              disabled={busy !== null || needsPasswordWarning}
              onClick={() =>
                runAction(
                  'save-excel',
                  async () => {
                    const lightProject: DashboardProject = {
                      ...project,
                      sheets: project.sheets.map((s) => ({ ...s, rows: [] })),
                    };
                    const encrypted =
                      project.security.enabled && effectivePassword
                        ? await encryptJsonPayload(lightProject, effectivePassword)
                        : undefined;
                    await saveProjectToExcelWorkbook(lightProject, encrypted, {
                      applyHiddenSheets:
                        project.security.enabled && project.security.hideBaseSheetsInExcel,
                    });
                  },
                  '✅ Dashboard salvo diretamente nesta pasta de trabalho do Excel!',
                )
              }
              className="flex w-full items-center justify-center gap-2 rounded-xl border border-emerald-500/40 bg-emerald-500/15 py-2.5 text-xs font-semibold text-emerald-300 hover:bg-emerald-500/25"
            >
              <CheckCircle2 className="h-4 w-4" />
              Salvar Estado Direto na Pasta de Trabalho Atual do Excel
            </button>
          )}

          {feedback && (
            <div className="rounded-xl border border-emerald-500/30 bg-emerald-500/10 px-4 py-2.5 text-center text-xs font-medium text-emerald-300">
              {feedback}
            </div>
          )}
        </div>
      </div>
    </div>
  );
};
