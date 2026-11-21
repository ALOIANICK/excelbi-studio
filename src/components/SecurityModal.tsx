import React, { useState } from 'react';
import { Eye, EyeOff, Lock, ShieldCheck, X } from 'lucide-react';
import { SecurityConfig } from '../types/dashboard';
import { createPasswordVerifier } from '../services/cryptoService';

interface Props {
  security: SecurityConfig;
  hasActiveSessionPassword: boolean;
  onSaveSecurity: (next: SecurityConfig, rawPassword?: string) => void;
  onLockNow: () => void;
  onClose: () => void;
}

export const SecurityModal: React.FC<Props> = ({
  security,
  hasActiveSessionPassword,
  onSaveSecurity,
  onLockNow,
  onClose,
}) => {
  const [enabled, setEnabled] = useState(security.enabled);
  const [applyWithBases, setApplyWithBases] = useState(security.applyToWithBases);
  const [applyDashOnly, setApplyDashOnly] = useState(security.applyToDashOnly);
  const [hideBases, setHideBases] = useState(security.hideBaseSheetsInExcel);
  const [lockTitle, setLockTitle] = useState(security.lockTitle);
  const [lockSubtitle, setLockSubtitle] = useState(security.lockSubtitle);
  const [hint, setHint] = useState(security.hint || '');
  const [password, setPassword] = useState('');
  const [confirmPwd, setConfirmPwd] = useState('');
  const [showPwd, setShowPwd] = useState(false);
  const [error, setError] = useState('');
  const [saving, setSaving] = useState(false);

  const handleSave = async (e: React.FormEvent) => {
    e.preventDefault();
    setError('');

    if (enabled) {
      const needsNewPassword = !security.passwordVerifier || password.length > 0;
      if (needsNewPassword) {
        if (password.length < 4) {
          setError('Defina uma senha com pelo menos 4 caracteres.');
          return;
        }
        if (password !== confirmPwd) {
          setError('As senhas não coincidem.');
          return;
        }
      }
    }

    setSaving(true);
    try {
      let salt = security.passwordSalt;
      let verifier = security.passwordVerifier;
      if (enabled && password) {
        const created = await createPasswordVerifier(password);
        salt = created.salt;
        verifier = created.verifier;
      }

      onSaveSecurity(
        {
          enabled,
          applyToWithBases: applyWithBases,
          applyToDashOnly: applyDashOnly,
          hideBaseSheetsInExcel: hideBases,
          lockTitle: lockTitle.trim() || 'Dashboard Protegido',
          lockSubtitle:
            lockSubtitle.trim() || 'Digite a senha para acessar este Dashboard.',
          hint: hint.trim(),
          passwordSalt: enabled ? salt : undefined,
          passwordVerifier: enabled ? verifier : undefined,
        },
        enabled && password ? password : undefined,
      );
      onClose();
    } catch {
      setError('Falha ao configurar proteção criptográfica.');
    } finally {
      setSaving(false);
    }
  };

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/70 p-4 backdrop-blur-sm">
      <div className="w-full max-w-lg overflow-hidden rounded-2xl border border-slate-700/80 bg-slate-950 text-slate-100 shadow-2xl">
        <div className="flex items-center justify-between border-b border-slate-800 px-5 py-4">
          <div className="flex items-center gap-3">
            <div className="flex h-10 w-10 items-center justify-center rounded-xl bg-emerald-500/15 text-emerald-400">
              <ShieldCheck className="h-5 w-5" />
            </div>
            <div>
              <h2 className="text-base font-bold text-white">
                Proteção por Senha (AES-256-GCM)
              </h2>
              <p className="text-xs text-slate-400">
                Exige tela de senha ao abrir tanto a versão com bases quanto a cópia só com o Dash.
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

        <form onSubmit={handleSave} className="space-y-4 p-5">
          <label className="flex cursor-pointer items-center justify-between rounded-xl border border-slate-800 bg-slate-900/70 p-3.5">
            <div>
              <div className="text-sm font-semibold text-white">
                Ativar Tela de Senha na Abertura
              </div>
              <div className="text-xs text-slate-400">
                Criptografa os dados exportados com AES-256 e bloqueia a visualização inicial.
              </div>
            </div>
            <input
              type="checkbox"
              checked={enabled}
              onChange={(e) => setEnabled(e.target.checked)}
              className="h-5 w-5 accent-emerald-500"
            />
          </label>

          {enabled && (
            <div className="space-y-3.5">
              <div className="space-y-2 rounded-xl border border-slate-800 bg-slate-900/40 p-3">
                <div className="text-xs font-semibold text-slate-300">
                  Onde exigir a senha?
                </div>
                <label className="flex items-center justify-between text-xs text-slate-300">
                  <span>Versão Completa (Dashboard + Abas das Bases)</span>
                  <input
                    type="checkbox"
                    checked={applyWithBases}
                    onChange={(e) => setApplyWithBases(e.target.checked)}
                    className="accent-emerald-500"
                  />
                </label>
                <label className="flex items-center justify-between text-xs text-slate-300">
                  <span>Versão Só o Dash (Cópia sem bases para envio)</span>
                  <input
                    type="checkbox"
                    checked={applyDashOnly}
                    onChange={(e) => setApplyDashOnly(e.target.checked)}
                    className="accent-emerald-500"
                  />
                </label>
                <label className="flex items-center justify-between text-xs text-slate-300">
                  <span>Ocultar abas das bases no Excel (VeryHidden)</span>
                  <input
                    type="checkbox"
                    checked={hideBases}
                    onChange={(e) => setHideBases(e.target.checked)}
                    className="accent-emerald-500"
                  />
                </label>
              </div>

              <div className="grid grid-cols-1 gap-2.5 sm:grid-cols-2">
                <div>
                  <label className="mb-1 block text-xs text-slate-400">
                    {security.passwordVerifier ? 'Nova Senha (ou deixe vazio)' : 'Definir Senha'}
                  </label>
                  <div className="relative">
                    <input
                      type={showPwd ? 'text' : 'password'}
                      value={password}
                      onChange={(e) => setPassword(e.target.value)}
                      placeholder={hasActiveSessionPassword ? '••••••••' : 'Mín. 4 caracteres'}
                      className="w-full rounded-xl border border-slate-700 bg-slate-900 px-3 py-2 pr-9 text-xs text-white outline-none focus:border-emerald-500"
                    />
                    <button
                      type="button"
                      onClick={() => setShowPwd((v) => !v)}
                      className="absolute right-2.5 top-1/2 -translate-y-1/2 text-slate-400"
                    >
                      {showPwd ? <EyeOff className="h-3.5 w-3.5" /> : <Eye className="h-3.5 w-3.5" />}
                    </button>
                  </div>
                </div>
                <div>
                  <label className="mb-1 block text-xs text-slate-400">Confirmar Senha</label>
                  <input
                    type={showPwd ? 'text' : 'password'}
                    value={confirmPwd}
                    onChange={(e) => setConfirmPwd(e.target.value)}
                    placeholder="Repita a senha"
                    className="w-full rounded-xl border border-slate-700 bg-slate-900 px-3 py-2 text-xs text-white outline-none focus:border-emerald-500"
                  />
                </div>
              </div>

              <div className="grid grid-cols-1 gap-2.5 sm:grid-cols-2">
                <div>
                  <label className="mb-1 block text-xs text-slate-400">Título da Tela de Senha</label>
                  <input
                    value={lockTitle}
                    onChange={(e) => setLockTitle(e.target.value)}
                    className="w-full rounded-xl border border-slate-700 bg-slate-900 px-3 py-2 text-xs text-white outline-none focus:border-indigo-500"
                  />
                </div>
                <div>
                  <label className="mb-1 block text-xs text-slate-400">Dica (opcional)</label>
                  <input
                    value={hint}
                    onChange={(e) => setHint(e.target.value)}
                    placeholder="Ex: Senha da reunião mensal"
                    className="w-full rounded-xl border border-slate-700 bg-slate-900 px-3 py-2 text-xs text-white outline-none focus:border-indigo-500"
                  />
                </div>
              </div>

              <div>
                <label className="mb-1 block text-xs text-slate-400">Mensagem de Boas-Vindas</label>
                <input
                  value={lockSubtitle}
                  onChange={(e) => setLockSubtitle(e.target.value)}
                  className="w-full rounded-xl border border-slate-700 bg-slate-900 px-3 py-2 text-xs text-white outline-none focus:border-indigo-500"
                />
              </div>
            </div>
          )}

          {error && (
            <div className="rounded-xl border border-rose-500/40 bg-rose-500/10 px-3 py-2 text-xs text-rose-300">
              {error}
            </div>
          )}

          <div className="flex items-center justify-between gap-2 pt-2">
            {security.enabled && security.passwordVerifier ? (
              <button
                type="button"
                onClick={() => {
                  onClose();
                  onLockNow();
                }}
                className="flex items-center gap-1.5 rounded-xl border border-amber-500/40 bg-amber-500/10 px-3.5 py-2 text-xs font-semibold text-amber-300 hover:bg-amber-500/20"
              >
                <Lock className="h-3.5 w-3.5" />
                Testar Tela de Senha
              </button>
            ) : (
              <div />
            )}

            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={onClose}
                className="rounded-xl border border-slate-700 px-4 py-2 text-xs font-medium text-slate-300 hover:bg-slate-800"
              >
                Cancelar
              </button>
              <button
                type="submit"
                disabled={saving}
                className="rounded-xl bg-emerald-600 px-5 py-2 text-xs font-semibold text-white hover:bg-emerald-500 disabled:opacity-60"
              >
                {saving ? 'Salvando...' : 'Salvar Segurança'}
              </button>
            </div>
          </div>
        </form>
      </div>
    </div>
  );
};
