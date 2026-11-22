import React, { useState } from 'react';
import { Eye, EyeOff, Lock, ShieldCheck } from 'lucide-react';
import { SecurityConfig } from '../types/dashboard';
import { verifyPassword } from '../services/cryptoService';

interface Props {
  security: SecurityConfig;
  projectName: string;
  onUnlock: (password: string) => void | Promise<void>;
}

export const LockScreen: React.FC<Props> = ({ security, projectName, onUnlock }) => {
  const [password, setPassword] = useState('');
  const [showPwd, setShowPwd] = useState(false);
  const [error, setError] = useState('');
  const [checking, setChecking] = useState(false);

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!password) {
      setError('Digite a senha para continuar.');
      return;
    }
    setChecking(true);
    setError('');
    try {
      if (security.passwordSalt && security.passwordVerifier) {
        const ok = await verifyPassword(password, security.passwordSalt, security.passwordVerifier);
        if (!ok) {
          setError('Senha incorreta. Verifique e tente novamente.');
          setChecking(false);
          return;
        }
      }
      await onUnlock(password);
    } catch {
      setError('Senha incorreta ou falha ao descriptografar este arquivo.');
    } finally {
      setChecking(false);
    }
  };

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-950 p-4">
      <div
        className="pointer-events-none absolute inset-0 opacity-60"
        style={{
          background:
            'radial-gradient(circle at 20% 20%, rgba(99, 102, 241, 0.25), transparent 45%), radial-gradient(circle at 80% 80%, rgba(34, 211, 238, 0.2), transparent 45%)',
        }}
      />

      <div className="relative w-full max-w-md rounded-3xl border border-slate-700/60 bg-slate-900/90 p-8 shadow-2xl backdrop-blur-xl">
        <div className="mx-auto mb-5 flex h-16 w-16 items-center justify-center rounded-2xl bg-gradient-to-br from-indigo-500 to-cyan-400 shadow-lg shadow-indigo-500/30">
          <Lock className="h-8 w-8 text-white" />
        </div>

        <div className="text-center">
          <span className="inline-flex items-center gap-1.5 rounded-full border border-indigo-400/30 bg-indigo-500/15 px-3 py-1 text-[11px] font-semibold text-indigo-300">
            <ShieldCheck className="h-3.5 w-3.5" />
            Protegido com AES-256-GCM • {projectName}
          </span>
          <h1 className="mt-4 text-2xl font-bold text-white">
            {security.lockTitle || 'Dashboard Protegido'}
          </h1>
          <p className="mt-1.5 text-sm text-slate-400">
            {security.lockSubtitle || 'Insira a senha para liberar a visualização do dashboard.'}
          </p>
        </div>

        <form onSubmit={handleSubmit} className="mt-6 space-y-4">
          <div className="relative">
            <input
              type={showPwd ? 'text' : 'password'}
              value={password}
              onChange={(e) => {
                setPassword(e.target.value);
                setError('');
              }}
              placeholder="Digite a senha de acesso..."
              autoFocus
              className="w-full rounded-xl border border-slate-700 bg-slate-950/80 px-4 py-3 pr-11 text-sm text-white placeholder-slate-500 outline-none transition focus:border-indigo-500 focus:ring-2 focus:ring-indigo-500/30"
            />
            <button
              type="button"
              onClick={() => setShowPwd((v) => !v)}
              className="absolute right-3 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-200"
            >
              {showPwd ? <EyeOff className="h-4 w-4" /> : <Eye className="h-4 w-4" />}
            </button>
          </div>

          {error && (
            <div className="rounded-xl border border-rose-500/40 bg-rose-500/10 px-3 py-2 text-xs text-rose-300">
              {error}
            </div>
          )}

          <button
            type="submit"
            disabled={checking}
            className="w-full rounded-xl bg-gradient-to-r from-indigo-500 to-cyan-500 py-3 text-sm font-semibold text-white shadow-lg shadow-indigo-500/25 transition hover:brightness-110 disabled:opacity-60"
          >
            {checking ? 'Validando credencial...' : 'Desbloquear Dashboard'}
          </button>
        </form>

        {security.hint && (
          <p className="mt-4 text-center text-xs text-slate-400">
            Dica: <span className="text-slate-200">{security.hint}</span>
          </p>
        )}
      </div>
    </div>
  );
};
