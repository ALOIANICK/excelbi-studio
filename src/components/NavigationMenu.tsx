import React, { useState } from 'react';
import {
  Activity,
  BarChart3,
  Copy,
  FileSpreadsheet,
  Layers,
  LayoutDashboard,
  PieChart,
  Plus,
  Table2,
  Trash2,
} from 'lucide-react';
import { DashboardPage, DashboardTheme, NavigationConfig } from '../types/dashboard';

const PAGE_ICONS: Record<string, React.FC<{ className?: string }>> = {
  LayoutDashboard,
  Table2,
  Activity,
  BarChart3,
  PieChart,
  Layers,
  FileSpreadsheet,
};

interface Props {
  pages: DashboardPage[];
  activePageId: string;
  navigation: NavigationConfig;
  theme: DashboardTheme;
  editMode: boolean;
  onSelectPage: (pageId: string) => void;
  onAddPage: () => void;
  onDuplicatePage?: (pageId: string) => void;
  onRenamePage: (pageId: string, name: string) => void;
  onDeletePage: (pageId: string) => void;
}

export const NavigationMenu: React.FC<Props> = ({
  pages,
  activePageId,
  navigation,
  theme,
  editMode,
  onSelectPage,
  onAddPage,
  onDuplicatePage,
  onRenamePage,
  onDeletePage,
}) => {
  const [editingId, setEditingId] = useState<string | null>(null);
  const [draftName, setDraftName] = useState('');

  if (navigation.style === 'hidden') return null;

  const isLightMenu =
    theme.mode === 'light' &&
    theme.id !== 'ocean-slate' &&
    theme.id !== 'saint-gobain-light';
  const menuText = isLightMenu ? '#0f172a' : '#f8fafc';
  const menuMuted = isLightMenu ? '#64748b' : '#94a3b8';

  const startRename = (page: DashboardPage) => {
    if (!editMode) return;
    setEditingId(page.id);
    setDraftName(page.name);
  };

  const commitRename = () => {
    if (editingId && draftName.trim()) {
      onRenamePage(editingId, draftName.trim());
    }
    setEditingId(null);
  };

  if (navigation.style === 'floating-pills') {
    const posClass = navigation.position === 'bottom' ? 'bottom-4' : 'top-16';
    return (
      <div
        className={`fixed left-1/2 z-30 flex -translate-x-1/2 items-center gap-1.5 rounded-full border px-2 py-1.5 shadow-2xl backdrop-blur-xl ${posClass}`}
        style={{
          backgroundColor: theme.menuBg,
          borderColor: theme.menuBorder,
          color: menuText,
        }}
      >
        {pages.map((p) => {
          const Icon = PAGE_ICONS[p.icon] ?? LayoutDashboard;
          const active = p.id === activePageId;
          return (
            <button
              key={p.id}
              onClick={() => onSelectPage(p.id)}
              onDoubleClick={() => startRename(p)}
              className="flex items-center gap-1.5 rounded-full px-3.5 py-1.5 text-xs font-medium transition-all"
              style={{
                backgroundColor: active ? theme.accentColor : 'transparent',
                color: active ? '#ffffff' : menuText,
                opacity: active ? 1 : 0.78,
              }}
            >
              <Icon className="h-3.5 w-3.5" />
              <span>{p.name}</span>
            </button>
          );
        })}
        {editMode && (
          <button
            onClick={onAddPage}
            title="Nova página"
            className="flex h-7 w-7 items-center justify-center rounded-full border border-dashed border-slate-500/50 hover:border-indigo-400 hover:text-indigo-400"
          >
            <Plus className="h-3.5 w-3.5" />
          </button>
        )}
      </div>
    );
  }

  if (navigation.style === 'topbar') {
    return (
      <div
        className="flex shrink-0 flex-wrap items-center justify-between gap-3 border-b px-5 py-2.5 backdrop-blur-xl"
        style={{
          backgroundColor: theme.menuBg,
          borderColor: theme.menuBorder,
          color: menuText,
        }}
      >
        {navigation.showLogo && (
          <div className="flex items-center gap-2.5">
            <div
              className="flex h-8 w-8 items-center justify-center rounded-xl text-xs font-black text-white shadow"
              style={{ backgroundColor: theme.accentColor }}
            >
              BI
            </div>
            <div>
              <div className="text-sm font-bold leading-tight">{navigation.brandTitle}</div>
              <div className="text-[10px]" style={{ color: menuMuted }}>
                {navigation.brandSubtitle}
              </div>
            </div>
          </div>
        )}

        <div className="flex flex-wrap items-center gap-1.5">
          {pages.map((p) => {
            const Icon = PAGE_ICONS[p.icon] ?? LayoutDashboard;
            const active = p.id === activePageId;
            return (
              <div key={p.id} className="group flex items-center">
                {editingId === p.id ? (
                  <input
                    value={draftName}
                    onChange={(e) => setDraftName(e.target.value)}
                    onBlur={commitRename}
                    onKeyDown={(e) => e.key === 'Enter' && commitRename()}
                    autoFocus
                    className="w-32 rounded-lg border border-indigo-400 bg-slate-900 px-2 py-1 text-xs text-white outline-none"
                  />
                ) : (
                  <button
                    onClick={() => onSelectPage(p.id)}
                    onDoubleClick={() => startRename(p)}
                    className="flex items-center gap-1.5 rounded-lg px-3 py-1.5 text-xs font-medium transition-all"
                    style={{
                      backgroundColor: active ? theme.accentColor : 'transparent',
                      color: active ? '#ffffff' : menuText,
                    }}
                  >
                    <Icon className="h-3.5 w-3.5" />
                    <span>{p.name}</span>
                  </button>
                )}
              </div>
            );
          })}
          {editMode && (
            <button
              onClick={onAddPage}
              className="flex items-center gap-1 rounded-lg border border-dashed border-slate-500/50 px-2.5 py-1.5 text-xs hover:border-indigo-400 hover:text-indigo-400"
            >
              <Plus className="h-3.5 w-3.5" />
              Página
            </button>
          )}
        </div>
      </div>
    );
  }

  // Sidebar or Compact Rail
  const isRail = navigation.style === 'rail';
  return (
    <aside
      className="flex shrink-0 flex-col justify-between border-r p-3 backdrop-blur-xl transition-all duration-200"
      style={{
        width: isRail ? 68 : navigation.width || 224,
        backgroundColor: theme.menuBg,
        borderColor: theme.menuBorder,
        color: menuText,
      }}
    >
      <div className="space-y-4">
        {navigation.showLogo && (
          <div className={`flex items-center gap-2.5 px-1.5 py-1 ${isRail ? 'justify-center' : ''}`}>
            <div
              className="flex h-9 w-9 shrink-0 items-center justify-center rounded-xl text-xs font-black text-white shadow-lg"
              style={{
                background: `linear-gradient(135deg, ${theme.accentColor}, #22d3ee)`,
              }}
            >
              BI
            </div>
            {!isRail && (
              <div className="min-w-0">
                <div className="truncate text-sm font-bold leading-tight">
                  {navigation.brandTitle}
                </div>
                <div className="truncate text-[11px]" style={{ color: menuMuted }}>
                  {navigation.brandSubtitle}
                </div>
              </div>
            )}
          </div>
        )}

        <div className="space-y-1">
          {!isRail && (
            <div
              className="px-2 pb-1 text-[10px] font-semibold tracking-wider uppercase"
              style={{ color: menuMuted }}
            >
              Páginas do Dash
            </div>
          )}
          {pages.map((p) => {
            const Icon = PAGE_ICONS[p.icon] ?? LayoutDashboard;
            const active = p.id === activePageId;

            return (
              <div
                key={p.id}
                className="group relative flex items-center"
              >
                {editingId === p.id && !isRail ? (
                  <input
                    value={draftName}
                    onChange={(e) => setDraftName(e.target.value)}
                    onBlur={commitRename}
                    onKeyDown={(e) => e.key === 'Enter' && commitRename()}
                    autoFocus
                    className="w-full rounded-xl border border-indigo-400 bg-slate-900 px-3 py-2 text-xs text-white outline-none"
                  />
                ) : (
                  <button
                    onClick={() => onSelectPage(p.id)}
                    onDoubleClick={() => startRename(p)}
                    title={p.name}
                    className={`flex w-full items-center gap-2.5 rounded-xl px-3 py-2.5 text-xs font-medium transition-all ${
                      isRail ? 'justify-center px-0' : ''
                    }`}
                    style={{
                      backgroundColor: active ? theme.accentColor : 'transparent',
                      color: active ? '#ffffff' : menuText,
                      opacity: active ? 1 : 0.8,
                      boxShadow: active ? `0 6px 18px ${theme.accentColor}40` : undefined,
                    }}
                  >
                    <Icon className="h-4 w-4 shrink-0" />
                    {!isRail && <span className="truncate">{p.name}</span>}
                  </button>
                )}

                {editMode && !isRail && editingId !== p.id && (
                  <div className="absolute right-1.5 hidden items-center gap-0.5 group-hover:flex">
                    {onDuplicatePage && (
                      <button
                        onClick={(e) => {
                          e.stopPropagation();
                          onDuplicatePage(p.id);
                        }}
                        title="Duplicar página inteira (copia todos os visuais)"
                        className="rounded-md p-1 text-sky-300 hover:bg-sky-500/20"
                      >
                        <Copy className="h-3.5 w-3.5" />
                      </button>
                    )}
                    {pages.length > 1 && (
                      <button
                        onClick={(e) => {
                          e.stopPropagation();
                          onDeletePage(p.id);
                        }}
                        title="Excluir página"
                        className="rounded-md p-1 text-rose-300 hover:bg-rose-500/20"
                      >
                        <Trash2 className="h-3.5 w-3.5" />
                      </button>
                    )}
                  </div>
                )}
              </div>
            );
          })}

          {editMode && (
            <button
              onClick={onAddPage}
              title="Adicionar nova página"
              className={`mt-2 flex w-full items-center gap-2 rounded-xl border border-dashed border-slate-500/40 px-3 py-2 text-xs font-medium transition hover:border-indigo-400 hover:text-indigo-400 ${
                isRail ? 'justify-center px-0' : ''
              }`}
              style={{ color: menuMuted }}
            >
              <Plus className="h-4 w-4" />
              {!isRail && <span>Nova Página</span>}
            </button>
          )}
        </div>
      </div>

      {!isRail && editMode && (
        <div
          className="rounded-xl border p-2.5 text-[10px] leading-relaxed"
          style={{ borderColor: theme.menuBorder, color: menuMuted }}
        >
          Dica: clique duplo para renomear página. Use <strong>Ctrl+C / Ctrl+V</strong> para copiar visuais (ou a página inteira) para outra página.
        </div>
      )}
    </aside>
  );
};
