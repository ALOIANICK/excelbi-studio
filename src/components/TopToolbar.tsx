import React, { useState } from 'react';
import {
  Activity,
  BarChart2,
  BarChart3,
  Calendar,
  Check,
  ClipboardCopy,
  ClipboardPaste,
  Database,
  Download,
  Eye,
  FilePlus2,
  Filter,
  Gauge,
  Grid,
  LineChart,
  Loader2,
  Lock,
  Maximize2,
  Minimize2,
  Monitor,
  Pencil,
  PieChart,
  Plus,
  RefreshCw,
  ScatterChart,
  Search,
  ShieldCheck,
  Sparkles,
  Table2,
  Type,
  Unlock,
} from 'lucide-react';
import { WidgetType } from '../types/dashboard';

interface Props {
  projectName: string;
  excelConnected: boolean;
  integratedSheetsCount: number;
  editMode: boolean;
  securityEnabled: boolean;
  activeFilterCount: number;
  isFullscreen: boolean;
  saveStatus?: 'idle' | 'saving' | 'saved' | 'error';
  refreshingData?: boolean;
  hasCopiedLayout?: boolean;
  onRefreshData?: () => void;
  onCopyLayout?: () => void;
  onPasteLayout?: () => void;
  onChangeProjectName: (name: string) => void;
  onToggleEditMode: () => void;
  onToggleFullscreen: () => void;
  onResetToStarter: () => void;
  onAddWidget: (type: WidgetType, preset?: 'dateRange' | 'search') => void;
  onOpenDataSources: () => void;
  onOpenSecurity: () => void;
  onOpenExport: () => void;
  onLockNow: () => void;
  onClearAllFilters: () => void;
  onExpandFullscreen?: () => void;
}

const VISUAL_CATALOG: {
  type: WidgetType;
  preset?: 'dateRange' | 'search';
  label: string;
  desc: string;
  icon: React.FC<{ className?: string }>;
}[] = [
  { type: 'kpi', label: 'Card KPI', desc: 'Soma ou fórmula Excel', icon: Sparkles },
  { type: 'slicer', preset: 'search', label: 'Filtro de Pesquisa', desc: 'Buscar por nome / texto', icon: Search },
  { type: 'slicer', preset: 'dateRange', label: 'Filtro de Data', desc: 'De / Até + Trimestres', icon: Calendar },
  { type: 'slicer', label: 'Filtro (Slicer)', desc: 'Botões, lista ou slider', icon: Filter },
  { type: 'bar', label: 'Colunas', desc: 'Comparação vertical', icon: BarChart3 },
  { type: 'horizontalBar', label: 'Barras', desc: 'Ranking horizontal', icon: BarChart2 },
  { type: 'line', label: 'Linha', desc: 'Série temporal + regressão', icon: LineChart },
  { type: 'area', label: 'Área', desc: 'Tendência + previsão', icon: Activity },
  { type: 'combo', label: 'Combinado', desc: 'Barra + Linha (2 métricas)', icon: BarChart3 },
  { type: 'donut', label: 'Rosca', desc: 'Participação %', icon: PieChart },
  { type: 'pie', label: 'Pizza', desc: 'Distribuição clássica', icon: PieChart },
  { type: 'scatter', label: 'Dispersão', desc: 'Correlação & Regressão', icon: ScatterChart },
  { type: 'matrix', label: 'Matriz (Pivot)', desc: 'Hierarquia + Múltiplos valores', icon: Grid },
  { type: 'table', label: 'Tabela', desc: 'Pesquisa + Barra de dados', icon: Table2 },
  { type: 'gauge', label: 'Velocímetro', desc: 'Atingimento de meta', icon: Gauge },
  { type: 'funnel', label: 'Funil', desc: 'Etapas / Conversão', icon: BarChart2 },
  { type: 'treemap', label: 'Treemap', desc: 'Blocos proporcionais', icon: Grid },
  { type: 'radar', label: 'Radar', desc: 'Multidimensional', icon: Activity },
  { type: 'text', label: 'Texto / Título', desc: 'Cabeçalho com fórmulas', icon: Type },
];

export const TopToolbar: React.FC<Props> = ({
  projectName,
  excelConnected,
  integratedSheetsCount,
  editMode,
  securityEnabled,
  activeFilterCount,
  isFullscreen,
  saveStatus = 'idle',
  refreshingData = false,
  hasCopiedLayout = false,
  onRefreshData,
  onCopyLayout,
  onPasteLayout,
  onChangeProjectName,
  onToggleEditMode,
  onToggleFullscreen,
  onResetToStarter,
  onAddWidget,
  onOpenDataSources,
  onOpenSecurity,
  onOpenExport,
  onLockNow,
  onClearAllFilters,
  onExpandFullscreen,
}) => {
  const [showAddMenu, setShowAddMenu] = useState(false);

  return (
    <header className="relative z-[100] flex h-13 shrink-0 items-center justify-between gap-2 border-b border-slate-800 bg-slate-950 px-3 text-slate-100">
      {/* Left: Brand + Project Name + Host Badge */}
      <div className="flex min-w-0 items-center gap-2.5">
        <div className="flex h-8 w-8 shrink-0 items-center justify-center rounded-xl bg-gradient-to-br from-indigo-500 via-sky-500 to-emerald-400 text-xs font-black text-white shadow">
          BI
        </div>

        <input
          value={projectName}
          onChange={(e) => onChangeProjectName(e.target.value)}
          className="w-40 truncate rounded-lg border border-transparent bg-transparent px-1.5 py-1 text-sm font-bold text-white outline-none hover:border-slate-700 focus:border-indigo-500 focus:bg-slate-900 sm:w-52"
          title="Clique para renomear o Dashboard"
        />

        <span
          className={`hidden items-center gap-1 rounded-full border px-2 py-0.5 text-[10px] font-semibold lg:inline-flex ${
            excelConnected
              ? 'border-emerald-500/40 bg-emerald-500/15 text-emerald-300'
              : 'border-sky-500/40 bg-sky-500/15 text-sky-300'
          }`}
        >
          <span
            className={`h-1.5 w-1.5 rounded-full ${
              excelConnected ? 'bg-emerald-400' : 'bg-sky-400'
            }`}
          />
          {excelConnected ? 'Conectado ao Excel' : 'Modo Studio / Preview'}
        </span>

        {excelConnected && saveStatus !== 'idle' && (
          <span
            className={`hidden items-center gap-1 rounded-full border px-2 py-0.5 text-[10px] font-medium xl:inline-flex ${
              saveStatus === 'saving'
                ? 'border-sky-500/35 bg-sky-500/10 text-sky-300'
                : saveStatus === 'saved'
                  ? 'border-emerald-500/30 bg-emerald-500/10 text-emerald-300'
                  : 'border-rose-500/35 bg-rose-500/10 text-rose-300'
            }`}
            title="Salvamento automático direto na pasta de trabalho do Excel"
          >
            {saveStatus === 'saving' ? (
              <>
                <Loader2 className="h-2.5 w-2.5 animate-spin" />
                Salvando...
              </>
            ) : saveStatus === 'saved' ? (
              <>
                <Check className="h-2.5 w-2.5" />
                Salvo no Excel
              </>
            ) : (
              'Erro ao salvar'
            )}
          </span>
        )}
      </div>

      {/* Center/Right: Actions */}
      <div className="flex items-center gap-1.5">
        {activeFilterCount > 0 && (
          <button
            onClick={onClearAllFilters}
            className="flex items-center gap-1 rounded-lg border border-amber-500/40 bg-amber-500/15 px-2.5 py-1.5 text-xs font-semibold text-amber-300 hover:bg-amber-500/25"
          >
            Limpar {activeFilterCount} filtro(s)
          </button>
        )}

        {/* Add Visual dropdown */}
        {editMode && (
          <div className="relative">
            <button
              onClick={() => setShowAddMenu((v) => !v)}
              className="flex items-center gap-1.5 rounded-lg bg-indigo-600 px-3 py-1.5 text-xs font-semibold text-white shadow-sm transition hover:bg-indigo-500"
            >
              <Plus className="h-3.5 w-3.5" />
              <span>Novo Visual</span>
            </button>

            {showAddMenu && (
              <>
                <div
                  className="fixed inset-0 z-[105]"
                  onClick={() => setShowAddMenu(false)}
                />
                <div className="absolute right-0 top-10 z-[110] grid max-h-[80vh] w-[440px] max-w-[92vw] grid-cols-2 gap-1.5 overflow-y-auto rounded-2xl border border-slate-700 bg-slate-900/98 p-3 shadow-2xl backdrop-blur-xl">
                  {VISUAL_CATALOG.map((item) => {
                    const Icon = item.icon;
                    return (
                      <button
                        key={`${item.type}-${item.preset || 'default'}`}
                        onClick={() => {
                          onAddWidget(item.type, item.preset);
                          setShowAddMenu(false);
                        }}
                        className="flex items-center gap-2.5 rounded-xl border border-slate-800 bg-slate-950/70 p-2 text-left transition hover:border-indigo-500/60 hover:bg-indigo-500/10"
                      >
                        <div className="flex h-8 w-8 shrink-0 items-center justify-center rounded-lg bg-indigo-500/15 text-indigo-400">
                          <Icon className="h-4 w-4" />
                        </div>
                        <div className="min-w-0">
                          <div className="truncate text-xs font-semibold text-white">
                            {item.label}
                          </div>
                          <div className="truncate text-[10px] text-slate-400">
                            {item.desc}
                          </div>
                        </div>
                      </button>
                    );
                  })}
                </div>
              </>
            )}
          </div>
        )}

        {excelConnected && onRefreshData && (
          <button
            onClick={onRefreshData}
            disabled={refreshingData}
            className="rounded-lg border border-slate-700/80 bg-slate-900 p-1.5 text-cyan-300 transition hover:border-cyan-400 hover:bg-slate-800 disabled:opacity-60"
            title="Atualizar dados das tabelas do Excel agora (também atualiza automaticamente)"
          >
            <RefreshCw className={`h-3.5 w-3.5 ${refreshingData ? 'animate-spin' : ''}`} />
          </button>
        )}

        {editMode && onCopyLayout && (
          <button
            onClick={onCopyLayout}
            className="flex items-center gap-1 rounded-lg border border-slate-700/80 bg-slate-900 px-2 py-1.5 text-xs font-medium text-slate-200 transition hover:border-sky-400 hover:bg-slate-800 hover:text-white"
            title="Copiar todo o layout (páginas, gráficos, tema e posições) para colar em outro arquivo Excel"
          >
            <ClipboardCopy className="h-3.5 w-3.5 text-sky-400" />
            <span className="hidden 2xl:inline">Copiar Layout</span>
          </button>
        )}

        {editMode && onPasteLayout && (
          <button
            onClick={onPasteLayout}
            className={`flex items-center gap-1 rounded-lg border px-2 py-1.5 text-xs font-medium transition ${
              hasCopiedLayout
                ? 'border-sky-500/50 bg-sky-500/15 text-sky-200 hover:bg-sky-500/25'
                : 'border-slate-700/80 bg-slate-900 text-slate-300 hover:border-sky-400 hover:bg-slate-800'
            }`}
            title="Colar layout copiado de outro arquivo Excel mantendo as bases deste arquivo"
          >
            <ClipboardPaste className="h-3.5 w-3.5 text-sky-400" />
            <span className="hidden 2xl:inline">Colar Layout</span>
          </button>
        )}

        <button
          onClick={onOpenDataSources}
          className="flex items-center gap-1.5 rounded-lg border border-slate-700/80 bg-slate-900 px-2.5 py-1.5 text-xs font-medium text-slate-200 transition hover:border-indigo-500/60 hover:bg-slate-800"
          title="Escolher quais abas do Excel integrar"
        >
          <Database className="h-3.5 w-3.5 text-cyan-400" />
          <span className="hidden sm:inline">Abas Excel</span>
          <span className="rounded-full bg-cyan-500/20 px-1.5 text-[10px] font-bold text-cyan-300">
            {integratedSheetsCount}
          </span>
        </button>

        <button
          onClick={onOpenSecurity}
          className={`flex items-center gap-1.5 rounded-lg border px-2.5 py-1.5 text-xs font-medium transition ${
            securityEnabled
              ? 'border-emerald-500/40 bg-emerald-500/15 text-emerald-300 hover:bg-emerald-500/25'
              : 'border-slate-700/80 bg-slate-900 text-slate-200 hover:border-indigo-500/60 hover:bg-slate-800'
          }`}
          title="Configurar tela de senha para versão com bases e só o Dash"
        >
          {securityEnabled ? (
            <ShieldCheck className="h-3.5 w-3.5" />
          ) : (
            <Unlock className="h-3.5 w-3.5 text-slate-400" />
          )}
          <span className="hidden md:inline">{securityEnabled ? 'Senha Ativa' : 'Senha'}</span>
        </button>

        {securityEnabled && (
          <button
            onClick={onLockNow}
            className="flex items-center gap-1 rounded-lg border border-slate-700 bg-slate-900 px-2 py-1.5 text-xs text-slate-300 hover:border-amber-500/50 hover:text-amber-300"
            title="Testar Tela de Senha agora"
          >
            <Lock className="h-3.5 w-3.5" />
          </button>
        )}

        <button
          onClick={onOpenExport}
          className="flex items-center gap-1.5 rounded-lg bg-gradient-to-r from-emerald-600 to-teal-600 px-3 py-1.5 text-xs font-semibold text-white shadow-sm transition hover:brightness-110"
          title="Exportar com bases ou só o Dash sem bases"
        >
          <Download className="h-3.5 w-3.5" />
          <span className="hidden sm:inline">Exportar / Enviar</span>
        </button>

        <button
          onClick={onToggleEditMode}
          className={`flex items-center gap-1.5 rounded-lg border px-2.5 py-1.5 text-xs font-semibold transition ${
            editMode
              ? 'border-slate-700 bg-slate-900 text-slate-200 hover:bg-slate-800'
              : 'border-indigo-500 bg-indigo-600 text-white'
          }`}
          title={editMode ? 'Alternar para Modo Apresentação' : 'Voltar para Modo Edição'}
        >
          {editMode ? <Eye className="h-3.5 w-3.5" /> : <Pencil className="h-3.5 w-3.5" />}
          <span className="hidden xl:inline">{editMode ? 'Apresentar' : 'Editar'}</span>
        </button>

        <button
          onClick={onResetToStarter}
          className="rounded-lg border border-slate-700/80 bg-slate-900 p-1.5 text-slate-300 transition hover:border-indigo-500/60 hover:text-white"
          title="Limpar para Layout Padrão (Novo Dashboard)"
        >
          <FilePlus2 className="h-3.5 w-3.5" />
        </button>

        {excelConnected && onExpandFullscreen && (
          <button
            onClick={onExpandFullscreen}
            className="rounded-lg border border-slate-700 bg-slate-900 p-1.5 text-slate-300 hover:border-cyan-400 hover:text-cyan-200"
            title="Abrir em Janela Expandida do Excel"
          >
            <Monitor className="h-3.5 w-3.5" />
          </button>
        )}

        <button
          onClick={onToggleFullscreen}
          className={`flex items-center gap-1 rounded-lg border px-2 py-1.5 text-xs font-medium transition ${
            isFullscreen
              ? 'border-indigo-500 bg-indigo-600 text-white'
              : 'border-slate-700 bg-slate-900 text-slate-200 hover:border-indigo-400 hover:text-white'
          }`}
          title={isFullscreen ? 'Sair da Tela Inteira (Esc)' : 'Tela Inteira (100% do monitor)'}
        >
          {isFullscreen ? (
            <Minimize2 className="h-3.5 w-3.5" />
          ) : (
            <Maximize2 className="h-3.5 w-3.5" />
          )}
          <span className="hidden 2xl:inline">
            {isFullscreen ? 'Sair Tela Inteira' : 'Tela Inteira'}
          </span>
        </button>
      </div>
    </header>
  );
};
