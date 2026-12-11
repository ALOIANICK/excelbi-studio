import React, { useMemo, useState } from 'react';
import {
  Activity,
  ArrowDown,
  ArrowLeftRight,
  ArrowUp,
  Ban,
  Database,
  Layout,
  Palette,
  PanelRightClose,
  PanelRightOpen,
  Plus,
  RotateCcw,
  Sliders,
  Sparkles,
  Trash2,
  Upload,
} from 'lucide-react';
import {
  AggregationType,
  BackgroundConfig,
  DashboardProject,
  DashboardWidget,
  DataLabelMode,
  MatrixValueSpec,
  MenuStyle,
  NumberFormatType,
  RegressionType,
  SlicerDisplayMode,
  WidgetType,
} from '../types/dashboard';
import { DASHBOARD_THEMES, getThemeById } from '../engine/themes';
import { buildPivotPatch, PIVOTABLE_VISUALS } from '../engine/widgetConverter';
import { KPI_ICON_OPTIONS } from './widgets/KpiCardWidget';
import { CustomSelect } from './CustomSelect';

interface Props {
  project: DashboardProject;
  selectedWidget: DashboardWidget | null;
  onUpdateWidget: (id: string, patch: Partial<DashboardWidget>) => void;
  onUpdateProject: (patch: Partial<DashboardProject>) => void;
  onFocusFormulaBar?: () => void;
}

type InspectorTab = 'data' | 'analytics' | 'style' | 'page';

const WIDGET_TYPE_LABELS: { value: WidgetType; label: string }[] = [
  { value: 'kpi', label: 'Card KPI (Fórmula Excel)' },
  { value: 'bar', label: 'Colunas Verticais' },
  { value: 'horizontalBar', label: 'Barras Horizontais' },
  { value: 'line', label: 'Linhas' },
  { value: 'area', label: 'Área com Gradiente' },
  { value: 'combo', label: 'Combinado (Coluna + Linha)' },
  { value: 'pie', label: 'Pizza' },
  { value: 'donut', label: 'Rosca (Donut)' },
  { value: 'scatter', label: 'Dispersão (Scatter X×Y)' },
  { value: 'funnel', label: 'Funil' },
  { value: 'gauge', label: 'Velocímetro (Meta)' },
  { value: 'treemap', label: 'Treemap' },
  { value: 'radar', label: 'Radar' },
  { value: 'matrix', label: 'Matriz Dinâmica (Pivot)' },
  { value: 'table', label: 'Tabela de Dados' },
  { value: 'slicer', label: 'Filtro (Slicer)' },
  { value: 'text', label: 'Texto / Cabeçalho' },
];

export const PropertiesPanel: React.FC<Props> = ({
  project,
  selectedWidget,
  onUpdateWidget,
  onUpdateProject,
  onFocusFormulaBar,
}) => {
  const [tab, setTab] = useState<InspectorTab>('data');
  const [collapsed, setCollapsed] = useState(false);
  const activeTab: InspectorTab = selectedWidget ? tab : 'page';

  const integratedSheets = useMemo(
    () => project.sheets.filter((s) => s.integrated),
    [project.sheets],
  );

  const currentSheet = useMemo(() => {
    if (!selectedWidget) return integratedSheets[0];
    return (
      integratedSheets.find((s) => s.name === selectedWidget.sheetName) ??
      integratedSheets[0]
    );
  }, [integratedSheets, selectedWidget]);

  const theme = getThemeById(project.themeId);
  const bg: BackgroundConfig = project.customBackground ?? theme.background;

  // Variáveis/Categorias disponíveis no gráfico selecionado para personalização individual de cores
  const colorVariables = useMemo(() => {
    if (!selectedWidget || !currentSheet) return [];
    const t = selectedWidget.type;
    if (['kpi', 'matrix', 'table', 'slicer', 'text'].includes(t)) return [];

    if (t === 'gauge') {
      return [selectedWidget.valueField || 'Principal', 'Meta'];
    }
    if (t === 'scatter') {
      return [selectedWidget.valueField || 'Série'];
    }
    if (
      selectedWidget.seriesField &&
      ['bar', 'horizontalBar', 'line', 'area'].includes(t)
    ) {
      return Array.from(
        new Set(
          currentSheet.rows.map((r) => String(r[selectedWidget.seriesField!] ?? '(Vazio)')),
        ),
      ).slice(0, 12);
    }
    if (t === 'line' || t === 'area') {
      return [selectedWidget.valueField || 'Série'];
    }
    if (t === 'combo') {
      const list = [selectedWidget.valueField || 'Colunas'];
      if (selectedWidget.secondaryValueField) list.push(selectedWidget.secondaryValueField);
      return list;
    }

    const catField = selectedWidget.categoryField || currentSheet.columns[0]?.name;
    if (!catField) return [];
    const cats = Array.from(
      new Set(currentSheet.rows.map((r) => String(r[catField] ?? '(Vazio)'))),
    ).slice(0, 20);
    if (t === 'bar' || t === 'horizontalBar') {
      return [selectedWidget.valueField || 'Todas as barras', ...cats];
    }
    return cats;
  }, [selectedWidget, currentSheet]);

  const updateStyle = (patch: Partial<DashboardWidget['style']>) => {
    if (!selectedWidget) return;
    onUpdateWidget(selectedWidget.id, {
      style: { ...selectedWidget.style, ...patch },
    });
  };

  const updateSeriesColor = (key: string, color: string) => {
    if (!selectedWidget) return;
    updateStyle({
      seriesColors: {
        ...(selectedWidget.style.seriesColors ?? {}),
        [key]: color,
      },
    });
  };

  const updateAnalytics = (patch: Partial<DashboardWidget['analytics']>) => {
    if (!selectedWidget) return;
    onUpdateWidget(selectedWidget.id, {
      analytics: { ...selectedWidget.analytics, ...patch },
    });
  };

  const updateBackground = (patch: Partial<BackgroundConfig>) => {
    onUpdateProject({
      customBackground: { ...bg, ...patch },
    });
  };

  const handleImageUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = () => {
      updateBackground({
        mode: 'image',
        imageDataUrl: String(reader.result),
      });
    };
    reader.readAsDataURL(file);
  };

  const selectClass =
    'w-full rounded-lg border border-slate-700/80 bg-slate-900 px-2.5 py-1.5 text-xs text-slate-100 outline-none focus:border-indigo-500';
  const inputClass =
    'w-full rounded-lg border border-slate-700/80 bg-slate-900 px-2.5 py-1.5 text-xs text-slate-100 outline-none focus:border-indigo-500';
  const labelClass = 'mb-1 block text-[11px] font-medium text-slate-400';

  const kpiTargetMode =
    selectedWidget?.kpiTargetMode ??
    (selectedWidget?.kpiTargetField
      ? 'field'
      : selectedWidget?.kpiTarget !== undefined
        ? 'fixed'
        : 'none');

  const kpiTargetSheetObj =
    integratedSheets.find(
      (s) => s.name === (selectedWidget?.kpiTargetSheet || selectedWidget?.sheetName),
    ) ?? currentSheet;

  const analyticsTargetMode =
    selectedWidget?.analytics.targetMode ??
    (selectedWidget?.analytics.targetField
      ? 'field'
      : selectedWidget?.analytics.targetValue !== undefined
        ? 'fixed'
        : 'none');

  const analyticsTargetSheetObj =
    integratedSheets.find(
      (s) => s.name === (selectedWidget?.analytics.targetSheet || selectedWidget?.sheetName),
    ) ?? currentSheet;

  // Modo recolhido (barrinha lateral de 42px para liberar mais espaço no Canvas!)
  if (collapsed) {
    return (
      <aside className="flex w-11 shrink-0 flex-col items-center gap-2 border-l border-slate-800 bg-slate-950/95 py-2.5 text-slate-300">
        <button
          type="button"
          onClick={() => setCollapsed(false)}
          title="Expandir painel lateral"
          className="flex h-8 w-8 items-center justify-center rounded-lg border border-slate-800 bg-slate-900 text-sky-400 transition hover:border-sky-500/60 hover:text-white"
        >
          <PanelRightOpen className="h-4 w-4" />
        </button>

        <div className="my-1 h-px w-6 bg-slate-800" />

        {(
          [
            { id: 'data' as InspectorTab, label: 'Dados', icon: Database, disabled: !selectedWidget },
            { id: 'analytics' as InspectorTab, label: 'Analytics', icon: Activity, disabled: !selectedWidget },
            { id: 'style' as InspectorTab, label: 'Estilo', icon: Sliders, disabled: !selectedWidget },
            { id: 'page' as InspectorTab, label: 'Página', icon: Palette, disabled: false },
          ] as const
        ).map((item) => {
          const Icon = item.icon;
          const isAct = activeTab === item.id;
          return (
            <button
              key={item.id}
              type="button"
              disabled={item.disabled}
              title={`Abrir ${item.label}`}
              onClick={() => {
                setTab(item.id);
                setCollapsed(false);
              }}
              className={`flex h-8 w-8 items-center justify-center rounded-lg transition ${
                isAct
                  ? 'bg-indigo-600 text-white'
                  : 'text-slate-400 hover:bg-slate-800 hover:text-white disabled:opacity-30'
              }`}
            >
              <Icon className="h-4 w-4" />
            </button>
          );
        })}
      </aside>
    );
  }

  return (
    <aside className="flex w-80 shrink-0 flex-col border-l border-slate-800 bg-slate-950/95 text-slate-100">
      {/* Tabs + Botão de Recuar */}
      <div className="flex items-center gap-1 border-b border-slate-800 p-1.5 text-[11px] font-semibold">
        <button
          type="button"
          onClick={() => setCollapsed(true)}
          title="Recolher painel para ter mais espaço no Dashboard"
          className="flex h-10 w-7 shrink-0 items-center justify-center rounded-lg text-slate-400 transition hover:bg-slate-800 hover:text-white"
        >
          <PanelRightClose className="h-4 w-4" />
        </button>
        <div className="grid flex-1 grid-cols-4 gap-0.5">
          <button
            onClick={() => setTab('data')}
            disabled={!selectedWidget}
            className={`flex flex-col items-center gap-1 rounded-lg py-1.5 transition ${
              activeTab === 'data'
                ? 'bg-indigo-600 text-white'
                : 'text-slate-400 hover:bg-slate-800/70 disabled:opacity-35'
            }`}
          >
            <Database className="h-3.5 w-3.5" />
            Dados
          </button>
          <button
            onClick={() => setTab('analytics')}
            disabled={!selectedWidget}
            className={`flex flex-col items-center gap-1 rounded-lg py-1.5 transition ${
              activeTab === 'analytics'
                ? 'bg-indigo-600 text-white'
                : 'text-slate-400 hover:bg-slate-800/70 disabled:opacity-35'
            }`}
          >
            <Activity className="h-3.5 w-3.5" />
            Analytics
          </button>
          <button
            onClick={() => setTab('style')}
            disabled={!selectedWidget}
            className={`flex flex-col items-center gap-1 rounded-lg py-1.5 transition ${
              activeTab === 'style'
                ? 'bg-indigo-600 text-white'
                : 'text-slate-400 hover:bg-slate-800/70 disabled:opacity-35'
            }`}
          >
            <Sliders className="h-3.5 w-3.5" />
            Estilo
          </button>
          <button
            onClick={() => setTab('page')}
            className={`flex flex-col items-center gap-1 rounded-lg py-1.5 transition ${
              activeTab === 'page'
                ? 'bg-indigo-600 text-white'
                : 'text-slate-400 hover:bg-slate-800/70'
            }`}
          >
            <Palette className="h-3.5 w-3.5" />
            Página
          </button>
        </div>
      </div>

      {/* Content */}
      <div className="flex-1 space-y-4 overflow-y-auto p-3.5">
        {activeTab === 'data' && selectedWidget && (
          <>
            {/* 1. TIPO DE VISUAL + PIVOTAGEM RÁPIDA (1 CLIQUE MANTÉM OS CAMPOS!) */}
            <div className="space-y-2">
              <div className="flex items-center justify-between">
                <label className="text-[11px] font-bold tracking-wide text-slate-300 uppercase">
                  Tipo de Visual
                </label>
                <span className="inline-flex items-center gap-1 text-[10px] text-sky-400">
                  <ArrowLeftRight className="h-3 w-3" />
                  Mantém campos
                </span>
              </div>

              {selectedWidget.type !== 'text' ? (
                <div className="grid grid-cols-4 gap-1">
                  {PIVOTABLE_VISUALS.map((v) => {
                    const active = selectedWidget.type === v.type;
                    return (
                      <button
                        key={v.type}
                        type="button"
                        title={`Pivotar para ${v.label}`}
                        onClick={() =>
                          onUpdateWidget(
                            selectedWidget.id,
                            buildPivotPatch(selectedWidget, v.type, integratedSheets),
                          )
                        }
                        className={`rounded-lg border px-1 py-1.5 text-[10px] font-semibold transition ${
                          active
                            ? 'border-sky-400 bg-sky-500/25 text-white shadow-sm'
                            : 'border-slate-800 bg-slate-900/70 text-slate-400 hover:border-slate-600 hover:text-slate-100'
                        }`}
                      >
                        {v.shortLabel}
                      </button>
                    );
                  })}
                </div>
              ) : (
                <select
                  value={selectedWidget.type}
                  onChange={(e) =>
                    onUpdateWidget(
                      selectedWidget.id,
                      buildPivotPatch(selectedWidget, e.target.value as WidgetType, integratedSheets),
                    )
                  }
                  className={selectClass}
                >
                  {WIDGET_TYPE_LABELS.map((t) => (
                    <option key={t.value} value={t.value}>
                      {t.label}
                    </option>
                  ))}
                </select>
              )}
            </div>

            {/* 2. CAMPOS: ABA / EIXO / VALOR / MÉTRICA (SEMPRE LOGO APÓS O TIPO DE VISUAL) */}
            {selectedWidget.type !== 'text' ? (
              <div className="space-y-2.5 rounded-xl border border-slate-800 bg-slate-900/50 p-3">
                <div className="text-[11px] font-bold tracking-wide text-indigo-300 uppercase">
                  Campos & Dados
                </div>

                <div>
                  <label className={labelClass}>Aba do Excel (Fonte)</label>
                  <CustomSelect
                    value={selectedWidget.sheetName || currentSheet?.name || ''}
                    options={integratedSheets.map((s) => ({
                      value: s.name,
                      label: s.name,
                      badge: `${s.rows.length}L`,
                    }))}
                    onChange={(val) => {
                      const nextSheet = integratedSheets.find((s) => s.name === val);
                      const firstStr =
                        nextSheet?.columns.find((c) => c.type === 'string')?.name ??
                        nextSheet?.columns[0]?.name;
                      const firstNum =
                        nextSheet?.columns.find((c) => c.type === 'number')?.name ??
                        nextSheet?.columns[1]?.name ??
                        firstStr;
                      onUpdateWidget(selectedWidget.id, {
                        sheetName: val,
                        categoryField: firstStr,
                        valueField: firstNum,
                        slicerField: firstStr,
                        matrixRowField: firstStr,
                      });
                    }}
                  />
                </div>

                {/* Slicer Fields */}
                {selectedWidget.type === 'slicer' && currentSheet && (
                  <>
                    <div>
                      <label className={labelClass}>Coluna do Filtro</label>
                      <CustomSelect
                        value={selectedWidget.slicerField || ''}
                        options={currentSheet.columns.map((c) => ({
                          value: c.name,
                          label: c.name,
                          badge: c.type,
                        }))}
                        onChange={(val) =>
                          onUpdateWidget(selectedWidget.id, {
                            slicerField: val,
                            ...(selectedWidget.slicerMode === 'search' &&
                            /^Pesquisar\s+/i.test(selectedWidget.title || '')
                              ? { title: `Pesquisar ${val}` }
                              : {}),
                          })
                        }
                      />
                    </div>
                    <div>
                      <label className={labelClass}>Estilo do Filtro</label>
                      <CustomSelect
                        value={selectedWidget.slicerMode || 'buttons'}
                        searchable={false}
                        options={[
                          { value: 'search', label: 'Pesquisa por Nome / Texto' },
                          { value: 'dateRange', label: 'Filtro de Data (De / Até + Trimestres)' },
                          { value: 'buttons', label: 'Botões / Chips Modernos' },
                          { value: 'dropdown', label: 'Lista Suspensa (Dropdown)' },
                          { value: 'list', label: 'Lista com Checkboxes' },
                          { value: 'range', label: 'Slider Numérico (Intervalo)' },
                        ]}
                        onChange={(val) =>
                          onUpdateWidget(selectedWidget.id, {
                            slicerMode: val as SlicerDisplayMode,
                          })
                        }
                      />
                    </div>
                    <label className="flex items-center justify-between text-xs text-slate-300">
                      <span>Sincronizar em todas as páginas</span>
                      <input
                        type="checkbox"
                        checked={selectedWidget.slicerGlobal !== false}
                        onChange={(e) =>
                          onUpdateWidget(selectedWidget.id, { slicerGlobal: e.target.checked })
                        }
                        className="accent-indigo-500"
                      />
                    </label>
                  </>
                )}

                {/* Matrix Fields: Hierarquia de Linhas + Coluna Pivô + Múltiplos Valores com Agregação Individual */}
                {selectedWidget.type === 'matrix' && currentSheet && (() => {
                  const rowHierarchy: string[] =
                    selectedWidget.matrixRowFields && selectedWidget.matrixRowFields.length > 0
                      ? selectedWidget.matrixRowFields
                      : [
                          selectedWidget.matrixRowField ||
                            selectedWidget.categoryField ||
                            currentSheet.columns[0]?.name ||
                            '',
                        ].filter(Boolean);

                  const updateRowHierarchy = (next: string[]) => {
                    onUpdateWidget(selectedWidget.id, {
                      matrixRowFields: next,
                      matrixRowField: next[0] || '',
                      matrixSubRowField: next[1],
                    });
                  };

                  const availableRowCols = currentSheet.columns.filter(
                    (c) => !rowHierarchy.includes(c.name),
                  );

                  const valueSpecs: MatrixValueSpec[] =
                    selectedWidget.matrixValues && selectedWidget.matrixValues.length > 0
                      ? selectedWidget.matrixValues
                      : [
                          {
                            field:
                              selectedWidget.valueField ||
                              currentSheet.columns.find((c) => c.type === 'number')?.name ||
                              currentSheet.columns[0]?.name ||
                              '',
                            aggregation: selectedWidget.aggregation,
                            numberFormat: selectedWidget.numberFormat,
                          },
                        ].filter((v) => Boolean(v.field));

                  const updateValueSpecs = (next: MatrixValueSpec[]) => {
                    onUpdateWidget(selectedWidget.id, {
                      matrixValues: next,
                      valueField: next[0]?.field || selectedWidget.valueField,
                      aggregation: next[0]?.aggregation || selectedWidget.aggregation,
                      numberFormat: next[0]?.numberFormat || selectedWidget.numberFormat,
                    });
                  };

                  const aggOptions = [
                    { value: 'sum', label: 'Soma' },
                    { value: 'avg', label: 'Média' },
                    { value: 'count', label: 'Contagem' },
                    { value: 'countDistinct', label: 'Distintos' },
                    { value: 'min', label: 'Mínimo' },
                    { value: 'max', label: 'Máximo' },
                    { value: 'median', label: 'Mediana' },
                  ];

                  const fmtOptions = [
                    { value: 'auto', label: 'Automático' },
                    { value: 'currency-brl', label: 'Moeda (R$)' },
                    { value: 'currency-usd', label: 'Dólar (US$)' },
                    { value: 'percent', label: 'Percentual (%)' },
                    { value: 'compact', label: 'Compacto (K/M)' },
                    { value: 'integer', label: 'Inteiro' },
                    { value: 'decimal2', label: '2 Decimais' },
                  ];

                  return (
                    <div className="space-y-3">
                      {/* 1. Hierarquia de Linhas (Camadas Expansíveis estilo Power BI) */}
                      <div className="space-y-2 rounded-lg border border-slate-800 bg-slate-950/60 p-2.5">
                        <div className="flex items-center justify-between">
                          <label className="text-[10px] font-bold tracking-wide text-sky-300 uppercase">
                            Hierarquia / Camadas ({rowHierarchy.length})
                          </label>
                          <span className="text-[9px] text-slate-400">↑ ↓ muda a camada</span>
                        </div>
                        <p className="text-[10px] leading-tight text-slate-400">
                          A camada superior agrupa a de baixo. Use as setas{' '}
                          <strong className="text-sky-300">↑ ↓</strong> para trocar a ordem de
                          granularidade.
                        </p>

                        <div className="space-y-1.5">
                          {rowHierarchy.map((field, idx) => (
                            <div
                              key={`${field}-${idx}`}
                              style={{ marginLeft: `${Math.min(idx, 4) * 10}px` }}
                              className="flex items-center gap-1.5 rounded-lg border border-slate-700/80 bg-slate-900/95 px-2 py-1.5 shadow-sm"
                            >
                              <span
                                className={`shrink-0 rounded px-1.5 py-0.5 text-[9px] font-bold ${
                                  idx === 0
                                    ? 'bg-sky-500/25 text-sky-300'
                                    : 'bg-slate-800 text-slate-300'
                                }`}
                                title={
                                  idx === 0
                                    ? 'Camada principal (nível mais externo)'
                                    : `Dentro de ${rowHierarchy[idx - 1]}`
                                }
                              >
                                {idx === 0 ? '1º' : `↳ ${idx + 1}º`}
                              </span>

                              <div className="min-w-0 flex-1">
                                <CustomSelect
                                  value={field}
                                  options={currentSheet.columns
                                    .filter((c) => c.name === field || !rowHierarchy.includes(c.name))
                                    .map((c) => ({
                                      value: c.name,
                                      label: c.name,
                                      badge: c.type,
                                    }))}
                                  onChange={(val) => {
                                    const next = rowHierarchy.map((f, i) => (i === idx ? val : f));
                                    updateRowHierarchy(next);
                                  }}
                                />
                              </div>

                              <div className="flex shrink-0 items-center gap-0.5">
                                <button
                                  type="button"
                                  disabled={idx === 0}
                                  onClick={() => {
                                    const next = [...rowHierarchy];
                                    [next[idx - 1], next[idx]] = [next[idx], next[idx - 1]];
                                    updateRowHierarchy(next);
                                  }}
                                  className="flex h-6 w-6 items-center justify-center rounded-md border border-slate-700 bg-slate-800/90 text-sky-300 transition hover:border-sky-400 hover:bg-sky-500/20 hover:text-white disabled:cursor-not-allowed disabled:opacity-25"
                                  title="Mover para camada superior (mais abrangente)"
                                >
                                  <ArrowUp className="h-3.5 w-3.5" />
                                </button>
                                <button
                                  type="button"
                                  disabled={idx === rowHierarchy.length - 1}
                                  onClick={() => {
                                    const next = [...rowHierarchy];
                                    [next[idx + 1], next[idx]] = [next[idx], next[idx + 1]];
                                    updateRowHierarchy(next);
                                  }}
                                  className="flex h-6 w-6 items-center justify-center rounded-md border border-slate-700 bg-slate-800/90 text-sky-300 transition hover:border-sky-400 hover:bg-sky-500/20 hover:text-white disabled:cursor-not-allowed disabled:opacity-25"
                                  title="Mover para camada inferior (dentro da anterior)"
                                >
                                  <ArrowDown className="h-3.5 w-3.5" />
                                </button>
                                {rowHierarchy.length > 1 && (
                                  <button
                                    type="button"
                                    onClick={() =>
                                      updateRowHierarchy(rowHierarchy.filter((_, i) => i !== idx))
                                    }
                                    className="flex h-6 w-6 items-center justify-center rounded-md border border-transparent text-rose-400 transition hover:border-rose-500/40 hover:bg-rose-500/20"
                                    title="Remover camada"
                                  >
                                    <Trash2 className="h-3.5 w-3.5" />
                                  </button>
                                )}
                              </div>
                            </div>
                          ))}
                        </div>

                        {availableRowCols.length > 0 && (
                          <div className="pt-1">
                            <CustomSelect
                              value=""
                              placeholder="+ Adicionar camada dentro desta hierarquia..."
                              options={availableRowCols.map((c) => ({
                                value: c.name,
                                label: `+ ${c.name}`,
                                badge: c.type,
                              }))}
                              onChange={(val) => {
                                if (val) updateRowHierarchy([...rowHierarchy, val]);
                              }}
                            />
                          </div>
                        )}
                      </div>

                      {/* 2. Colunas Pivô (opcional) */}
                      <div>
                        <label className={labelClass}>Colunas da Matriz (Pivô opcional)</label>
                        <CustomSelect
                          value={selectedWidget.matrixColField || ''}
                          options={[
                            { value: '', label: '(Nenhuma — exibir métricas lado a lado)' },
                            ...currentSheet.columns.map((c) => ({
                              value: c.name,
                              label: c.name,
                              badge: c.type,
                            })),
                          ]}
                          onChange={(val) =>
                            onUpdateWidget(selectedWidget.id, {
                              matrixColField: val || undefined,
                            })
                          }
                        />
                      </div>

                      {/* 3. Valores / Métricas com Agregação e Formato Individuais */}
                      <div className="space-y-2 rounded-lg border border-slate-800 bg-slate-950/60 p-2.5">
                        <div className="flex items-center justify-between">
                          <label className="text-[10px] font-bold tracking-wide text-emerald-300 uppercase">
                            Valores / Métricas ({valueSpecs.length})
                          </label>
                          <button
                            type="button"
                            onClick={() => {
                              const nextCol =
                                currentSheet.columns.find(
                                  (c) =>
                                    c.type === 'number' &&
                                    !valueSpecs.some((vs) => vs.field === c.name),
                                )?.name ??
                                currentSheet.columns.find((c) => c.type === 'number')?.name ??
                                currentSheet.columns[0]?.name;
                              if (!nextCol) return;
                              updateValueSpecs([
                                ...valueSpecs,
                                { field: nextCol, aggregation: 'avg', numberFormat: 'auto' },
                              ]);
                            }}
                            className="inline-flex items-center gap-1 rounded-md border border-emerald-500/40 bg-emerald-500/15 px-1.5 py-0.5 text-[10px] font-semibold text-emerald-200 hover:bg-emerald-500/25"
                          >
                            <Plus className="h-3 w-3" />
                            Valor
                          </button>
                        </div>

                        <div className="space-y-2">
                          {valueSpecs.map((sp, idx) => (
                            <div
                              key={`${sp.field}-${idx}`}
                              className="space-y-1.5 rounded-lg border border-slate-800 bg-slate-900/80 p-2"
                            >
                              <div className="flex items-center gap-1">
                                <span className="text-[10px] font-bold text-emerald-400">
                                  #{idx + 1}
                                </span>
                                <div className="min-w-0 flex-1">
                                  <CustomSelect
                                    value={sp.field}
                                    options={currentSheet.columns.map((c) => ({
                                      value: c.name,
                                      label: c.name,
                                      badge: c.type,
                                    }))}
                                    onChange={(val) => {
                                      const next = valueSpecs.map((item, i) =>
                                        i === idx ? { ...item, field: val } : item,
                                      );
                                      updateValueSpecs(next);
                                    }}
                                  />
                                </div>
                                {valueSpecs.length > 1 && (
                                  <div className="flex shrink-0 items-center gap-0.5">
                                    <button
                                      type="button"
                                      disabled={idx === 0}
                                      onClick={() => {
                                        const next = [...valueSpecs];
                                        [next[idx - 1], next[idx]] = [next[idx], next[idx - 1]];
                                        updateValueSpecs(next);
                                      }}
                                      className="flex h-6 w-6 items-center justify-center rounded-md border border-slate-700 bg-slate-800/90 text-emerald-300 transition hover:border-emerald-400 hover:bg-emerald-500/20 hover:text-white disabled:opacity-25"
                                      title="Mover métrica para cima / esquerda"
                                    >
                                      <ArrowUp className="h-3 w-3" />
                                    </button>
                                    <button
                                      type="button"
                                      disabled={idx === valueSpecs.length - 1}
                                      onClick={() => {
                                        const next = [...valueSpecs];
                                        [next[idx + 1], next[idx]] = [next[idx], next[idx + 1]];
                                        updateValueSpecs(next);
                                      }}
                                      className="flex h-6 w-6 items-center justify-center rounded-md border border-slate-700 bg-slate-800/90 text-emerald-300 transition hover:border-emerald-400 hover:bg-emerald-500/20 hover:text-white disabled:opacity-25"
                                      title="Mover métrica para baixo / direita"
                                    >
                                      <ArrowDown className="h-3 w-3" />
                                    </button>
                                    <button
                                      type="button"
                                      onClick={() =>
                                        updateValueSpecs(valueSpecs.filter((_, i) => i !== idx))
                                      }
                                      className="flex h-6 w-6 items-center justify-center rounded-md text-rose-400 hover:bg-rose-500/20"
                                      title="Remover métrica"
                                    >
                                      <Trash2 className="h-3 w-3" />
                                    </button>
                                  </div>
                                )}
                              </div>

                              <div className="grid grid-cols-2 gap-1.5">
                                <CustomSelect
                                  value={sp.aggregation}
                                  searchable={false}
                                  options={aggOptions}
                                  onChange={(val) => {
                                    const next = valueSpecs.map((item, i) =>
                                      i === idx
                                        ? { ...item, aggregation: val as AggregationType }
                                        : item,
                                    );
                                    updateValueSpecs(next);
                                  }}
                                />
                                <CustomSelect
                                  value={sp.numberFormat || 'auto'}
                                  searchable={false}
                                  options={fmtOptions}
                                  onChange={(val) => {
                                    const next = valueSpecs.map((item, i) =>
                                      i === idx
                                        ? { ...item, numberFormat: val as NumberFormatType }
                                        : item,
                                    );
                                    updateValueSpecs(next);
                                  }}
                                />
                              </div>
                            </div>
                          ))}
                        </div>
                      </div>
                    </div>
                  );
                })()}

                {/* Standard Chart / KPI Value Fields (Matrix usa editor multi-valores acima) */}
                {!['slicer', 'table', 'matrix'].includes(selectedWidget.type) && currentSheet && (
                  <>
                    {!['kpi', 'gauge'].includes(selectedWidget.type) && (
                      <div>
                        <label className={labelClass}>
                          {selectedWidget.type === 'scatter' ? 'Eixo X (Numérico)' : 'Eixo / Categoria'}
                        </label>
                        <CustomSelect
                          value={selectedWidget.categoryField || ''}
                          options={currentSheet.columns.map((c) => ({
                            value: c.name,
                            label: c.name,
                            badge: c.type,
                          }))}
                          onChange={(val) =>
                            onUpdateWidget(selectedWidget.id, { categoryField: val })
                          }
                        />
                      </div>
                    )}

                    {!(selectedWidget.type === 'kpi' && selectedWidget.useExcelFormula) && (
                      <div>
                        <label className={labelClass}>
                          {selectedWidget.type === 'scatter'
                            ? 'Eixo Y (Numérico)'
                            : selectedWidget.type === 'combo'
                              ? 'Barras — Valor Principal'
                              : 'Valor / Métrica'}
                        </label>
                        <CustomSelect
                          value={selectedWidget.valueField || ''}
                          options={currentSheet.columns.map((c) => ({
                            value: c.name,
                            label: c.name,
                            badge: c.type,
                          }))}
                          onChange={(val) =>
                            onUpdateWidget(selectedWidget.id, { valueField: val })
                          }
                        />
                      </div>
                    )}

                    {['bar', 'horizontalBar', 'line', 'area'].includes(selectedWidget.type) && (
                      <div>
                        <label className={labelClass}>Quebrar por Legenda / Série (opcional)</label>
                        <CustomSelect
                          value={selectedWidget.seriesField || ''}
                          options={[
                            { value: '', label: 'Nenhuma (Série única)' },
                            ...currentSheet.columns
                              .filter((c) => c.name !== selectedWidget.categoryField)
                              .map((c) => ({
                                value: c.name,
                                label: c.name,
                                badge: c.type,
                              })),
                          ]}
                          onChange={(val) =>
                            onUpdateWidget(selectedWidget.id, {
                              seriesField: val || undefined,
                            })
                          }
                        />
                      </div>
                    )}

                    <div className="grid grid-cols-2 gap-2">
                      <div>
                        <label className={labelClass}>
                          {selectedWidget.type === 'combo' ? 'Agregação (Barras)' : 'Agregação'}
                        </label>
                        <CustomSelect
                          value={selectedWidget.aggregation}
                          searchable={false}
                          options={[
                            { value: 'sum', label: 'Soma' },
                            { value: 'avg', label: 'Média' },
                            { value: 'count', label: 'Contagem' },
                            { value: 'countDistinct', label: 'Distintos' },
                            { value: 'min', label: 'Mínimo' },
                            { value: 'max', label: 'Máximo' },
                            { value: 'median', label: 'Mediana' },
                          ]}
                          onChange={(val) =>
                            onUpdateWidget(selectedWidget.id, {
                              aggregation: val as AggregationType,
                            })
                          }
                        />
                      </div>

                      <div>
                        <label className={labelClass}>
                          {selectedWidget.type === 'combo' ? 'Formato (Barras)' : 'Formato'}
                        </label>
                        <CustomSelect
                          value={selectedWidget.numberFormat}
                          searchable={false}
                          options={[
                            { value: 'auto', label: 'Automático' },
                            { value: 'currency-brl', label: 'Moeda (R$)' },
                            { value: 'currency-usd', label: 'Dólar (US$)' },
                            { value: 'percent', label: 'Percentual (%)' },
                            { value: 'compact', label: 'Compacto (K/M)' },
                            { value: 'integer', label: 'Inteiro' },
                            { value: 'decimal2', label: '2 Decimais' },
                          ]}
                          onChange={(val) =>
                            onUpdateWidget(selectedWidget.id, {
                              numberFormat: val as NumberFormatType,
                            })
                          }
                        />
                      </div>
                    </div>

                    {/* Bloco dedicado da Linha (Série Secundária) para Gráfico Combinado */}
                    {selectedWidget.type === 'combo' && (
                      <div className="space-y-2 rounded-lg border border-sky-500/30 bg-sky-950/20 p-2.5">
                        <div className="text-[10px] font-bold tracking-wide text-sky-300 uppercase">
                          Linha (Série Secundária)
                        </div>
                        <div>
                          <label className={labelClass}>Campo da Linha</label>
                          <CustomSelect
                            value={selectedWidget.secondaryValueField || ''}
                            options={[
                              { value: '', label: 'Nenhuma' },
                              ...currentSheet.columns.map((c) => ({
                                value: c.name,
                                label: c.name,
                                badge: c.type,
                              })),
                            ]}
                            onChange={(val) =>
                              onUpdateWidget(selectedWidget.id, {
                                secondaryValueField: val || undefined,
                              })
                            }
                          />
                        </div>
                        {selectedWidget.secondaryValueField && (
                          <>
                            <div className="grid grid-cols-2 gap-2">
                              <div>
                                <label className={labelClass}>Agregação (Linha)</label>
                                <CustomSelect
                                  value={selectedWidget.secondaryAggregation || 'avg'}
                                  searchable={false}
                                  options={[
                                    { value: 'sum', label: 'Soma' },
                                    { value: 'avg', label: 'Média' },
                                    { value: 'count', label: 'Contagem' },
                                    { value: 'countDistinct', label: 'Distintos' },
                                    { value: 'min', label: 'Mínimo' },
                                    { value: 'max', label: 'Máximo' },
                                    { value: 'median', label: 'Mediana' },
                                  ]}
                                  onChange={(val) =>
                                    onUpdateWidget(selectedWidget.id, {
                                      secondaryAggregation: val as AggregationType,
                                    })
                                  }
                                />
                              </div>
                              <div>
                                <label className={labelClass}>Formato (Linha)</label>
                                <CustomSelect
                                  value={selectedWidget.secondaryNumberFormat || 'auto'}
                                  searchable={false}
                                  options={[
                                    { value: 'auto', label: 'Automático' },
                                    { value: 'currency-brl', label: 'Moeda (R$)' },
                                    { value: 'currency-usd', label: 'Dólar (US$)' },
                                    { value: 'percent', label: 'Percentual (%)' },
                                    { value: 'compact', label: 'Compacto (K/M)' },
                                    { value: 'integer', label: 'Inteiro' },
                                    { value: 'decimal2', label: '2 Decimais' },
                                  ]}
                                  onChange={(val) =>
                                    onUpdateWidget(selectedWidget.id, {
                                      secondaryNumberFormat: val as NumberFormatType,
                                    })
                                  }
                                />
                              </div>
                            </div>
                            <label className="flex items-center justify-between text-xs text-slate-300">
                              <span>Eixo Y independente (direita)</span>
                              <input
                                type="checkbox"
                                checked={selectedWidget.secondaryYAxis !== false}
                                onChange={(e) =>
                                  onUpdateWidget(selectedWidget.id, {
                                    secondaryYAxis: e.target.checked,
                                  })
                                }
                                className="accent-sky-500"
                              />
                            </label>
                          </>
                        )}
                      </div>
                    )}

                    {!['kpi', 'gauge', 'scatter'].includes(selectedWidget.type) && (
                      <div className="space-y-2 rounded-lg border border-slate-800 bg-slate-950/40 p-2.5">
                        <div className="grid grid-cols-2 gap-2">
                          <div>
                            <label className={labelClass}>Ordenação</label>
                            <CustomSelect
                              value={selectedWidget.sortBy || 'none'}
                              searchable={false}
                              options={[
                                { value: 'none', label: 'Original' },
                                { value: 'value-desc', label: 'Maior → Menor' },
                                { value: 'value-asc', label: 'Menor → Maior' },
                                { value: 'label-asc', label: 'A → Z' },
                              ]}
                              onChange={(val) =>
                                onUpdateWidget(selectedWidget.id, {
                                  sortBy: val as DashboardWidget['sortBy'],
                                  sortByField: undefined,
                                })
                              }
                            />
                          </div>
                          <div>
                            <label className={labelClass}>Top N</label>
                            <input
                              type="number"
                              min={0}
                              value={selectedWidget.topN || ''}
                              onChange={(e) =>
                                onUpdateWidget(selectedWidget.id, {
                                  topN: e.target.value ? Number(e.target.value) : undefined,
                                })
                              }
                              placeholder="Todos"
                              className={inputClass}
                            />
                          </div>
                        </div>

                        <div>
                          <label className={labelClass}>
                            Ordenar Eixo X por outra coluna (opcional)
                          </label>
                          <CustomSelect
                            value={selectedWidget.sortByField || ''}
                            options={[
                              { value: '', label: '(Nenhuma — usar ordenação acima)' },
                              ...currentSheet.columns.map((c) => ({
                                value: c.name,
                                label: c.name,
                                badge: c.type,
                              })),
                            ]}
                            onChange={(val) =>
                              onUpdateWidget(selectedWidget.id, {
                                sortByField: val || undefined,
                              })
                            }
                          />
                        </div>

                        <label className="flex items-center justify-between text-xs text-slate-300">
                          <span className="inline-flex items-center gap-1.5">
                            <ArrowLeftRight className="h-3.5 w-3.5 text-sky-400" />
                            Inverter ordem (Esq ↔ Dir)
                          </span>
                          <input
                            type="checkbox"
                            checked={Boolean(selectedWidget.reverseOrder)}
                            onChange={(e) =>
                              onUpdateWidget(selectedWidget.id, {
                                reverseOrder: e.target.checked,
                              })
                            }
                            className="accent-sky-500"
                          />
                        </label>
                      </div>
                    )}
                  </>
                )}

                {/* Matrix options */}
                {selectedWidget.type === 'matrix' && currentSheet && (
                  <div className="space-y-2 pt-1">
                    <div>
                      <label className={labelClass}>Ordenação das Linhas</label>
                      <CustomSelect
                        value={selectedWidget.sortBy || 'none'}
                        searchable={false}
                        options={[
                          { value: 'none', label: 'Original' },
                          { value: 'value-desc', label: 'Maior → Menor' },
                          { value: 'value-asc', label: 'Menor → Maior' },
                          { value: 'label-asc', label: 'Alfabética (A → Z)' },
                        ]}
                        onChange={(val) =>
                          onUpdateWidget(selectedWidget.id, {
                            sortBy: val as DashboardWidget['sortBy'],
                            sortByField: undefined,
                          })
                        }
                      />
                    </div>
                    <div>
                      <label className={labelClass}>Ordenar por outra coluna (opcional)</label>
                      <CustomSelect
                        value={selectedWidget.sortByField || ''}
                        options={[
                          { value: '', label: '(Nenhuma — usar ordenação acima)' },
                          ...currentSheet.columns.map((c) => ({
                            value: c.name,
                            label: c.name,
                            badge: c.type,
                          })),
                        ]}
                        onChange={(val) =>
                          onUpdateWidget(selectedWidget.id, {
                            sortByField: val || undefined,
                          })
                        }
                      />
                    </div>
                    <label className="flex items-center justify-between text-xs text-slate-300">
                      <span className="inline-flex items-center gap-1.5">
                        <ArrowLeftRight className="h-3.5 w-3.5 text-sky-400" />
                        Inverter ordem das linhas
                      </span>
                      <input
                        type="checkbox"
                        checked={Boolean(selectedWidget.reverseOrder)}
                        onChange={(e) =>
                          onUpdateWidget(selectedWidget.id, { reverseOrder: e.target.checked })
                        }
                        className="accent-sky-500"
                      />
                    </label>
                    <label className="flex items-center justify-between text-xs text-slate-300">
                      <span>Formatação Condicional (Heatmap)</span>
                      <input
                        type="checkbox"
                        checked={Boolean(selectedWidget.matrixShowHeatmap)}
                        onChange={(e) =>
                          onUpdateWidget(selectedWidget.id, { matrixShowHeatmap: e.target.checked })
                        }
                        className="accent-indigo-500"
                      />
                    </label>
                    <label className="flex items-center justify-between text-xs text-slate-300">
                      <span>Exibir % do Total nas Células</span>
                      <input
                        type="checkbox"
                        checked={Boolean(selectedWidget.matrixShowPercent)}
                        onChange={(e) =>
                          onUpdateWidget(selectedWidget.id, { matrixShowPercent: e.target.checked })
                        }
                        className="accent-indigo-500"
                      />
                    </label>
                    <label className="flex items-center justify-between text-xs text-slate-300">
                      <span>Exibir Totais de Linha/Coluna</span>
                      <input
                        type="checkbox"
                        checked={selectedWidget.matrixShowTotals !== false}
                        onChange={(e) =>
                          onUpdateWidget(selectedWidget.id, { matrixShowTotals: e.target.checked })
                        }
                        className="accent-indigo-500"
                      />
                    </label>
                    <label className="flex items-center justify-between text-xs text-slate-300">
                      <span>Pesquisa filtra outros gráficos</span>
                      <input
                        type="checkbox"
                        checked={selectedWidget.searchSyncWithDashboard !== false}
                        onChange={(e) =>
                          onUpdateWidget(selectedWidget.id, {
                            searchSyncWithDashboard: e.target.checked,
                          })
                        }
                        className="accent-sky-500"
                      />
                    </label>
                  </div>
                )}

                {/* Table Columns (com reordenação ↑ ↓ + ordenação padrão!) */}
                {selectedWidget.type === 'table' && currentSheet && (() => {
                  const activeCols = (
                    selectedWidget.tableColumns?.length
                      ? selectedWidget.tableColumns
                      : currentSheet.columns.map((x) => x.name)
                  ).filter((c) => currentSheet.columns.some((sc) => sc.name === c));
                  const hiddenCols = currentSheet.columns
                    .map((c) => c.name)
                    .filter((c) => !activeCols.includes(c));

                  const moveCol = (idx: number, delta: -1 | 1) => {
                    const targetIdx = idx + delta;
                    if (targetIdx < 0 || targetIdx >= activeCols.length) return;
                    const next = [...activeCols];
                    [next[idx], next[targetIdx]] = [next[targetIdx], next[idx]];
                    onUpdateWidget(selectedWidget.id, { tableColumns: next });
                  };

                  return (
                    <div className="space-y-2.5">
                      <div>
                        <label className={labelClass}>
                          Ordem & Colunas Visíveis ({activeCols.length})
                        </label>
                        <div className="max-h-44 space-y-1 overflow-auto rounded-lg border border-slate-800 bg-slate-900/70 p-2">
                          {activeCols.map((colName, idx) => (
                            <div
                              key={colName}
                              className="flex items-center justify-between gap-1 rounded-md bg-slate-950/60 px-2 py-1 text-xs"
                            >
                              <label className="flex min-w-0 flex-1 items-center gap-1.5">
                                <input
                                  type="checkbox"
                                  checked
                                  onChange={() =>
                                    onUpdateWidget(selectedWidget.id, {
                                      tableColumns: activeCols.filter((x) => x !== colName),
                                    })
                                  }
                                  className="accent-indigo-500"
                                />
                                <span className="truncate text-slate-100">{colName}</span>
                              </label>
                              <div className="flex shrink-0 items-center gap-0.5">
                                <button
                                  type="button"
                                  disabled={idx === 0}
                                  onClick={() => moveCol(idx, -1)}
                                  title="Mover coluna para esquerda"
                                  className="rounded p-0.5 text-slate-400 hover:bg-slate-800 hover:text-white disabled:opacity-25"
                                >
                                  <ArrowUp className="h-3 w-3" />
                                </button>
                                <button
                                  type="button"
                                  disabled={idx === activeCols.length - 1}
                                  onClick={() => moveCol(idx, 1)}
                                  title="Mover coluna para direita"
                                  className="rounded p-0.5 text-slate-400 hover:bg-slate-800 hover:text-white disabled:opacity-25"
                                >
                                  <ArrowDown className="h-3 w-3" />
                                </button>
                              </div>
                            </div>
                          ))}

                          {hiddenCols.map((colName) => (
                            <label
                              key={colName}
                              className="flex items-center gap-1.5 px-2 py-1 text-xs text-slate-400"
                            >
                              <input
                                type="checkbox"
                                checked={false}
                                onChange={() =>
                                  onUpdateWidget(selectedWidget.id, {
                                    tableColumns: [...activeCols, colName],
                                  })
                                }
                                className="accent-indigo-500"
                              />
                              <span className="truncate">{colName}</span>
                            </label>
                          ))}
                        </div>
                      </div>

                      <div className="grid grid-cols-2 gap-2">
                        <div>
                          <label className={labelClass}>Ordenar por Coluna</label>
                          <CustomSelect
                            value={selectedWidget.tableSortColumn || ''}
                            options={[
                              { value: '', label: 'Ordem Original' },
                              ...activeCols.map((c) => ({ value: c, label: c })),
                            ]}
                            onChange={(val) =>
                              onUpdateWidget(selectedWidget.id, {
                                tableSortColumn: val || undefined,
                              })
                            }
                          />
                        </div>
                        <div>
                          <label className={labelClass}>Direção</label>
                          <CustomSelect
                            value={selectedWidget.tableSortDir || 'desc'}
                            searchable={false}
                            options={[
                              { value: 'desc', label: 'Maior → Menor' },
                              { value: 'asc', label: 'Menor → Maior' },
                            ]}
                            onChange={(val) =>
                              onUpdateWidget(selectedWidget.id, {
                                tableSortDir: val as 'asc' | 'desc',
                              })
                            }
                          />
                        </div>
                      </div>

                      <div>
                        <label className={labelClass}>Coluna com Barra de Dados</label>
                        <CustomSelect
                          value={selectedWidget.tableDataBarColumn || ''}
                          options={[
                            { value: '', label: 'Nenhuma' },
                            ...currentSheet.columns
                              .filter((c) => c.type === 'number')
                              .map((c) => ({ value: c.name, label: c.name })),
                          ]}
                          onChange={(val) =>
                            onUpdateWidget(selectedWidget.id, {
                              tableDataBarColumn: val || undefined,
                            })
                          }
                        />
                      </div>
                      <label className="flex items-center justify-between text-xs text-slate-300">
                        <span>Exibir Rodapé de Totais</span>
                        <input
                          type="checkbox"
                          checked={Boolean(selectedWidget.tableShowTotals)}
                          onChange={(e) =>
                            onUpdateWidget(selectedWidget.id, { tableShowTotals: e.target.checked })
                          }
                          className="accent-indigo-500"
                        />
                      </label>
                      <label className="flex items-center justify-between text-xs text-slate-300">
                        <span>Pesquisa filtra outros gráficos</span>
                        <input
                          type="checkbox"
                          checked={selectedWidget.searchSyncWithDashboard !== false}
                          onChange={(e) =>
                            onUpdateWidget(selectedWidget.id, {
                              searchSyncWithDashboard: e.target.checked,
                            })
                          }
                          className="accent-sky-500"
                        />
                      </label>
                    </div>
                  );
                })()}

                {/* KPI Formula Shortcut */}
                {selectedWidget.type === 'kpi' && (
                  <div className="space-y-2 rounded-lg border border-indigo-500/30 bg-indigo-500/8 p-2.5">
                    <label className="flex cursor-pointer items-center justify-between text-xs font-semibold text-indigo-300">
                      <span className="flex items-center gap-1.5">
                        <Sparkles className="h-3.5 w-3.5" />
                        Usar Fórmula Estilo Excel
                      </span>
                      <input
                        type="checkbox"
                        checked={Boolean(selectedWidget.useExcelFormula)}
                        onChange={(e) =>
                          onUpdateWidget(selectedWidget.id, {
                            useExcelFormula: e.target.checked,
                            excelFormula:
                              selectedWidget.excelFormula ||
                              `=SOMA(${currentSheet?.name || 'Vendas'}[${selectedWidget.valueField || currentSheet?.columns.find((c) => c.type === 'number')?.name || 'Receita'}])`,
                          })
                        }
                        className="accent-indigo-500"
                      />
                    </label>
                    {selectedWidget.useExcelFormula && (
                      <button
                        type="button"
                        onClick={onFocusFormulaBar}
                        className="w-full rounded-lg border border-indigo-500/40 bg-indigo-600/20 px-2 py-1 text-[11px] font-semibold text-indigo-200 transition hover:bg-indigo-600/35"
                      >
                        ↑ Editar na Barra de Fórmulas Superior
                      </button>
                    )}
                  </div>
                )}
              </div>
            ) : (
              /* Texto / Cabeçalho */
              <div className="space-y-2.5 rounded-xl border border-slate-800 bg-slate-900/50 p-3">
                <div>
                  <label className={labelClass}>Conteúdo (suporta {'{=SOMA(Aba[Coluna])}'})</label>
                  <textarea
                    rows={4}
                    value={selectedWidget.textContent || ''}
                    onChange={(e) =>
                      onUpdateWidget(selectedWidget.id, { textContent: e.target.value })
                    }
                    className={inputClass}
                  />
                </div>
                <div className="grid grid-cols-2 gap-2">
                  <div>
                    <label className={labelClass}>Tamanho</label>
                    <select
                      value={selectedWidget.textSize || 'lg'}
                      onChange={(e) =>
                        onUpdateWidget(selectedWidget.id, {
                          textSize: e.target.value as DashboardWidget['textSize'],
                        })
                      }
                      className={selectClass}
                    >
                      <option value="sm">Pequeno</option>
                      <option value="md">Normal</option>
                      <option value="lg">Grande</option>
                      <option value="xl">Extra Grande</option>
                      <option value="2xl">Título Hero</option>
                    </select>
                  </div>
                  <div>
                    <label className={labelClass}>Alinhamento</label>
                    <select
                      value={selectedWidget.textAlign || 'left'}
                      onChange={(e) =>
                        onUpdateWidget(selectedWidget.id, {
                          textAlign: e.target.value as DashboardWidget['textAlign'],
                        })
                      }
                      className={selectClass}
                    >
                      <option value="left">Esquerda</option>
                      <option value="center">Centro</option>
                      <option value="right">Direita</option>
                    </select>
                  </div>
                </div>
              </div>
            )}

            {/* 3. META / MÉDIA DE REFERÊNCIA (CAMPO DA PLANILHA OU FIXO) PARA KPI / GAUGE */}
            {(selectedWidget.type === 'kpi' || selectedWidget.type === 'gauge') && (
              <div className="space-y-2.5 rounded-xl border border-slate-800 bg-slate-900/50 p-3">
                <div className="text-[11px] font-bold tracking-wide text-emerald-300 uppercase">
                  Meta / Referência (Planilha)
                </div>

                <div className="grid grid-cols-3 gap-1">
                  {(
                    [
                      { id: 'none', label: 'Nenhuma' },
                      { id: 'field', label: 'Da Planilha' },
                      { id: 'fixed', label: 'Valor Fixo' },
                    ] as const
                  ).map((opt) => (
                    <button
                      key={opt.id}
                      type="button"
                      onClick={() => {
                        const firstNum = kpiTargetSheetObj?.columns.find(
                          (c) => c.type === 'number',
                        )?.name;
                        onUpdateWidget(selectedWidget.id, {
                          kpiTargetMode: opt.id,
                          kpiTargetSheet:
                            opt.id === 'field'
                              ? selectedWidget.kpiTargetSheet || currentSheet?.name
                              : selectedWidget.kpiTargetSheet,
                          kpiTargetField:
                            opt.id === 'field'
                              ? selectedWidget.kpiTargetField || firstNum
                              : selectedWidget.kpiTargetField,
                          kpiTargetAggregation:
                            opt.id === 'field'
                              ? selectedWidget.kpiTargetAggregation || 'avg'
                              : selectedWidget.kpiTargetAggregation,
                        });
                      }}
                      className={`rounded-lg py-1.5 text-[11px] font-semibold transition ${
                        kpiTargetMode === opt.id
                          ? 'bg-emerald-600 text-white'
                          : 'bg-slate-800 text-slate-400 hover:text-white'
                      }`}
                    >
                      {opt.label}
                    </button>
                  ))}
                </div>

                {kpiTargetMode === 'field' && (
                  <div className="space-y-2">
                    <div>
                      <label className={labelClass}>Aba da Referência / Meta</label>
                      <select
                        value={selectedWidget.kpiTargetSheet || currentSheet?.name || ''}
                        onChange={(e) => {
                          const sObj = integratedSheets.find((s) => s.name === e.target.value);
                          onUpdateWidget(selectedWidget.id, {
                            kpiTargetMode: 'field',
                            kpiTargetSheet: e.target.value,
                            kpiTargetField:
                              sObj?.columns.find((c) => c.type === 'number')?.name ??
                              sObj?.columns[0]?.name,
                          });
                        }}
                        className={selectClass}
                      >
                        {integratedSheets.map((s) => (
                          <option key={s.id} value={s.name}>
                            {s.name}
                          </option>
                        ))}
                      </select>
                    </div>
                    <div className="grid grid-cols-2 gap-2">
                      <div>
                        <label className={labelClass}>Coluna da Planilha</label>
                        <select
                          value={selectedWidget.kpiTargetField || ''}
                          onChange={(e) =>
                            onUpdateWidget(selectedWidget.id, {
                              kpiTargetMode: 'field',
                              kpiTargetField: e.target.value,
                            })
                          }
                          className={selectClass}
                        >
                          {(kpiTargetSheetObj?.columns ?? []).map((c) => (
                            <option key={c.name} value={c.name}>
                              {c.name}
                            </option>
                          ))}
                        </select>
                      </div>
                      <div>
                        <label className={labelClass}>Cálculo</label>
                        <select
                          value={selectedWidget.kpiTargetAggregation || 'avg'}
                          onChange={(e) =>
                            onUpdateWidget(selectedWidget.id, {
                              kpiTargetMode: 'field',
                              kpiTargetAggregation: e.target.value as AggregationType,
                            })
                          }
                          className={selectClass}
                        >
                          <option value="avg">Média</option>
                          <option value="sum">Soma</option>
                          <option value="max">Máximo</option>
                          <option value="min">Mínimo</option>
                          <option value="median">Mediana</option>
                        </select>
                      </div>
                    </div>
                  </div>
                )}

                {kpiTargetMode === 'fixed' && (
                  <div>
                    <label className={labelClass}>Valor Manual</label>
                    <input
                      type="number"
                      value={selectedWidget.kpiTarget ?? ''}
                      onChange={(e) =>
                        onUpdateWidget(selectedWidget.id, {
                          kpiTargetMode: 'fixed',
                          kpiTarget: e.target.value ? Number(e.target.value) : undefined,
                        })
                      }
                      placeholder="Ex: 3500000"
                      className={inputClass}
                    />
                  </div>
                )}
              </div>
            )}

            {/* 4. SELETOR DE ÍCONE DO CARD KPI (COM OPÇÃO SEM ÍCONE) */}
            {selectedWidget.type === 'kpi' && (
              <div className="space-y-2 rounded-xl border border-slate-800 bg-slate-900/50 p-3">
                <div className="flex items-center justify-between">
                  <span className="text-[11px] font-bold tracking-wide text-slate-300 uppercase">
                    Figura / Ícone do Card
                  </span>
                  <span className="text-[10px] text-slate-400">
                    {KPI_ICON_OPTIONS.find((o) => o.id === (selectedWidget.kpiIcon || 'TrendingUp'))
                      ?.label || 'Personalizado'}
                  </span>
                </div>
                <div className="grid grid-cols-6 gap-1.5">
                  {KPI_ICON_OPTIONS.map((opt) => {
                    const active = (selectedWidget.kpiIcon || 'TrendingUp') === opt.id;
                    const IconComp = opt.Icon;
                    return (
                      <button
                        key={opt.id}
                        type="button"
                        title={opt.label}
                        onClick={() => onUpdateWidget(selectedWidget.id, { kpiIcon: opt.id })}
                        className={`flex h-9 items-center justify-center rounded-lg border transition ${
                          active
                            ? 'border-indigo-400 bg-indigo-600/30 text-white'
                            : 'border-slate-800 bg-slate-900 text-slate-400 hover:border-slate-600 hover:text-white'
                        }`}
                      >
                        {IconComp ? (
                          <IconComp className="h-4 w-4" />
                        ) : (
                          <Ban className="h-3.5 w-3.5 text-rose-400" />
                        )}
                      </button>
                    );
                  })}
                </div>
              </div>
            )}

            {/* 5. TÍTULO E SUBTÍTULO (APÓS OS CAMPOS DE DADOS) */}
            <div className="space-y-2 rounded-xl border border-slate-800 bg-slate-900/40 p-3">
              <div className="text-[11px] font-bold tracking-wide text-slate-400 uppercase">
                Identificação
              </div>
              <div>
                <label className={labelClass}>Título do Visual</label>
                <input
                  value={selectedWidget.title}
                  onChange={(e) => onUpdateWidget(selectedWidget.id, { title: e.target.value })}
                  className={inputClass}
                />
              </div>
              <div>
                <label className={labelClass}>Subtítulo (opcional)</label>
                <input
                  value={selectedWidget.subtitle || ''}
                  onChange={(e) => onUpdateWidget(selectedWidget.id, { subtitle: e.target.value })}
                  className={inputClass}
                  placeholder="Ex: Acumulado no trimestre"
                />
              </div>
            </div>
          </>
        )}

        {/* TAB 2: ANALYTICS & DATA SCIENCE */}
        {activeTab === 'analytics' && selectedWidget && (
          <div className="space-y-4">
            <div className="rounded-xl border border-amber-500/30 bg-amber-500/8 p-3">
              <div className="mb-2 flex items-center gap-1.5 text-xs font-bold text-amber-300">
                <Activity className="h-4 w-4" />
                Regressão Automática & Tendência
              </div>
              <div className="space-y-2.5">
                <div>
                  <label className={labelClass}>Modelo de Regressão</label>
                  <select
                    value={selectedWidget.analytics.regressionType}
                    onChange={(e) =>
                      updateAnalytics({ regressionType: e.target.value as RegressionType })
                    }
                    className={selectClass}
                  >
                    <option value="none">Desativada</option>
                    <option value="auto">★ Automática (Melhor R² Ajustado)</option>
                    <option value="linear">Linear (OLS: y = ax + b)</option>
                    <option value="polynomial2">Polinomial Grau 2 (Quadrática)</option>
                    <option value="polynomial3">Polinomial Grau 3 (Cúbica)</option>
                    <option value="exponential">Exponencial (y = a·e^bx)</option>
                    <option value="logarithmic">Logarítmica (y = a·ln(x) + b)</option>
                    <option value="power">Potência (y = a·x^b)</option>
                  </select>
                </div>

                {selectedWidget.analytics.regressionType !== 'none' && (
                  <div className="space-y-2 pt-1">
                    <label className="flex items-center justify-between text-xs">
                      <span>Mostrar Equação no Gráfico</span>
                      <input
                        type="checkbox"
                        checked={selectedWidget.analytics.showEquation}
                        onChange={(e) => updateAnalytics({ showEquation: e.target.checked })}
                        className="accent-amber-500"
                      />
                    </label>
                    <label className="flex items-center justify-between text-xs">
                      <span>Mostrar Coeficiente R²</span>
                      <input
                        type="checkbox"
                        checked={selectedWidget.analytics.showR2}
                        onChange={(e) => updateAnalytics({ showR2: e.target.checked })}
                        className="accent-amber-500"
                      />
                    </label>
                    <label className="flex items-center justify-between text-xs">
                      <span>Banda de Confiança (IC 95%)</span>
                      <input
                        type="checkbox"
                        checked={selectedWidget.analytics.showConfidenceBand}
                        onChange={(e) => updateAnalytics({ showConfidenceBand: e.target.checked })}
                        className="accent-amber-500"
                      />
                    </label>

                    <div>
                      <label className={labelClass}>
                        Previsão Futura (Forecast):{' '}
                        <strong className="text-emerald-400">
                          {selectedWidget.analytics.forecastPeriods} período(s)
                        </strong>
                      </label>
                      <input
                        type="range"
                        min={0}
                        max={12}
                        value={selectedWidget.analytics.forecastPeriods}
                        onChange={(e) =>
                          updateAnalytics({ forecastPeriods: Number(e.target.value) })
                        }
                        className="w-full accent-emerald-500"
                      />
                    </div>
                  </div>
                )}
              </div>
            </div>

            <div className="space-y-2.5 rounded-xl border border-slate-800 bg-slate-900/60 p-3">
              <div className="text-xs font-bold text-cyan-300">
                Ferramentas Executivas & Estatísticas
              </div>

              <div>
                <label className={labelClass}>
                  Média Móvel:{' '}
                  <strong>
                    {selectedWidget.analytics.movingAveragePeriod === 0
                      ? 'Off'
                      : `${selectedWidget.analytics.movingAveragePeriod} períodos`}
                  </strong>
                </label>
                <input
                  type="range"
                  min={0}
                  max={12}
                  value={selectedWidget.analytics.movingAveragePeriod}
                  onChange={(e) =>
                    updateAnalytics({ movingAveragePeriod: Number(e.target.value) })
                  }
                  className="w-full accent-cyan-400"
                />
              </div>

              <label className="flex items-center justify-between text-xs">
                <span>Linha de Média (automática da série)</span>
                <input
                  type="checkbox"
                  checked={selectedWidget.analytics.showAverageLine}
                  onChange={(e) => updateAnalytics({ showAverageLine: e.target.checked })}
                  className="accent-indigo-500"
                />
              </label>

              <label className="flex items-center justify-between text-xs">
                <span>Linha de Mediana</span>
                <input
                  type="checkbox"
                  checked={selectedWidget.analytics.showMedianLine}
                  onChange={(e) => updateAnalytics({ showMedianLine: e.target.checked })}
                  className="accent-indigo-500"
                />
              </label>

              <label className="flex items-center justify-between text-xs">
                <span>Banda de Desvio Padrão (±1σ)</span>
                <input
                  type="checkbox"
                  checked={selectedWidget.analytics.showStdDevBand}
                  onChange={(e) => updateAnalytics({ showStdDevBand: e.target.checked })}
                  className="accent-indigo-500"
                />
              </label>

              <label className="flex items-center justify-between text-xs">
                <span>Detectar Outliers / Anomalias (IQR/Z)</span>
                <input
                  type="checkbox"
                  checked={selectedWidget.analytics.highlightOutliers}
                  onChange={(e) => updateAnalytics({ highlightOutliers: e.target.checked })}
                  className="accent-rose-500"
                />
              </label>

              <label className="flex items-center justify-between text-xs">
                <span>Curva Pareto 80-20 (% Acumulado)</span>
                <input
                  type="checkbox"
                  checked={selectedWidget.analytics.showParetoLine}
                  onChange={(e) => updateAnalytics({ showParetoLine: e.target.checked })}
                  className="accent-amber-500"
                />
              </label>

              {/* Linha de Meta / Média a partir de Coluna da Planilha */}
              <div className="space-y-2 border-t border-slate-800 pt-2.5">
                <div className="text-[11px] font-bold text-emerald-300">
                  Linha de Meta / Média (Coluna da Planilha)
                </div>
                <div className="grid grid-cols-3 gap-1">
                  {(
                    [
                      { id: 'none', label: 'Off' },
                      { id: 'field', label: 'Da Planilha' },
                      { id: 'fixed', label: 'Manual' },
                    ] as const
                  ).map((opt) => (
                    <button
                      key={opt.id}
                      type="button"
                      onClick={() => {
                        const firstNum = analyticsTargetSheetObj?.columns.find(
                          (c) => c.type === 'number',
                        )?.name;
                        updateAnalytics({
                          targetMode: opt.id,
                          targetSheet:
                            opt.id === 'field'
                              ? selectedWidget.analytics.targetSheet || currentSheet?.name
                              : selectedWidget.analytics.targetSheet,
                          targetField:
                            opt.id === 'field'
                              ? selectedWidget.analytics.targetField || firstNum
                              : selectedWidget.analytics.targetField,
                          targetAggregation:
                            opt.id === 'field'
                              ? selectedWidget.analytics.targetAggregation || 'avg'
                              : selectedWidget.analytics.targetAggregation,
                        });
                      }}
                      className={`rounded-lg py-1 text-[11px] font-semibold transition ${
                        analyticsTargetMode === opt.id
                          ? 'bg-emerald-600 text-white'
                          : 'bg-slate-800 text-slate-400 hover:text-white'
                      }`}
                    >
                      {opt.label}
                    </button>
                  ))}
                </div>

                {analyticsTargetMode === 'field' && (
                  <div className="space-y-2">
                    <div>
                      <label className={labelClass}>Aba</label>
                      <select
                        value={selectedWidget.analytics.targetSheet || currentSheet?.name || ''}
                        onChange={(e) => {
                          const sObj = integratedSheets.find((s) => s.name === e.target.value);
                          updateAnalytics({
                            targetMode: 'field',
                            targetSheet: e.target.value,
                            targetField:
                              sObj?.columns.find((c) => c.type === 'number')?.name ??
                              sObj?.columns[0]?.name,
                          });
                        }}
                        className={selectClass}
                      >
                        {integratedSheets.map((s) => (
                          <option key={s.id} value={s.name}>
                            {s.name}
                          </option>
                        ))}
                      </select>
                    </div>
                    <div className="grid grid-cols-2 gap-2">
                      <div>
                        <label className={labelClass}>Coluna</label>
                        <select
                          value={selectedWidget.analytics.targetField || ''}
                          onChange={(e) =>
                            updateAnalytics({ targetMode: 'field', targetField: e.target.value })
                          }
                          className={selectClass}
                        >
                          {(analyticsTargetSheetObj?.columns ?? []).map((c) => (
                            <option key={c.name} value={c.name}>
                              {c.name}
                            </option>
                          ))}
                        </select>
                      </div>
                      <div>
                        <label className={labelClass}>Agregação</label>
                        <select
                          value={selectedWidget.analytics.targetAggregation || 'avg'}
                          onChange={(e) =>
                            updateAnalytics({
                              targetMode: 'field',
                              targetAggregation: e.target.value as AggregationType,
                            })
                          }
                          className={selectClass}
                        >
                          <option value="avg">Média</option>
                          <option value="sum">Soma</option>
                          <option value="max">Máximo</option>
                          <option value="min">Mínimo</option>
                          <option value="median">Mediana</option>
                        </select>
                      </div>
                    </div>
                    <div>
                      <label className={labelClass}>Rótulo da Linha</label>
                      <input
                        value={selectedWidget.analytics.targetLabel || ''}
                        onChange={(e) => updateAnalytics({ targetLabel: e.target.value })}
                        placeholder="Ex: Meta / Média Orçada"
                        className={inputClass}
                      />
                    </div>
                  </div>
                )}

                {analyticsTargetMode === 'fixed' && (
                  <div className="grid grid-cols-2 gap-2">
                    <div>
                      <label className={labelClass}>Valor Manual</label>
                      <input
                        type="number"
                        value={selectedWidget.analytics.targetValue ?? ''}
                        onChange={(e) =>
                          updateAnalytics({
                            targetMode: 'fixed',
                            targetValue: e.target.value ? Number(e.target.value) : undefined,
                          })
                        }
                        placeholder="Ex: 50000"
                        className={inputClass}
                      />
                    </div>
                    <div>
                      <label className={labelClass}>Rótulo</label>
                      <input
                        value={selectedWidget.analytics.targetLabel || ''}
                        onChange={(e) => updateAnalytics({ targetLabel: e.target.value })}
                        placeholder="Meta"
                        className={inputClass}
                      />
                    </div>
                  </div>
                )}
              </div>
            </div>
          </div>
        )}

        {/* TAB 3: WIDGET STYLE, COLORS PER VARIABLE & POSITION */}
        {activeTab === 'style' && selectedWidget && (
          <div className="space-y-4">
            {/* Cores individuais por variável/categoria */}
            {colorVariables.length > 0 && (
              <div className="space-y-2.5 rounded-xl border border-indigo-500/30 bg-indigo-500/6 p-3">
                <div className="flex items-center justify-between">
                  <span className="text-xs font-bold text-indigo-300">
                    Cores por Variável / Categoria
                  </span>
                  {selectedWidget.style.seriesColors &&
                    Object.keys(selectedWidget.style.seriesColors).length > 0 && (
                      <button
                        type="button"
                        onClick={() => updateStyle({ seriesColors: undefined })}
                        className="inline-flex items-center gap-1 rounded-md border border-slate-700 bg-slate-900 px-1.5 py-0.5 text-[10px] text-slate-300 hover:text-white"
                      >
                        <RotateCcw className="h-2.5 w-2.5" />
                        Resetar
                      </button>
                    )}
                </div>

                <div className="max-h-52 space-y-1.5 overflow-y-auto pr-1">
                  {colorVariables.map((varName, idx) => {
                    const currentColor =
                      selectedWidget.style.seriesColors?.[varName] ||
                      theme.palette[idx % theme.palette.length];
                    return (
                      <div
                        key={varName}
                        className="flex items-center justify-between gap-2 rounded-lg border border-slate-800 bg-slate-900/80 px-2.5 py-1.5"
                      >
                        <span className="truncate text-xs text-slate-200" title={varName}>
                          {varName}
                        </span>
                        <div className="flex shrink-0 items-center gap-1.5">
                          <span className="font-mono text-[10px] text-slate-400">
                            {currentColor}
                          </span>
                          <input
                            type="color"
                            value={currentColor}
                            onChange={(e) => updateSeriesColor(varName, e.target.value)}
                            className="h-6 w-8 cursor-pointer rounded border border-slate-700 bg-transparent"
                          />
                        </div>
                      </div>
                    );
                  })}
                </div>
              </div>
            )}

            <div className="rounded-xl border border-slate-800 bg-slate-900/60 p-3">
              <div className="mb-2 flex items-center gap-1.5 text-xs font-bold text-slate-200">
                <Layout className="h-3.5 w-3.5 text-indigo-400" />
                Posicionamento & Tamanho (px)
              </div>
              <div className="grid grid-cols-2 gap-2">
                <div>
                  <label className={labelClass}>Posição X</label>
                  <input
                    type="number"
                    value={selectedWidget.x}
                    onChange={(e) => onUpdateWidget(selectedWidget.id, { x: Number(e.target.value) })}
                    className={inputClass}
                  />
                </div>
                <div>
                  <label className={labelClass}>Posição Y</label>
                  <input
                    type="number"
                    value={selectedWidget.y}
                    onChange={(e) => onUpdateWidget(selectedWidget.id, { y: Number(e.target.value) })}
                    className={inputClass}
                  />
                </div>
                <div>
                  <label className={labelClass}>Largura (W)</label>
                  <input
                    type="number"
                    value={selectedWidget.w}
                    onChange={(e) =>
                      onUpdateWidget(selectedWidget.id, { w: Math.max(160, Number(e.target.value)) })
                    }
                    className={inputClass}
                  />
                </div>
                <div>
                  <label className={labelClass}>Altura (H)</label>
                  <input
                    type="number"
                    value={selectedWidget.h}
                    onChange={(e) =>
                      onUpdateWidget(selectedWidget.id, { h: Math.max(64, Number(e.target.value)) })
                    }
                    className={inputClass}
                  />
                </div>
              </div>
            </div>

            <div className="space-y-2.5 rounded-xl border border-slate-800 bg-slate-900/60 p-3">
              <div className="text-xs font-bold text-slate-200">Aparência do Cartão</div>
              <div className="grid grid-cols-2 gap-2">
                <div>
                  <label className={labelClass}>Cor de Destaque</label>
                  <input
                    type="color"
                    value={selectedWidget.style.accentColor || theme.accentColor}
                    onChange={(e) => updateStyle({ accentColor: e.target.value })}
                    className="h-8 w-full cursor-pointer rounded border border-slate-700 bg-slate-900"
                  />
                </div>
                <div>
                  <label className={labelClass}>Cor de Fundo</label>
                  <div className="flex items-center gap-1">
                    <input
                      type="color"
                      value={selectedWidget.style.backgroundColor || '#111827'}
                      onChange={(e) => updateStyle({ backgroundColor: e.target.value })}
                      className="h-8 w-full cursor-pointer rounded border border-slate-700 bg-slate-900"
                    />
                    {selectedWidget.style.backgroundColor && (
                      <button
                        type="button"
                        onClick={() => updateStyle({ backgroundColor: undefined })}
                        className="rounded border border-slate-700 px-1.5 py-1 text-[10px] text-slate-400 hover:text-white"
                      >
                        Reset
                      </button>
                    )}
                  </div>
                </div>
              </div>

              <div>
                <label className={labelClass}>
                  Arredondamento: {selectedWidget.style.borderRadius}px
                </label>
                <input
                  type="range"
                  min={0}
                  max={28}
                  value={selectedWidget.style.borderRadius}
                  onChange={(e) => updateStyle({ borderRadius: Number(e.target.value) })}
                  className="w-full accent-indigo-500"
                />
              </div>

              <div>
                <label className={labelClass}>
                  Opacidade (Glass): {Math.round(selectedWidget.style.opacity * 100)}%
                </label>
                <input
                  type="range"
                  min={0.35}
                  max={1}
                  step={0.05}
                  value={selectedWidget.style.opacity}
                  onChange={(e) => updateStyle({ opacity: Number(e.target.value) })}
                  className="w-full accent-indigo-500"
                />
              </div>

              <div>
                <label className={labelClass}>Sombra</label>
                <select
                  value={selectedWidget.style.shadow}
                  onChange={(e) =>
                    updateStyle({ shadow: e.target.value as DashboardWidget['style']['shadow'] })
                  }
                  className={selectClass}
                >
                  <option value="none">Sem sombra</option>
                  <option value="sm">Suave</option>
                  <option value="md">Média (Moderno)</option>
                  <option value="lg">Elevada</option>
                </select>
              </div>

              <div className="space-y-2 pt-1 text-xs">
                <label className="flex items-center justify-between">
                  <span>Exibir Cabeçalho</span>
                  <input
                    type="checkbox"
                    checked={selectedWidget.style.showHeader}
                    onChange={(e) => updateStyle({ showHeader: e.target.checked })}
                    className="accent-indigo-500"
                  />
                </label>
                <label className="flex items-center justify-between">
                  <span>Exibir Legenda</span>
                  <input
                    type="checkbox"
                    checked={selectedWidget.style.showLegend}
                    onChange={(e) => updateStyle({ showLegend: e.target.checked })}
                    className="accent-indigo-500"
                  />
                </label>

                {selectedWidget.style.showLegend && (
                  <div>
                    <label className={labelClass}>Posição da Legenda</label>
                    <select
                      value={selectedWidget.style.legendPosition || 'bottom'}
                      onChange={(e) =>
                        updateStyle({
                          legendPosition: e.target.value as 'bottom' | 'right' | 'top',
                        })
                      }
                      className={selectClass}
                    >
                      <option value="bottom">Inferior</option>
                      <option value="right">Lateral Direita</option>
                      <option value="top">Superior</option>
                    </select>
                  </div>
                )}

                <label className="flex items-center justify-between">
                  <span>Rótulos de Dados</span>
                  <input
                    type="checkbox"
                    checked={selectedWidget.style.showDataLabels}
                    onChange={(e) => updateStyle({ showDataLabels: e.target.checked })}
                    className="accent-indigo-500"
                  />
                </label>

                {selectedWidget.style.showDataLabels && (
                  <div className="space-y-2 rounded-lg border border-slate-800 bg-slate-950/60 p-2">
                    <div>
                      <label className={labelClass}>Conteúdo do Rótulo</label>
                      <select
                        value={
                          selectedWidget.style.dataLabelMode ||
                          (selectedWidget.type === 'pie' || selectedWidget.type === 'donut'
                            ? 'value-percent'
                            : 'value')
                        }
                        onChange={(e) =>
                          updateStyle({ dataLabelMode: e.target.value as DataLabelMode })
                        }
                        className={selectClass}
                      >
                        <option value="value">Valor</option>
                        <option value="percent">Percentual (%)</option>
                        <option value="value-percent">Valor + Percentual (%)</option>
                        {(selectedWidget.type === 'pie' || selectedWidget.type === 'donut') && (
                          <>
                            <option value="name-percent">Nome + Percentual (%)</option>
                            <option value="name-value-percent">Nome + Valor + %</option>
                          </>
                        )}
                      </select>
                    </div>
                    {(selectedWidget.type === 'pie' || selectedWidget.type === 'donut') && (
                      <div>
                        <label className={labelClass}>Posição do Rótulo</label>
                        <select
                          value={selectedWidget.style.dataLabelPosition || 'outside'}
                          onChange={(e) =>
                            updateStyle({
                              dataLabelPosition: e.target.value as 'outside' | 'inside',
                            })
                          }
                          className={selectClass}
                        >
                          <option value="outside">Externo (com linha guia)</option>
                          <option value="inside">Interno (dentro da fatia)</option>
                        </select>
                      </div>
                    )}
                  </div>
                )}

                {selectedWidget.type === 'donut' && (
                  <label className="flex items-center justify-between">
                    <span>Total Central na Rosca</span>
                    <input
                      type="checkbox"
                      checked={selectedWidget.style.showDonutCenterTotal !== false}
                      onChange={(e) => updateStyle({ showDonutCenterTotal: e.target.checked })}
                      className="accent-indigo-500"
                    />
                  </label>
                )}

                {selectedWidget.seriesField &&
                  ['bar', 'horizontalBar', 'line', 'area'].includes(selectedWidget.type) && (
                    <label className="flex items-center justify-between">
                      <span>Empilhar Séries (Stacked)</span>
                      <input
                        type="checkbox"
                        checked={selectedWidget.style.stacked}
                        onChange={(e) => updateStyle({ stacked: e.target.checked })}
                        className="accent-indigo-500"
                      />
                    </label>
                  )}

                <label className="flex items-center justify-between">
                  <span>Linhas de Grade</span>
                  <input
                    type="checkbox"
                    checked={selectedWidget.style.showGridLines}
                    onChange={(e) => updateStyle({ showGridLines: e.target.checked })}
                    className="accent-indigo-500"
                  />
                </label>
                <label className="flex items-center justify-between">
                  <span>Curva Suave (Smooth)</span>
                  <input
                    type="checkbox"
                    checked={selectedWidget.style.smoothLine}
                    onChange={(e) => updateStyle({ smoothLine: e.target.checked })}
                    className="accent-indigo-500"
                  />
                </label>
              </div>
            </div>
          </div>
        )}

        {/* TAB 4: PAGE, THEME, BACKGROUND & NAVIGATION MENU */}
        {activeTab === 'page' && (
          <div className="space-y-4">
            {/* Theme Gallery */}
            <div className="space-y-2">
              <div className="text-xs font-bold text-slate-200">Temas Profissionais</div>
              <div className="grid grid-cols-2 gap-2">
                {DASHBOARD_THEMES.map((t) => {
                  const active = project.themeId === t.id;
                  return (
                    <button
                      key={t.id}
                      onClick={() =>
                        onUpdateProject({ themeId: t.id, customBackground: undefined })
                      }
                      className={`rounded-xl border p-2 text-left transition ${
                        active
                          ? 'border-indigo-500 ring-2 ring-indigo-500/30'
                          : 'border-slate-800 hover:border-slate-600'
                      }`}
                      style={{
                        background:
                          t.background.mode === 'gradient'
                            ? `linear-gradient(135deg, ${t.background.gradientFrom}, ${t.background.gradientTo})`
                            : t.background.color,
                      }}
                    >
                      <div
                        className="truncate text-[11px] font-bold"
                        style={{ color: t.textColor }}
                      >
                        {t.name}
                      </div>
                      <div className="mt-1.5 flex gap-1">
                        {t.palette.slice(0, 6).map((c) => (
                          <span
                            key={c}
                            className="h-2.5 w-2.5 rounded-full border border-black/10"
                            style={{ backgroundColor: c }}
                          />
                        ))}
                      </div>
                    </button>
                  );
                })}
              </div>
            </div>

            {/* Navigation Menu Config */}
            <div className="space-y-2.5 rounded-xl border border-slate-800 bg-slate-900/60 p-3">
              <div className="text-xs font-bold text-indigo-300">Menu Navegável de Páginas</div>
              <div>
                <label className={labelClass}>Tipo de Menu</label>
                <select
                  value={project.navigation.style}
                  onChange={(e) =>
                    onUpdateProject({
                      navigation: {
                        ...project.navigation,
                        style: e.target.value as MenuStyle,
                      },
                    })
                  }
                  className={selectClass}
                >
                  <option value="sidebar">Sidebar Lateral Expandida</option>
                  <option value="rail">Sidebar Compacta (Ícones Rail)</option>
                  <option value="topbar">Barra Superior Horizontal</option>
                  <option value="floating-pills">Abas Flutuantes (Pills)</option>
                  <option value="hidden">Oculto (Tela Limpa)</option>
                </select>
              </div>

              {project.navigation.style === 'floating-pills' && (
                <div>
                  <label className={labelClass}>Posição dos Pills</label>
                  <select
                    value={project.navigation.position}
                    onChange={(e) =>
                      onUpdateProject({
                        navigation: {
                          ...project.navigation,
                          position: e.target.value as 'top' | 'bottom',
                        },
                      })
                    }
                    className={selectClass}
                  >
                    <option value="top">Topo</option>
                    <option value="bottom">Rodapé</option>
                  </select>
                </div>
              )}

              <div>
                <label className={labelClass}>Título da Marca / Empresa</label>
                <input
                  value={project.navigation.brandTitle}
                  onChange={(e) =>
                    onUpdateProject({
                      navigation: { ...project.navigation, brandTitle: e.target.value },
                    })
                  }
                  className={inputClass}
                />
              </div>
              <div>
                <label className={labelClass}>Subtítulo da Marca</label>
                <input
                  value={project.navigation.brandSubtitle}
                  onChange={(e) =>
                    onUpdateProject({
                      navigation: { ...project.navigation, brandSubtitle: e.target.value },
                    })
                  }
                  className={inputClass}
                />
              </div>
            </div>

            {/* Custom Background */}
            <div className="space-y-2.5 rounded-xl border border-slate-800 bg-slate-900/60 p-3">
              <div className="text-xs font-bold text-cyan-300">Plano de Fundo do Dash</div>
              <div className="grid grid-cols-3 gap-1">
                {(['solid', 'gradient', 'image'] as const).map((m) => (
                  <button
                    key={m}
                    onClick={() => updateBackground({ mode: m })}
                    className={`rounded-lg py-1.5 text-[11px] font-semibold capitalize transition ${
                      bg.mode === m
                        ? 'bg-indigo-600 text-white'
                        : 'bg-slate-800 text-slate-400 hover:text-white'
                    }`}
                  >
                    {m === 'solid' ? 'Sólido' : m === 'gradient' ? 'Gradiente' : 'Imagem'}
                  </button>
                ))}
              </div>

              {bg.mode === 'solid' && (
                <div>
                  <label className={labelClass}>Cor de Fundo</label>
                  <input
                    type="color"
                    value={bg.color}
                    onChange={(e) => updateBackground({ color: e.target.value })}
                    className="h-9 w-full cursor-pointer rounded border border-slate-700 bg-slate-900"
                  />
                </div>
              )}

              {bg.mode === 'gradient' && (
                <>
                  <div className="grid grid-cols-3 gap-2">
                    <div>
                      <label className={labelClass}>Cor 1</label>
                      <input
                        type="color"
                        value={bg.gradientFrom}
                        onChange={(e) => updateBackground({ gradientFrom: e.target.value })}
                        className="h-8 w-full cursor-pointer rounded border border-slate-700"
                      />
                    </div>
                    <div>
                      <label className={labelClass}>Meio</label>
                      <input
                        type="color"
                        value={bg.gradientVia || bg.gradientFrom}
                        onChange={(e) => updateBackground({ gradientVia: e.target.value })}
                        className="h-8 w-full cursor-pointer rounded border border-slate-700"
                      />
                    </div>
                    <div>
                      <label className={labelClass}>Cor 2</label>
                      <input
                        type="color"
                        value={bg.gradientTo}
                        onChange={(e) => updateBackground({ gradientTo: e.target.value })}
                        className="h-8 w-full cursor-pointer rounded border border-slate-700"
                      />
                    </div>
                  </div>
                  <div>
                    <label className={labelClass}>Ângulo: {bg.gradientAngle}°</label>
                    <input
                      type="range"
                      min={0}
                      max={360}
                      value={bg.gradientAngle}
                      onChange={(e) => updateBackground({ gradientAngle: Number(e.target.value) })}
                      className="w-full accent-indigo-500"
                    />
                  </div>
                </>
              )}

              {bg.mode === 'image' && (
                <div className="space-y-2">
                  <label className="flex cursor-pointer items-center justify-center gap-2 rounded-lg border border-dashed border-slate-600 py-3 text-xs text-slate-300 hover:border-indigo-400">
                    <Upload className="h-4 w-4" />
                    Escolher imagem de fundo
                    <input type="file" accept="image/*" onChange={handleImageUpload} className="hidden" />
                  </label>
                  <div>
                    <label className={labelClass}>
                      Opacidade da Imagem: {Math.round(bg.imageOpacity * 100)}%
                    </label>
                    <input
                      type="range"
                      min={0.05}
                      max={1}
                      step={0.05}
                      value={bg.imageOpacity}
                      onChange={(e) => updateBackground({ imageOpacity: Number(e.target.value) })}
                      className="w-full accent-indigo-500"
                    />
                  </div>
                  <div>
                    <label className={labelClass}>Desfoque (Blur): {bg.imageBlur}px</label>
                    <input
                      type="range"
                      min={0}
                      max={16}
                      value={bg.imageBlur}
                      onChange={(e) => updateBackground({ imageBlur: Number(e.target.value) })}
                      className="w-full accent-indigo-500"
                    />
                  </div>
                </div>
              )}

              <div>
                <label className={labelClass}>Textura / Padrão Sutil</label>
                <select
                  value={bg.pattern}
                  onChange={(e) =>
                    updateBackground({ pattern: e.target.value as BackgroundConfig['pattern'] })
                  }
                  className={selectClass}
                >
                  <option value="none">Nenhum</option>
                  <option value="dots">Grade de Pontos (Moderno)</option>
                  <option value="grid">Linhas Técnicas</option>
                </select>
              </div>
            </div>
          </div>
        )}
      </div>
    </aside>
  );
};
