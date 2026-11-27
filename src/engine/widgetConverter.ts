import { DashboardWidget, WidgetType, WorkbookSheet } from '../types/dashboard';

export const PIVOTABLE_VISUALS: {
  type: WidgetType;
  label: string;
  shortLabel: string;
  group: 'charts' | 'tables' | 'cards';
}[] = [
  { type: 'bar', label: 'Colunas Verticais', shortLabel: 'Colunas', group: 'charts' },
  { type: 'horizontalBar', label: 'Barras Horizontais', shortLabel: 'Barras', group: 'charts' },
  { type: 'line', label: 'Linhas', shortLabel: 'Linhas', group: 'charts' },
  { type: 'area', label: 'Área', shortLabel: 'Área', group: 'charts' },
  { type: 'combo', label: 'Combinado', shortLabel: 'Combo', group: 'charts' },
  { type: 'donut', label: 'Rosca (Donut)', shortLabel: 'Rosca', group: 'charts' },
  { type: 'pie', label: 'Pizza', shortLabel: 'Pizza', group: 'charts' },
  { type: 'funnel', label: 'Funil', shortLabel: 'Funil', group: 'charts' },
  { type: 'treemap', label: 'Treemap', shortLabel: 'Treemap', group: 'charts' },
  { type: 'scatter', label: 'Dispersão (X×Y)', shortLabel: 'Dispersão', group: 'charts' },
  { type: 'radar', label: 'Radar', shortLabel: 'Radar', group: 'charts' },
  { type: 'matrix', label: 'Matriz (Pivot)', shortLabel: 'Matriz', group: 'tables' },
  { type: 'table', label: 'Tabela de Dados', shortLabel: 'Tabela', group: 'tables' },
  { type: 'kpi', label: 'Card KPI', shortLabel: 'Card KPI', group: 'cards' },
  { type: 'gauge', label: 'Velocímetro', shortLabel: 'Gauge', group: 'cards' },
  { type: 'slicer', label: 'Filtro (Slicer)', shortLabel: 'Filtro', group: 'cards' },
];

/**
 * Converte/pivota um visual para outro tipo mantendo ao máximo os campos, aba,
 * agregação, formatação e cores já configurados pelo analista.
 */
export function buildPivotPatch(
  widget: DashboardWidget,
  nextType: WidgetType,
  sheets: WorkbookSheet[],
): Partial<DashboardWidget> {
  const sheet =
    sheets.find((s) => s.name === widget.sheetName) ??
    sheets.find((s) => s.integrated) ??
    sheets[0];

  const firstStr =
    sheet?.columns.find((c) => c.type === 'string')?.name ?? sheet?.columns[0]?.name;
  const numCols = sheet?.columns.filter((c) => c.type === 'number') ?? [];
  const firstNum = numCols[0]?.name ?? sheet?.columns[1]?.name ?? firstStr;
  const secondNum = numCols[1]?.name;

  // Recupera o melhor campo de categoria/eixo e valor a partir do visual atual
  const preservedCategory =
    widget.categoryField ||
    widget.matrixRowField ||
    widget.slicerField ||
    widget.tableColumns?.[0] ||
    firstStr;

  const preservedValue =
    widget.valueField ||
    widget.tableDataBarColumn ||
    firstNum;

  const patch: Partial<DashboardWidget> = {
    type: nextType,
    sheetName: widget.sheetName || sheet?.name,
    categoryField: preservedCategory,
    valueField: preservedValue,
  };

  // Ajustes inteligentes por destino
  if (nextType === 'matrix') {
    const secondStr = sheet?.columns.find(
      (c) => c.type === 'string' && c.name !== preservedCategory,
    )?.name;
    patch.matrixRowField = preservedCategory;
    patch.matrixColField = widget.matrixColField || widget.seriesField || secondStr;
    patch.matrixShowHeatmap = widget.matrixShowHeatmap ?? true;
    patch.matrixShowTotals = widget.matrixShowTotals ?? true;
  } else if (nextType === 'table') {
    const existingCols = widget.tableColumns?.length
      ? widget.tableColumns
      : Array.from(
          new Set(
            [
              preservedCategory,
              preservedValue,
              ...(sheet?.columns.slice(0, 6).map((c) => c.name) ?? []),
            ].filter(Boolean) as string[],
          ),
        );
    patch.tableColumns = existingCols;
    patch.tableDataBarColumn = widget.tableDataBarColumn || preservedValue;
    patch.tableShowTotals = widget.tableShowTotals ?? true;
  } else if (nextType === 'slicer') {
    patch.slicerField = preservedCategory;
    patch.slicerMode = widget.slicerMode || 'buttons';
    patch.slicerGlobal = widget.slicerGlobal ?? true;
  } else if (nextType === 'scatter') {
    patch.categoryField = numCols[0]?.name ?? preservedCategory;
    patch.valueField = numCols[1]?.name ?? preservedValue;
  } else if (nextType === 'combo') {
    patch.secondaryValueField = widget.secondaryValueField || secondNum;
  } else if (nextType === 'pie' || nextType === 'donut') {
    patch.style = {
      ...widget.style,
      showDataLabels: true,
      dataLabelMode: widget.style.dataLabelMode || 'value-percent',
      dataLabelPosition: widget.style.dataLabelPosition || 'outside',
      showDonutCenterTotal: nextType === 'donut' ? (widget.style.showDonutCenterTotal ?? true) : false,
    };
  } else if (nextType === 'bar' || nextType === 'horizontalBar' || nextType === 'funnel') {
    patch.sortBy = widget.sortBy && widget.sortBy !== 'none' ? widget.sortBy : 'value-desc';
    patch.style = {
      ...widget.style,
      showDataLabels: widget.style.showDataLabels ?? true,
    };
  }

  return patch;
}
