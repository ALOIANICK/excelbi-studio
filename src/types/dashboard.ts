export type ColumnDataType = 'string' | 'number' | 'date' | 'boolean';

export interface SheetColumn {
  name: string;
  type: ColumnDataType;
  sampleValues: unknown[];
}

export interface WorkbookSheet {
  id: string;
  name: string;
  columns: SheetColumn[];
  rows: Record<string, unknown>[];
  integrated: boolean; // Escolhida pelo usuário para integrar ao Dashboard
  lastSyncedAt?: string;
}

export type WidgetType =
  | 'kpi'
  | 'bar'
  | 'horizontalBar'
  | 'line'
  | 'area'
  | 'combo'
  | 'pie'
  | 'donut'
  | 'scatter'
  | 'funnel'
  | 'gauge'
  | 'treemap'
  | 'radar'
  | 'matrix'
  | 'table'
  | 'slicer'
  | 'text';

export type AggregationType =
  | 'sum'
  | 'avg'
  | 'count'
  | 'countDistinct'
  | 'min'
  | 'max'
  | 'median';

export type NumberFormatType =
  | 'auto'
  | 'currency-brl'
  | 'currency-usd'
  | 'percent'
  | 'compact'
  | 'integer'
  | 'decimal2';

export type RegressionType =
  | 'none'
  | 'linear'
  | 'polynomial2'
  | 'polynomial3'
  | 'exponential'
  | 'logarithmic'
  | 'power'
  | 'auto';

export interface AnalyticsConfig {
  regressionType: RegressionType;
  showEquation: boolean;
  showR2: boolean;
  showConfidenceBand: boolean;
  movingAveragePeriod: number;
  forecastPeriods: number;
  showAverageLine: boolean;
  showMedianLine: boolean;
  targetMode?: 'none' | 'field' | 'fixed';
  targetSheet?: string;
  targetField?: string;
  targetAggregation?: AggregationType;
  targetValue?: number;
  targetLabel?: string;
  showStdDevBand: boolean;
  highlightOutliers: boolean;
  showParetoLine: boolean;
}

export type SlicerDisplayMode = 'list' | 'dropdown' | 'buttons' | 'range' | 'dateRange' | 'search';

export interface MatrixValueSpec {
  field: string;
  aggregation: AggregationType;
  numberFormat?: NumberFormatType;
  label?: string;
}

export type DataLabelMode =
  | 'value'
  | 'percent'
  | 'value-percent'
  | 'name-percent'
  | 'name-value-percent';

export interface WidgetStyle {
  backgroundColor?: string;
  borderColor?: string;
  borderRadius: number;
  opacity: number;
  shadow: 'none' | 'sm' | 'md' | 'lg';
  accentColor?: string;
  titleColor?: string;
  showHeader: boolean;
  showLegend: boolean;
  legendPosition?: 'bottom' | 'right' | 'top';
  showDataLabels: boolean;
  dataLabelMode?: DataLabelMode;
  dataLabelPosition?: 'outside' | 'inside';
  showDonutCenterTotal?: boolean;
  showGridLines: boolean;
  smoothLine: boolean;
  stacked: boolean;
  padding: number;
  colorPalette?: string[];
  seriesColors?: Record<string, string>;
}

export interface DashboardWidget {
  id: string;
  type: WidgetType;
  title: string;
  subtitle?: string;
  // Posicionamento livre no canvas (em pixels no grid de 1280px de largura de referência)
  x: number;
  y: number;
  w: number;
  h: number;
  zIndex: number;

  // Vínculo com dados
  sheetName?: string;
  categoryField?: string;       // Eixo X / Categorias
  valueField?: string;          // Eixo Y / Métrica principal
  secondaryValueField?: string; // Linha em gráfico Combo ou Eixo Y em Scatter
  seriesField?: string;         // Quebra por legenda / séries agrupadas
  aggregation: AggregationType;
  secondaryAggregation?: AggregationType;
  secondaryNumberFormat?: NumberFormatType;
  secondaryYAxis?: boolean;
  numberFormat: NumberFormatType;
  sortBy?: 'none' | 'value-desc' | 'value-asc' | 'label-asc';
  sortByField?: string;
  reverseOrder?: boolean;
  topN?: number;

  // KPI com fórmula estilo Excel
  useExcelFormula?: boolean;
  excelFormula?: string;        // Ex: =SOMA(Vendas[Receita]) ou =SOMASES(...)
  comparisonFormula?: string;   // Ex: =SOMA(Vendas[Meta]) para variação %
  kpiTargetMode?: 'none' | 'field' | 'fixed';
  kpiTargetSheet?: string;
  kpiTargetField?: string;
  kpiTargetAggregation?: AggregationType;
  kpiTarget?: number;
  kpiPrefix?: string;
  kpiSuffix?: string;
  kpiIcon?: string;             // 'none' para não exibir ícone
  kpiSparklineField?: string;

  // Matriz (Pivot Table estilo Power BI com hierarquia expansível e múltiplos valores)
  matrixRowField?: string;
  matrixRowFields?: string[];
  matrixSubRowField?: string;
  matrixColField?: string;
  matrixValues?: MatrixValueSpec[];
  matrixShowHeatmap?: boolean;
  matrixShowTotals?: boolean;
  matrixShowPercent?: boolean;

  // Tabela
  tableColumns?: string[];
  tableShowTotals?: boolean;
  tableDataBarColumn?: string;
  tableSortColumn?: string;
  tableSortDir?: 'asc' | 'desc';
  // Sincronização da barra de pesquisa (Matriz e Tabela) com os outros gráficos do dashboard
  searchSyncWithDashboard?: boolean;

  // Slicer (Filtro estilo Power BI)
  slicerMode?: SlicerDisplayMode;
  slicerField?: string;
  slicerGlobal?: boolean; // Aplica a todas as páginas

  // Texto / Cabeçalho
  textContent?: string;
  textAlign?: 'left' | 'center' | 'right';
  textSize?: 'sm' | 'md' | 'lg' | 'xl' | '2xl';

  // Ferramentas de Análise de Dados (Regressões, Forecast, Outliers, etc.)
  analytics: AnalyticsConfig;

  // Estilo visual individual
  style: WidgetStyle;
}

export type MenuStyle =
  | 'sidebar'
  | 'rail'
  | 'topbar'
  | 'floating-pills'
  | 'hidden';

export interface BackgroundConfig {
  mode: 'solid' | 'gradient' | 'image';
  color: string;
  gradientFrom: string;
  gradientVia?: string;
  gradientTo: string;
  gradientAngle: number;
  imageDataUrl?: string;
  imageOpacity: number;
  imageBlur: number;
  pattern: 'none' | 'dots' | 'grid';
}

export interface DashboardPage {
  id: string;
  name: string;
  icon: string;
  widgets: DashboardWidget[];
  backgroundOverride?: BackgroundConfig;
}

export interface DashboardTheme {
  id: string;
  name: string;
  mode: 'dark' | 'light';
  background: BackgroundConfig;
  surfaceColor: string;
  surfaceBorder: string;
  textColor: string;
  mutedTextColor: string;
  accentColor: string;
  menuBg: string;
  menuBorder: string;
  palette: string[];
}

export interface SecurityConfig {
  enabled: boolean;
  applyToWithBases: boolean;
  applyToDashOnly: boolean;
  lockTitle: string;
  lockSubtitle: string;
  hint?: string;
  hideBaseSheetsInExcel: boolean;
  // Armazenado de forma segura via hash PBKDF2-SHA256 (nunca em texto claro no JSON salvo)
  passwordSalt?: string;
  passwordVerifier?: string;
}

export interface NavigationConfig {
  style: MenuStyle;
  position: 'left' | 'top' | 'bottom';
  width: number;
  showLogo: boolean;
  brandTitle: string;
  brandSubtitle: string;
}

export interface DashboardProject {
  id: string;
  name: string;
  updatedAt: string;
  themeId: string;
  customBackground?: BackgroundConfig;
  navigation: NavigationConfig;
  security: SecurityConfig;
  pages: DashboardPage[];
  activePageId: string;
  sheets: WorkbookSheet[];
}

export interface ActiveFilter {
  widgetId: string;
  sheetName: string;
  field: string;
  values?: string[];
  range?: [number, number];
  dateRange?: [string, string];
  searchQuery?: string;
  searchFields?: string[];
  global: boolean;
}

export interface CrossFilter {
  sourceWidgetId: string;
  sheetName: string;
  field: string;
  values: string[];
}

export interface CrossFilterClick {
  sourceWidgetId: string;
  sheetName: string;
  field: string;
  value: string;
}

export const DEFAULT_ANALYTICS: AnalyticsConfig = {
  regressionType: 'none',
  showEquation: true,
  showR2: true,
  showConfidenceBand: false,
  movingAveragePeriod: 0,
  forecastPeriods: 0,
  showAverageLine: false,
  showMedianLine: false,
  showStdDevBand: false,
  highlightOutliers: false,
  showParetoLine: false,
};

export const DEFAULT_WIDGET_STYLE: WidgetStyle = {
  borderRadius: 16,
  opacity: 0.94,
  shadow: 'md',
  showHeader: true,
  showLegend: true,
  showDataLabels: false,
  showGridLines: true,
  smoothLine: true,
  stacked: false,
  padding: 14,
};
