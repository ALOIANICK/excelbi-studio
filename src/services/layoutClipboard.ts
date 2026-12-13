import {
  BackgroundConfig,
  DashboardPage,
  DashboardProject,
  DashboardWidget,
  NavigationConfig,
  WorkbookSheet,
} from '../types/dashboard';

const LAYOUT_CLIPBOARD_KEY = 'excelbi-layout-clipboard-v1';

export interface LayoutTemplatePayload {
  format: 'excelbi-layout-v1';
  copiedAt: string;
  sourceName: string;
  themeId: string;
  customBackground?: BackgroundConfig;
  navigation: NavigationConfig;
  pages: DashboardPage[];
  activePageId: string;
}

export function buildLayoutTemplate(project: DashboardProject): LayoutTemplatePayload {
  return {
    format: 'excelbi-layout-v1',
    copiedAt: new Date().toISOString(),
    sourceName: project.name,
    themeId: project.themeId,
    customBackground: project.customBackground
      ? JSON.parse(JSON.stringify(project.customBackground))
      : undefined,
    navigation: JSON.parse(JSON.stringify(project.navigation)),
    pages: JSON.parse(JSON.stringify(project.pages)),
    activePageId: project.activePageId,
  };
}

export function parseLayoutTemplate(raw: string): LayoutTemplatePayload | null {
  try {
    const parsed = JSON.parse(raw) as Partial<LayoutTemplatePayload>;
    if (
      parsed &&
      parsed.format === 'excelbi-layout-v1' &&
      Array.isArray(parsed.pages) &&
      parsed.pages.length > 0
    ) {
      return parsed as LayoutTemplatePayload;
    }
  } catch {
    // not a valid layout template
  }
  return null;
}

export async function copyLayoutTemplate(
  project: DashboardProject,
): Promise<{ pagesCount: number; widgetsCount: number; copiedToSystemClipboard: boolean }> {
  const payload = buildLayoutTemplate(project);
  const serialized = JSON.stringify(payload);

  // 1. Grava no localStorage da origem (compartilhado entre TODOS os arquivos abertos no Excel deste PC!)
  try {
    localStorage.setItem(LAYOUT_CLIPBOARD_KEY, serialized);
  } catch {
    // ignore quota errors
  }

  // 2. Também copia para o Ctrl+C do Windows (permite colar até em outro PC via Teams/WhatsApp!)
  let copiedToSystemClipboard = false;
  try {
    if (navigator.clipboard && typeof navigator.clipboard.writeText === 'function') {
      await navigator.clipboard.writeText(serialized);
      copiedToSystemClipboard = true;
    }
  } catch {
    copiedToSystemClipboard = false;
  }

  const widgetsCount = payload.pages.reduce((sum, p) => sum + p.widgets.length, 0);
  return {
    pagesCount: payload.pages.length,
    widgetsCount,
    copiedToSystemClipboard,
  };
}

export function hasSavedLayoutInClipboard(): boolean {
  try {
    return Boolean(localStorage.getItem(LAYOUT_CLIPBOARD_KEY));
  } catch {
    return false;
  }
}

export async function readLayoutTemplate(): Promise<LayoutTemplatePayload | null> {
  // 1. Tenta primeiro o Ctrl+C do sistema (caso o usuário tenha copiado de outro PC)
  try {
    if (navigator.clipboard && typeof navigator.clipboard.readText === 'function') {
      const sysText = await navigator.clipboard.readText();
      const fromSys = parseLayoutTemplate(sysText);
      if (fromSys) return fromSys;
    }
  } catch {
    // WebView2 do Excel muitas vezes bloqueia readText() — usa fallback localStorage perfeitamente!
  }

  // 2. Lê do clipboard interno compartilhado entre todos os arquivos Excel abertos
  try {
    const raw = localStorage.getItem(LAYOUT_CLIPBOARD_KEY);
    if (raw) return parseLayoutTemplate(raw);
  } catch {
    // ignore
  }

  return null;
}

function resolveSheetName(
  requestedName: string | undefined,
  destSheets: WorkbookSheet[],
): WorkbookSheet | undefined {
  const integrated = destSheets.filter((s) => s.integrated);
  const pool = integrated.length > 0 ? integrated : destSheets;
  if (pool.length === 0) return undefined;

  if (requestedName) {
    const exact = pool.find((s) => s.name === requestedName);
    if (exact) return exact;
    const ci = pool.find((s) => s.name.toLowerCase() === requestedName.toLowerCase());
    if (ci) return ci;
  }
  return pool[0];
}

function resolveColumnName(
  requestedCol: string | undefined,
  sheet: WorkbookSheet | undefined,
): string | undefined {
  if (!requestedCol) return undefined;
  if (!sheet) return requestedCol;
  const exact = sheet.columns.find((c) => c.name === requestedCol);
  if (exact) return exact.name;
  const ci = sheet.columns.find((c) => c.name.toLowerCase() === requestedCol.toLowerCase());
  if (ci) return ci.name;
  return requestedCol;
}

function remapWidgetToSheets(
  widget: DashboardWidget,
  destSheets: WorkbookSheet[],
): DashboardWidget {
  const targetSheet = resolveSheetName(widget.sheetName, destSheets);
  const kpiRefSheet = widget.kpiTargetSheet
    ? resolveSheetName(widget.kpiTargetSheet, destSheets)
    : targetSheet;
  const analyticsRefSheet = widget.analytics.targetSheet
    ? resolveSheetName(widget.analytics.targetSheet, destSheets)
    : targetSheet;

  // Remapeia também referências Aba[Coluna] dentro de fórmulas Excel se o nome da aba mudou de capitalização ou destino só tem 1 aba
  let remappedFormula = widget.excelFormula;
  if (remappedFormula && widget.sheetName && targetSheet && widget.sheetName !== targetSheet.name) {
    const escaped = widget.sheetName.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    remappedFormula = remappedFormula.replace(
      new RegExp(`\\b${escaped}(?=\\[|!)`, 'gi'),
      targetSheet.name,
    );
  }

  return {
    ...widget,
    sheetName: targetSheet?.name ?? widget.sheetName,
    categoryField: resolveColumnName(widget.categoryField, targetSheet),
    valueField: resolveColumnName(widget.valueField, targetSheet),
    secondaryValueField: resolveColumnName(widget.secondaryValueField, targetSheet),
    seriesField: resolveColumnName(widget.seriesField, targetSheet),
    sortByField: resolveColumnName(widget.sortByField, targetSheet),
    matrixRowField: resolveColumnName(widget.matrixRowField, targetSheet),
    matrixRowFields: widget.matrixRowFields
      ? widget.matrixRowFields.map((c) => resolveColumnName(c, targetSheet) ?? c)
      : undefined,
    matrixSubRowField: resolveColumnName(widget.matrixSubRowField, targetSheet),
    matrixColField: resolveColumnName(widget.matrixColField, targetSheet),
    matrixValues: widget.matrixValues
      ? widget.matrixValues.map((mv) => ({
          ...mv,
          field: resolveColumnName(mv.field, targetSheet) ?? mv.field,
        }))
      : undefined,
    slicerField: resolveColumnName(widget.slicerField, targetSheet),
    kpiSparklineField: resolveColumnName(widget.kpiSparklineField, targetSheet),
    tableDataBarColumn: resolveColumnName(widget.tableDataBarColumn, targetSheet),
    tableSortColumn: resolveColumnName(widget.tableSortColumn, targetSheet),
    tableColumns: widget.tableColumns
      ? widget.tableColumns.map((c) => resolveColumnName(c, targetSheet) ?? c)
      : undefined,
    excelFormula: remappedFormula,
    kpiTargetSheet: kpiRefSheet?.name ?? widget.kpiTargetSheet,
    kpiTargetField: resolveColumnName(widget.kpiTargetField, kpiRefSheet),
    analytics: {
      ...widget.analytics,
      targetSheet: analyticsRefSheet?.name ?? widget.analytics.targetSheet,
      targetField: resolveColumnName(widget.analytics.targetField, analyticsRefSheet),
    },
  };
}

/**
 * Cola um layout copiado no arquivo Excel atual, mantendo as abas reais e a segurança deste arquivo!
 */
export function applyLayoutTemplateToProject(
  currentProject: DashboardProject,
  template: LayoutTemplatePayload,
): DashboardProject {
  const remappedPages: DashboardPage[] = template.pages.map((page) => ({
    ...page,
    widgets: page.widgets.map((w) => remapWidgetToSheets(w, currentProject.sheets)),
  }));

  const activeExists = remappedPages.some((p) => p.id === template.activePageId);

  return {
    ...currentProject,
    updatedAt: new Date().toISOString(),
    themeId: template.themeId || currentProject.themeId,
    customBackground: template.customBackground,
    navigation: template.navigation || currentProject.navigation,
    pages: remappedPages,
    activePageId: activeExists ? template.activePageId : remappedPages[0].id,
  };
}

// === CTRL+C / CTRL+V DE VISUAIS E LAYOUT DE PÁGINA (ENTRE PÁGINAS E ENTRE ARQUIVOS!) ===

const WIDGET_CLIPBOARD_KEY = 'excelbi-widgets-clipboard-v1';

export interface WidgetClipboardPayload {
  kind: 'excelbi-widgets-v1';
  sourcePageId: string;
  scope: 'widget' | 'page';
  copiedAt: string;
  widgets: DashboardWidget[];
}

let inMemoryWidgetClipboard: WidgetClipboardPayload | null = null;

export function copyWidgetsToClipboard(
  widgets: DashboardWidget[],
  sourcePageId: string,
  scope: 'widget' | 'page',
): WidgetClipboardPayload {
  const payload: WidgetClipboardPayload = {
    kind: 'excelbi-widgets-v1',
    sourcePageId,
    scope,
    copiedAt: new Date().toISOString(),
    widgets: JSON.parse(JSON.stringify(widgets)),
  };
  inMemoryWidgetClipboard = payload;
  try {
    localStorage.setItem(WIDGET_CLIPBOARD_KEY, JSON.stringify(payload));
  } catch {
    // ignore storage quota errors
  }
  return payload;
}

export function readWidgetsFromClipboard(): WidgetClipboardPayload | null {
  try {
    const raw = localStorage.getItem(WIDGET_CLIPBOARD_KEY);
    if (raw) {
      const parsed = JSON.parse(raw) as Partial<WidgetClipboardPayload>;
      if (parsed && parsed.kind === 'excelbi-widgets-v1' && Array.isArray(parsed.widgets) && parsed.widgets.length > 0) {
        return parsed as WidgetClipboardPayload;
      }
    }
  } catch {
    // fallback to memory
  }
  return inMemoryWidgetClipboard;
}

export function preparePastedWidgets(
  payload: WidgetClipboardPayload,
  targetPageId: string,
  existingWidgets: DashboardWidget[],
  destSheets: WorkbookSheet[],
  samePagePasteCount = 1,
): DashboardWidget[] {
  const isSamePage = payload.sourcePageId === targetPageId;
  const offset = isSamePage ? 24 * Math.max(1, samePagePasteCount) : 0;
  const maxZ = existingWidgets.reduce((m, w) => Math.max(m, w.zIndex || 1), 1);

  return payload.widgets.map((rawWidget, idx) => {
    const cloned = JSON.parse(JSON.stringify(rawWidget)) as DashboardWidget;
    const remapped = remapWidgetToSheets(cloned, destSheets);
    return {
      ...remapped,
      id: `w-${Date.now()}-${idx}-${Math.random().toString(36).slice(2, 6)}`,
      x: Math.max(0, remapped.x + offset),
      y: Math.max(0, remapped.y + offset),
      zIndex: maxZ + 1 + idx,
    };
  });
}
