import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { Minimize2 } from 'lucide-react';
import {
  ActiveFilter,
  CrossFilter,
  CrossFilterClick,
  DashboardPage,
  DashboardProject,
  DashboardWidget,
  DEFAULT_ANALYTICS,
  DEFAULT_WIDGET_STYLE,
  SecurityConfig,
  WidgetType,
  WorkbookSheet,
} from './types/dashboard';
import { createInitialProject, createStarterProject } from './data/sampleWorkbook';
import { toggleCrossFilter } from './engine/dataProcessor';
import { getThemeById } from './engine/themes';
import {
  clearLocalWorkbookCache,
  computeWorkbookFileKey,
  initOfficeReady,
  isLikelyOfficeEnvironment,
  LoadedWorkbookState,
  loadProjectFromExcelWorkbook,
  openFullscreenDialog,
  readAllExcelSheets,
  saveLocalWorkbookCache,
  saveProjectToExcelWorkbook,
  sendMessageToExcelParent,
  subscribeDialogParentMessages,
  subscribeExcelDataChanges,
  toggleBaseSheetsVisibilityInExcel,
} from './services/excelBridge';
import {
  decryptJsonPayload,
  EncryptedEnvelope,
  encryptJsonPayload,
} from './services/cryptoService';
import {
  applyLayoutTemplateToProject,
  copyLayoutTemplate,
  copyWidgetsToClipboard,
  hasSavedLayoutInClipboard,
  preparePastedWidgets,
  readLayoutTemplate,
  readWidgetsFromClipboard,
} from './services/layoutClipboard';
import { TopToolbar } from './components/TopToolbar';
import { FormulaBar } from './components/FormulaBar';
import { NavigationMenu } from './components/NavigationMenu';
import { DashboardCanvas } from './components/DashboardCanvas';
import { PropertiesPanel } from './components/PropertiesPanel';
import { DataSourcesModal } from './components/DataSourcesModal';
import { SecurityModal } from './components/SecurityModal';
import { ExportModal } from './components/ExportModal';
import { LockScreen } from './components/LockScreen';

function getProjectLayoutSignature(p: DashboardProject): string {
  return JSON.stringify({
    name: p.name,
    themeId: p.themeId,
    customBackground: p.customBackground,
    navigation: p.navigation,
    security: p.security,
    activePageId: p.activePageId,
    pages: p.pages,
    sheetsMeta: p.sheets.map((s) => ({ name: s.name, integrated: s.integrated })),
  });
}

function mergeLiveSheetsPreservingSelection(
  prevSheets: WorkbookSheet[],
  liveSheets: WorkbookSheet[],
): WorkbookSheet[] {
  return liveSheets.map((ls) => {
    const existing = prevSheets.find((p) => p.name === ls.name);
    return existing ? { ...ls, integrated: existing.integrated } : ls;
  });
}

export default function App() {
  // No Excel (Taskpane ou Dialog), começa SEM bases falsas — aguarda exclusivamente as abas reais do arquivo aberto!
  const [project, setProject] = useState<DashboardProject>(() =>
    createStarterProject(undefined, {
      allowSampleFallback: !isLikelyOfficeEnvironment(),
      themeId: 'saint-gobain-dark',
    }),
  );
  const [excelConnected, setExcelConnected] = useState(false);
  const [dialogBridgeMode, setDialogBridgeMode] = useState(false);
  const [syncingExcel, setSyncingExcel] = useState<boolean>(() => isLikelyOfficeEnvironment());
  const [workbookReady, setWorkbookReady] = useState(false);
  const [saveStatus, setSaveStatus] = useState<'idle' | 'saving' | 'saved' | 'error'>('idle');
  const [refreshingData, setRefreshingData] = useState(false);
  const [hasCopiedLayout, setHasCopiedLayout] = useState<boolean>(() =>
    hasSavedLayoutInClipboard(),
  );
  const [toastMsg, setToastMsg] = useState<{ text: string; kind: 'ok' | 'warn' } | null>(null);
  const [editMode, setEditMode] = useState(true);
  const [zenFullscreen, setZenFullscreen] = useState(false);
  const [selectedWidgetId, setSelectedWidgetId] = useState<string | null>(null);
  const samePagePasteCountRef = useRef<number>(0);
  const formulaInputRef = useRef<HTMLTextAreaElement | null>(null);
  const [activeFilters, setActiveFilters] = useState<ActiveFilter[]>([]);
  const [crossFilters, setCrossFilters] = useState<CrossFilter[]>([]);

  const handleCrossFilter = useCallback(
    (click: CrossFilterClick | null, additive = false) => {
      if (!click) {
        setCrossFilters([]);
        return;
      }
      setCrossFilters((prev) => toggleCrossFilter(prev, click, additive));
    },
    [],
  );

  const handleRemoveCrossFilter = useCallback((sourceWidgetId: string, field?: string) => {
    setCrossFilters((prev) =>
      prev.filter(
        (cf) =>
          !(cf.sourceWidgetId === sourceWidgetId && (!field || cf.field === field)),
      ),
    );
  }, []);
  const syncResolverRef = useRef<((sheets: WorkbookSheet[]) => void) | null>(null);
  const lastSavedSigRef = useRef<string>('');
  const lastRefreshAtRef = useRef<number>(0);
  const workbookFileKeyRef = useRef<string>('');
  const projectRef = useRef<DashboardProject>(project);
  projectRef.current = project;

  const initialView = useMemo(() => {
    const params = new URLSearchParams(window.location.search);
    return params.get('view') || 'studio';
  }, []);

  const [showDataSources, setShowDataSources] = useState(initialView === 'datasources');
  const [showExport, setShowExport] = useState(initialView === 'export');
  const [showSecurity, setShowSecurity] = useState(initialView === 'security');

  // Senha 1 por arquivo (somente bloqueia se ESTE arquivo específico tiver proteção ativa)
  const [locked, setLocked] = useState<boolean>(false);
  const [sessionPassword, setSessionPassword] = useState<string>('');
  const [pendingEncrypted, setPendingEncrypted] = useState<{
    envelope: EncryptedEnvelope;
    security: SecurityConfig;
    liveSheets: WorkbookSheet[];
  } | null>(null);

  // Aplica dados reais vindos do arquivo Excel aberto (seja direto no Taskpane ou via Dialog Bridge)
  const applyExcelWorkbookPayload = useCallback(
    (liveSheets: WorkbookSheet[], savedState: LoadedWorkbookState, incomingFileKey?: string) => {
      setSyncingExcel(false);
      const effectiveKey =
        incomingFileKey || savedState.fileKey || computeWorkbookFileKey(liveSheets);
      workbookFileKeyRef.current = effectiveKey;

      if (savedState.found && savedState.encrypted && savedState.envelope) {
        const sec: SecurityConfig = savedState.security ?? {
          enabled: true,
          applyToWithBases: true,
          applyToDashOnly: true,
          lockTitle: 'Dashboard Protegido',
          lockSubtitle: 'Digite a senha deste arquivo para desbloquear.',
          hideBaseSheetsInExcel: true,
        };
        setPendingEncrypted({
          envelope: savedState.envelope,
          security: sec,
          liveSheets,
        });
        setProject((prev) => ({ ...prev, sheets: [], security: sec }));
        setLocked(true);
        return;
      }

      if (savedState.found && savedState.project) {
        const savedProj = savedState.project;
        const mergedSheets = mergeLiveSheetsPreservingSelection(
          savedProj.sheets ?? [],
          liveSheets,
        );
        const restored: DashboardProject = {
          ...savedProj,
          sheets: mergedSheets,
        };
        lastSavedSigRef.current = getProjectLayoutSignature(restored);
        setProject(restored);
        setWorkbookReady(true);
        setSaveStatus('saved');
        setLocked(Boolean(savedProj.security?.enabled && savedProj.security.passwordVerifier));
        return;
      }

      // Arquivo Excel novo: abre layout padrão limpo (Saint-Gobain Dark), SEM senha e SOMENTE com as abas reais deste arquivo!
      const fresh = createStarterProject(liveSheets, {
        allowSampleFallback: false,
        themeId: 'saint-gobain-dark',
      });
      lastSavedSigRef.current = getProjectLayoutSignature(fresh);
      setProject(fresh);
      setWorkbookReady(true);
      setLocked(false);
    },
    [],
  );

  // Monitora saída da Fullscreen API do navegador (sincroniza com zenFullscreen)
  useEffect(() => {
    const onFsChange = () => {
      if (!document.fullscreenElement) {
        setZenFullscreen(false);
      }
    };
    document.addEventListener('fullscreenchange', onFsChange);
    return () => document.removeEventListener('fullscreenchange', onFsChange);
  }, []);

  // Botão Tela Inteira: funciona TANTO no Excel Desktop (Taskpane/Dialog) quanto no Navegador!
  const handleToggleFullscreen = useCallback(async () => {
    // Se estamos no Taskpane lateral estreito do Excel, expande para janela 100×100 com ponte de dados
    if (excelConnected && !dialogBridgeMode && window.innerWidth < 720) {
      openFullscreenDialog();
      return;
    }

    if (!zenFullscreen) {
      setZenFullscreen(true);
      setSelectedWidgetId(null);
      try {
        if (!document.fullscreenElement && document.documentElement.requestFullscreen) {
          await document.documentElement.requestFullscreen();
        }
      } catch {
        // Dentro do WebView2 do Excel, requestFullscreen pode ser restrito — zenFullscreen já expande 100% da janela!
      }
    } else {
      setZenFullscreen(false);
      try {
        if (document.fullscreenElement && document.exitFullscreen) {
          await document.exitFullscreen();
        }
      } catch {
        // ignore
      }
    }
  }, [excelConnected, dialogBridgeMode, zenFullscreen]);

  // Inicializa Office.js — sincroniza automaticamente as abas do Excel aberto (Taskpane OU Dialog)
  useEffect(() => {
    let mounted = true;

    initOfficeReady().then(async ({ isExcelDirect, isDialogBridge }) => {
      if (!mounted) return;

      if (isDialogBridge) {
        setExcelConnected(true);
        setDialogBridgeMode(true);
        setSyncingExcel(true);

        subscribeDialogParentMessages((msg) => {
          if (!mounted) return;
          if (msg.type === 'EXCEL_SYNC_DATA') {
            applyExcelWorkbookPayload(msg.sheets, msg.savedState, msg.fileKey);
          } else if (msg.type === 'EXCEL_SHEETS_ONLY') {
            setSyncingExcel(false);
            setRefreshingData(false);
            setProject((prev) => ({
              ...prev,
              sheets: mergeLiveSheetsPreservingSelection(prev.sheets, msg.sheets),
            }));
            if (syncResolverRef.current) {
              syncResolverRef.current(msg.sheets);
              syncResolverRef.current = null;
            }
          } else if (msg.type === 'SAVE_RESULT') {
            setSaveStatus(msg.ok ? 'saved' : 'error');
          } else if (msg.type === 'EXCEL_ERROR') {
            setSyncingExcel(false);
            setRefreshingData(false);
          }
        });

        // Avisa o Excel pai que o Dialog está pronto para receber todas as abas reais do arquivo aberto
        sendMessageToExcelParent({ type: 'DIALOG_READY' });
        // Retry curto caso o pai ainda esteja anexando handlers
        setTimeout(() => {
          if (mounted) sendMessageToExcelParent({ type: 'DIALOG_READY' });
        }, 500);
        return;
      }

      if (isExcelDirect) {
        setExcelConnected(true);
        setSyncingExcel(true);
        try {
          const liveSheets = await readAllExcelSheets().catch(() => [] as WorkbookSheet[]);
          const fileKey = computeWorkbookFileKey(liveSheets);
          const savedState = await loadProjectFromExcelWorkbook(fileKey).catch(
            (): LoadedWorkbookState => ({ found: false, fileKey }),
          );
          if (!mounted) return;
          applyExcelWorkbookPayload(liveSheets, savedState, fileKey);
        } catch {
          if (mounted) setSyncingExcel(false);
        }
        return;
      }

      // Fora do Excel (modo navegador standalone): libera dados de exemplo para testar rapidamente
      setSyncingExcel(false);
      setProject((prev) =>
        prev.sheets.length === 0
          ? createStarterProject(undefined, {
              allowSampleFallback: true,
              themeId: prev.themeId,
            })
          : prev,
      );
    });

    return () => {
      mounted = false;
    };
  }, [applyExcelWorkbookPayload]);

  // Sincronização manual sob demanda (funciona tanto no Taskpane quanto no Dialog Bridge)
  const handleSyncExcelSheets = useCallback(async (): Promise<WorkbookSheet[]> => {
    setRefreshingData(true);
    try {
      let liveSheets: WorkbookSheet[];
      if (dialogBridgeMode) {
        liveSheets = await new Promise<WorkbookSheet[]>((resolve, reject) => {
          const timer = setTimeout(() => {
            syncResolverRef.current = null;
            reject(new Error('Tempo limite ao sincronizar com o Excel.'));
          }, 8000);
          syncResolverRef.current = (sheets) => {
            clearTimeout(timer);
            resolve(sheets);
          };
          sendMessageToExcelParent({ type: 'REQUEST_SYNC' });
        });
      } else {
        liveSheets = await readAllExcelSheets();
      }
      lastRefreshAtRef.current = Date.now();
      setProject((prev) => ({
        ...prev,
        sheets: mergeLiveSheetsPreservingSelection(prev.sheets, liveSheets),
      }));
      return liveSheets;
    } finally {
      setRefreshingData(false);
    }
  }, [dialogBridgeMode]);

  // 1) AUTO-SAVE direto no arquivo Excel aberto (Office settings + workbook.settings + cache por arquivo)!
  const persistProjectNow = useCallback(
    async (projToSave: DashboardProject, applyHiddenSheets = false) => {
      if (!excelConnected || locked || !workbookReady) return;
      const sig = getProjectLayoutSignature(projToSave);
      if (sig === lastSavedSigRef.current && !applyHiddenSheets) return;

      setSaveStatus('saving');
      try {
        const lightProject: DashboardProject = {
          ...projToSave,
          sheets: projToSave.sheets.map((s) => ({ ...s, rows: [] })),
        };
        const fileKey =
          workbookFileKeyRef.current || computeWorkbookFileKey(projToSave.sheets);
        const encrypted =
          projToSave.security.enabled && sessionPassword
            ? await encryptJsonPayload(lightProject, sessionPassword)
            : undefined;
        await saveProjectToExcelWorkbook(lightProject, encrypted, {
          applyHiddenSheets,
          fileKey,
        });
        lastSavedSigRef.current = sig;
        if (!dialogBridgeMode) {
          setSaveStatus('saved');
        }
      } catch {
        setSaveStatus('error');
      }
    },
    [excelConnected, locked, workbookReady, sessionPassword, dialogBridgeMode],
  );

  // Debounce rápido (300ms) para salvar automaticamente qualquer alteração no Dashboard
  useEffect(() => {
    if (!excelConnected || locked || !workbookReady) return;
    const sig = getProjectLayoutSignature(project);
    if (sig === lastSavedSigRef.current) return;

    const timer = setTimeout(() => {
      persistProjectNow(project, false);
    }, 300);

    return () => clearTimeout(timer);
  }, [project, excelConnected, locked, workbookReady, persistProjectNow]);

  // Salva sincronamente no cache do arquivo + envia mensagem ao Excel ao fechar janela/sair do foco!
  useEffect(() => {
    if (!excelConnected || locked || !workbookReady) return;

    const flushSaveSync = () => {
      const current = projectRef.current;
      const sig = getProjectLayoutSignature(current);
      if (sig === lastSavedSigRef.current) return;

      const lightProject: DashboardProject = {
        ...current,
        sheets: current.sheets.map((s) => ({ ...s, rows: [] })),
      };
      const fileKey = workbookFileKeyRef.current || computeWorkbookFileKey(current.sheets);

      // Se não estiver criptografado, grava sincronamente em 0ms antes da janela fechar
      if (!current.security.enabled) {
        saveLocalWorkbookCache(
          fileKey,
          JSON.stringify({ encrypted: false, project: lightProject }),
        );
        if (dialogBridgeMode) {
          sendMessageToExcelParent({
            type: 'SAVE_WORKBOOK',
            project: lightProject,
            applyHiddenSheets: false,
            fileKey,
          });
          lastSavedSigRef.current = sig;
          return;
        }
      }
      persistProjectNow(current, false);
    };

    const onVisibilityChange = () => {
      if (document.visibilityState === 'hidden') {
        flushSaveSync();
      }
    };

    window.addEventListener('beforeunload', flushSaveSync);
    window.addEventListener('pagehide', flushSaveSync);
    document.addEventListener('visibilitychange', onVisibilityChange);
    return () => {
      window.removeEventListener('beforeunload', flushSaveSync);
      window.removeEventListener('pagehide', flushSaveSync);
      document.removeEventListener('visibilitychange', onVisibilityChange);
    };
  }, [excelConnected, dialogBridgeMode, locked, workbookReady, persistProjectNow]);

  // 2) ATUALIZAÇÃO AUTOMÁTICA DOS DADOS em tempo real quando qualquer célula/aba mudar no Excel
  useEffect(() => {
    if (!excelConnected || locked) return;

    let stopWatcher: (() => void) | null = null;
    if (!dialogBridgeMode) {
      subscribeExcelDataChanges(() => {
        handleSyncExcelSheets().catch(() => {});
      })
        .then((unsub) => {
          stopWatcher = unsub;
        })
        .catch(() => {});
    }

    // Ao clicar de volta no Dashboard depois de editar a planilha no Excel, atualiza os dados automaticamente!
    const refreshOnReturn = () => {
      if (document.visibilityState === 'hidden') return;
      if (Date.now() - lastRefreshAtRef.current < 1500) return;
      handleSyncExcelSheets().catch(() => {});
    };

    window.addEventListener('focus', refreshOnReturn);
    document.addEventListener('visibilitychange', refreshOnReturn);

    return () => {
      stopWatcher?.();
      window.removeEventListener('focus', refreshOnReturn);
      document.removeEventListener('visibilitychange', refreshOnReturn);
    };
  }, [excelConnected, dialogBridgeMode, locked, handleSyncExcelSheets]);

  const theme = useMemo(() => getThemeById(project.themeId), [project.themeId]);
  const activePage = useMemo(
    () => project.pages.find((p) => p.id === project.activePageId) ?? project.pages[0],
    [project.pages, project.activePageId],
  );
  const background = activePage.backgroundOverride ?? project.customBackground ?? theme.background;

  const selectedWidget = useMemo(
    () => activePage.widgets.find((w) => w.id === selectedWidgetId) ?? null,
    [activePage.widgets, selectedWidgetId],
  );

  const integratedSheets = useMemo(
    () => project.sheets.filter((s) => s.integrated),
    [project.sheets],
  );

  const updateProject = useCallback((patch: Partial<DashboardProject>) => {
    setProject((prev) => ({
      ...prev,
      ...patch,
      updatedAt: new Date().toISOString(),
    }));
  }, []);

  const updateActivePageWidgets = useCallback(
    (updater: (widgets: DashboardWidget[]) => DashboardWidget[]) => {
      setProject((prev) => ({
        ...prev,
        updatedAt: new Date().toISOString(),
        pages: prev.pages.map((p) =>
          p.id === prev.activePageId ? { ...p, widgets: updater(p.widgets) } : p,
        ),
      }));
    },
    [],
  );

  const handleUpdateWidget = useCallback(
    (id: string, patch: Partial<DashboardWidget>) => {
      updateActivePageWidgets((widgets) =>
        widgets.map((w) => (w.id === id ? { ...w, ...patch } : w)),
      );
    },
    [updateActivePageWidgets],
  );

  const handleDeleteWidget = useCallback(
    (id: string) => {
      updateActivePageWidgets((widgets) => widgets.filter((w) => w.id !== id));
      setSelectedWidgetId((curr) => (curr === id ? null : curr));
      setActiveFilters((prev) => prev.filter((f) => f.widgetId !== id));
    },
    [updateActivePageWidgets],
  );

  const handleDuplicateWidget = useCallback(
    (id: string) => {
      const target = activePage.widgets.find((w) => w.id === id);
      if (!target) return;
      const copy: DashboardWidget = {
        ...JSON.parse(JSON.stringify(target)),
        id: `w-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
        x: target.x + 24,
        y: target.y + 24,
        title: `${target.title} (Cópia)`,
      };
      updateActivePageWidgets((widgets) => [...widgets, copy]);
      setSelectedWidgetId(copy.id);
    },
    [activePage.widgets, updateActivePageWidgets],
  );

  const handleBringToFront = useCallback(
    (id: string) => {
      const maxZ = activePage.widgets.reduce((m, w) => Math.max(m, w.zIndex || 1), 1);
      handleUpdateWidget(id, { zIndex: maxZ + 1 });
    },
    [activePage.widgets, handleUpdateWidget],
  );

  const handleAddWidget = useCallback(
    (type: WidgetType, preset?: 'dateRange' | 'search') => {
      const defaultSheet = integratedSheets[0] ?? project.sheets[0];
      const strCol =
        defaultSheet?.columns.find((c) => c.type === 'string')?.name ??
        defaultSheet?.columns[0]?.name;
      const dateCol =
        defaultSheet?.columns.find((c) => c.type === 'date')?.name ??
        defaultSheet?.columns.find((c) => /data|date|dt/i.test(c.name))?.name ??
        strCol;
      const numCols = defaultSheet?.columns.filter((c) => c.type === 'number') ?? [];
      const valCol = numCols[0]?.name ?? defaultSheet?.columns[1]?.name ?? strCol;
      const secCol = numCols[1]?.name;

      const sizeByType: Record<WidgetType, { w: number; h: number; title: string }> = {
        kpi: { w: 292, h: 136, title: valCol || 'Novo Card KPI' },
        bar: {
          w: 560,
          h: 320,
          title: valCol && strCol ? `${valCol} por ${strCol}` : 'Gráfico de Colunas',
        },
        horizontalBar: { w: 560, h: 320, title: 'Ranking Horizontal' },
        line: { w: 620, h: 320, title: 'Tendência em Linha' },
        area: { w: 620, h: 320, title: 'Evolução em Área' },
        combo: { w: 620, h: 320, title: 'Gráfico Combinado' },
        pie: { w: 400, h: 320, title: 'Distribuição Pizza' },
        donut: { w: 400, h: 320, title: 'Participação Rosca' },
        scatter: { w: 620, h: 360, title: 'Dispersão + Regressão' },
        funnel: { w: 400, h: 320, title: 'Funil de Conversão' },
        gauge: { w: 340, h: 240, title: 'Velocímetro de Meta' },
        treemap: { w: 520, h: 320, title: 'Mapa de Árvore' },
        radar: { w: 420, h: 320, title: 'Radar Comparativo' },
        matrix: { w: 680, h: 320, title: 'Matriz Dinâmica (Pivot)' },
        table: { w: 760, h: 340, title: 'Tabela Interativa' },
        slicer:
          preset === 'dateRange'
            ? { w: 410, h: 96, title: 'Filtro de Período (Data)' }
            : preset === 'search'
              ? { w: 380, h: 108, title: strCol ? `Pesquisar ${strCol}` : 'Filtro de Pesquisa' }
              : { w: 440, h: 88, title: 'Filtro Interativo' },
        text: { w: 480, h: 72, title: 'Título Executivo' },
      };

      const spec = sizeByType[type];
      const offset = (activePage.widgets.length % 6) * 24;
      const newWidget: DashboardWidget = {
        id: `w-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
        type,
        title: spec.title,
        x: 24 + offset,
        y: 24 + offset,
        w: spec.w,
        h: spec.h,
        zIndex: activePage.widgets.length + 3,
        sheetName: defaultSheet?.name,
        categoryField: type === 'scatter' ? (numCols[0]?.name ?? strCol) : strCol,
        valueField: type === 'scatter' ? (numCols[1]?.name ?? valCol) : valCol,
        secondaryValueField: type === 'combo' ? secCol : undefined,
        aggregation: 'sum',
        secondaryAggregation: 'avg',
        secondaryNumberFormat: 'auto',
        secondaryYAxis: type === 'combo' ? true : undefined,
        numberFormat: 'auto',
        sortBy: type === 'bar' || type === 'horizontalBar' ? 'value-desc' : 'none',
        useExcelFormula: false,
        excelFormula:
          type === 'kpi' && defaultSheet && valCol
            ? `=SOMA(${/[^A-Za-zÀ-ÿ0-9_.]/.test(defaultSheet.name) ? `'${defaultSheet.name}'` : defaultSheet.name}[${valCol}])`
            : undefined,
        kpiTargetMode: 'none',
        kpiIcon: 'TrendingUp',
        matrixRowField: strCol,
        matrixRowFields: strCol ? [strCol] : undefined,
        matrixColField:
          defaultSheet?.columns.find((c) => c.type === 'string' && c.name !== strCol)?.name,
        matrixValues: valCol
          ? [{ field: valCol, aggregation: 'sum', numberFormat: 'auto' }]
          : undefined,
        matrixShowHeatmap: true,
        matrixShowTotals: true,
        tableColumns: defaultSheet?.columns.slice(0, 6).map((c) => c.name),
        tableShowTotals: true,
        tableDataBarColumn: valCol,
        slicerField: preset === 'dateRange' ? dateCol : strCol,
        slicerMode:
          preset === 'dateRange' ? 'dateRange' : preset === 'search' ? 'search' : 'buttons',
        slicerGlobal: true,
        textContent:
          type === 'text'
            ? `Relatório Executivo — ${valCol || 'Total'}: {=SOMA(${defaultSheet?.name || 'Base'}[${valCol || 'Valor'}])}`
            : undefined,
        textSize: 'xl',
        textAlign: 'left',
        analytics: {
          ...DEFAULT_ANALYTICS,
          regressionType: type === 'scatter' ? 'auto' : 'none',
        },
        style: {
          ...DEFAULT_WIDGET_STYLE,
          showDataLabels: ['pie', 'donut', 'bar', 'horizontalBar', 'funnel'].includes(type),
          dataLabelMode:
            type === 'pie' || type === 'donut' ? 'value-percent' : 'value',
          dataLabelPosition: 'outside',
          showDonutCenterTotal: type === 'donut',
        },
      };

      updateActivePageWidgets((widgets) => [...widgets, newWidget]);
      setSelectedWidgetId(newWidget.id);
    },
    [integratedSheets, project.sheets, activePage.widgets.length, updateActivePageWidgets],
  );

  const showToast = useCallback((text: string, kind: 'ok' | 'warn' = 'ok') => {
    setToastMsg({ text, kind });
  }, []);

  useEffect(() => {
    if (!toastMsg) return;
    const t = setTimeout(() => setToastMsg(null), 4200);
    return () => clearTimeout(t);
  }, [toastMsg]);

  const handleCopyLayout = useCallback(async () => {
    const res = await copyLayoutTemplate(project);
    setHasCopiedLayout(true);
    showToast(
      `Layout copiado (${res.pagesCount} pág., ${res.widgetsCount} visuais)! Abra o outro arquivo Excel e clique em Colar Layout.`,
      'ok',
    );
  }, [project, showToast]);

  const handlePasteLayout = useCallback(async () => {
    const template = await readLayoutTemplate();
    if (!template) {
      showToast(
        'Nenhum layout copiado encontrado. Clique em "Copiar Layout" no outro arquivo primeiro.',
        'warn',
      );
      return;
    }
    setProject((prev) => applyLayoutTemplateToProject(prev, template));
    setSelectedWidgetId(null);
    setActiveFilters([]);
    setCrossFilters([]);
    const totalWidgets = template.pages.reduce((s, p) => s + p.widgets.length, 0);
    showToast(
      `Layout colado (${template.pages.length} pág., ${totalWidgets} visuais) e conectado às abas deste arquivo!`,
      'ok',
    );
  }, [showToast]);

  const handleResetToStarter = useCallback(() => {
    if (workbookFileKeyRef.current) {
      clearLocalWorkbookCache(workbookFileKeyRef.current);
    }
    setProject((prev) =>
      createStarterProject(prev.sheets, {
        allowSampleFallback: false,
        themeId: prev.themeId,
      }),
    );
    setSelectedWidgetId(null);
    setActiveFilters([]);
    setCrossFilters([]);
    setLocked(false);
    setSessionPassword('');
  }, []);

  const handleLoadDemoTemplate = useCallback(() => {
    setProject(createInitialProject());
    setSelectedWidgetId(null);
    setActiveFilters([]);
    setCrossFilters([]);
  }, []);

  // Page management
  const handleAddPage = () => {
    const id = `page-${Date.now()}`;
    const nextNum = project.pages.length + 1;
    setProject((prev) => ({
      ...prev,
      activePageId: id,
      pages: [
        ...prev.pages,
        {
          id,
          name: `Página ${nextNum}`,
          icon: 'BarChart3',
          widgets: [],
        },
      ],
    }));
    setSelectedWidgetId(null);
  };

  const handleRenamePage = (pageId: string, name: string) => {
    setProject((prev) => ({
      ...prev,
      pages: prev.pages.map((p) => (p.id === pageId ? { ...p, name } : p)),
    }));
  };

  const handleDeletePage = (pageId: string) => {
    setProject((prev) => {
      if (prev.pages.length <= 1) return prev;
      const remaining = prev.pages.filter((p) => p.id !== pageId);
      return {
        ...prev,
        pages: remaining,
        activePageId: prev.activePageId === pageId ? remaining[0].id : prev.activePageId,
      };
    });
    setSelectedWidgetId(null);
  };

  const handleDuplicatePage = (pageId: string) => {
    const source = project.pages.find((p) => p.id === pageId);
    if (!source) return;
    const newPageId = `page-${Date.now()}`;
    const clonedWidgets: DashboardWidget[] = source.widgets.map((w, idx) => ({
      ...(JSON.parse(JSON.stringify(w)) as DashboardWidget),
      id: `w-${Date.now()}-${idx}-${Math.random().toString(36).slice(2, 6)}`,
    }));
    const newPage: DashboardPage = {
      ...(JSON.parse(JSON.stringify(source)) as DashboardPage),
      id: newPageId,
      name: `${source.name} (Cópia)`,
      widgets: clonedWidgets,
    };
    setProject((prev) => {
      const idx = prev.pages.findIndex((p) => p.id === pageId);
      const nextPages = [...prev.pages];
      nextPages.splice(idx + 1, 0, newPage);
      return {
        ...prev,
        updatedAt: new Date().toISOString(),
        pages: nextPages,
        activePageId: newPageId,
      };
    });
    setSelectedWidgetId(null);
    showToast(`Página "${source.name}" duplicada (${clonedWidgets.length} visuais)!`, 'ok');
  };

  const handleChangeFilter = (widgetId: string, filter: ActiveFilter | null) => {
    setActiveFilters((prev) => {
      const without = prev.filter((f) => f.widgetId !== widgetId);
      return filter ? [...without, filter] : without;
    });
  };

  const handleUpdateSheets = (nextSheets: WorkbookSheet[]) => {
    updateProject({ sheets: nextSheets });
  };

  const handleSaveSecurity = async (nextSec: SecurityConfig, rawPassword?: string) => {
    const updatedProject: DashboardProject = {
      ...project,
      security: nextSec,
      updatedAt: new Date().toISOString(),
    };
    setProject(updatedProject);
    const activePwd = rawPassword || sessionPassword;
    if (rawPassword) {
      setSessionPassword(rawPassword);
    }
    if (excelConnected) {
      try {
        const lightProject: DashboardProject = {
          ...updatedProject,
          sheets: updatedProject.sheets.map((s) => ({ ...s, rows: [] })),
        };
        const encrypted =
          nextSec.enabled && activePwd
            ? await encryptJsonPayload(lightProject, activePwd)
            : undefined;
        await saveProjectToExcelWorkbook(lightProject, encrypted, {
          applyHiddenSheets: nextSec.enabled && nextSec.hideBaseSheetsInExcel,
        });
        lastSavedSigRef.current = getProjectLayoutSignature(updatedProject);
        setSaveStatus('saved');
      } catch {
        // ignore if workbook is read-only or single sheet
      }
    }
  };

  const handleUnlock = async (pwd: string) => {
    if (pendingEncrypted) {
      const decryptedProj = await decryptJsonPayload<DashboardProject>(
        pendingEncrypted.envelope,
        pwd,
      );
      const mergedSheets =
        pendingEncrypted.liveSheets.length > 0
          ? mergeLiveSheetsPreservingSelection(
              decryptedProj.sheets ?? [],
              pendingEncrypted.liveSheets,
            )
          : decryptedProj.sheets;

      const unlockedProj: DashboardProject = {
        ...decryptedProj,
        sheets: mergedSheets,
      };
      lastSavedSigRef.current = getProjectLayoutSignature(unlockedProj);
      setProject(unlockedProj);
      setPendingEncrypted(null);
      setWorkbookReady(true);
    }

    setSessionPassword(pwd);
    setLocked(false);
    if (excelConnected) {
      try {
        await toggleBaseSheetsVisibilityInExcel(
          integratedSheets.map((s) => s.name),
          false,
        );
      } catch {
        // ignore
      }
    }
  };

  // Keyboard shortcuts (Esc, Delete, Ctrl+C / Ctrl+V entre páginas e arquivos, Ctrl+D)
  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      const target = e.target as HTMLElement | null;
      const isInput =
        target &&
        (target.tagName === 'INPUT' ||
          target.tagName === 'TEXTAREA' ||
          target.tagName === 'SELECT' ||
          target.isContentEditable);
      if (isInput) return;

      const mod = e.ctrlKey || e.metaKey;
      const key = e.key.toLowerCase();

      if (e.key === 'Escape') {
        if (zenFullscreen) {
          setZenFullscreen(false);
          if (document.fullscreenElement) {
            document.exitFullscreen().catch(() => {});
          }
        } else {
          setSelectedWidgetId(null);
        }
        return;
      }

      if (!editMode || zenFullscreen) return;

      if ((e.key === 'Delete' || e.key === 'Backspace') && selectedWidgetId) {
        handleDeleteWidget(selectedWidgetId);
        return;
      }

      // Ctrl+C: copia visual selecionado (ou todos os visuais da página se nenhum estiver selecionado!)
      if (mod && key === 'c' && !e.altKey) {
        const hasTextSelection = Boolean(window.getSelection()?.toString().trim());
        if (hasTextSelection) return; // preserva cópia normal de texto selecionado pelo usuário

        if (selectedWidgetId) {
          const w = activePage.widgets.find((item) => item.id === selectedWidgetId);
          if (!w) return;
          e.preventDefault();
          copyWidgetsToClipboard([w], activePage.id, 'widget');
          samePagePasteCountRef.current = 0;
          showToast(
            `Visual "${w.title}" copiado! Pressione Ctrl+V nesta ou em outra página.`,
            'ok',
          );
        } else if (activePage.widgets.length > 0) {
          e.preventDefault();
          copyWidgetsToClipboard(activePage.widgets, activePage.id, 'page');
          samePagePasteCountRef.current = 0;
          showToast(
            `Layout da página "${activePage.name}" copiado (${activePage.widgets.length} visuais)! Vá a outra página e pressione Ctrl+V.`,
            'ok',
          );
        }
        return;
      }

      // Ctrl+V: cola visual (ou layout inteiro da página) na página atual mantendo posição exata ao mudar de página!
      if (mod && key === 'v' && !e.altKey) {
        const clip = readWidgetsFromClipboard();
        if (!clip || clip.widgets.length === 0) return;
        e.preventDefault();
        if (clip.sourcePageId === activePage.id) {
          samePagePasteCountRef.current += 1;
        } else {
          samePagePasteCountRef.current = 0;
        }
        const pasted = preparePastedWidgets(
          clip,
          activePage.id,
          activePage.widgets,
          project.sheets,
          samePagePasteCountRef.current,
        );
        updateActivePageWidgets((widgets) => [...widgets, ...pasted]);
        setSelectedWidgetId(pasted.length === 1 ? pasted[0].id : null);
        showToast(
          pasted.length === 1
            ? `Visual "${pasted[0].title}" colado em "${activePage.name}"!`
            : `${pasted.length} visuais colados em "${activePage.name}"!`,
          'ok',
        );
        return;
      }

      // Ctrl+D: duplica rapidamente o visual selecionado
      if (mod && key === 'd' && selectedWidgetId) {
        e.preventDefault();
        handleDuplicateWidget(selectedWidgetId);
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [
    editMode,
    zenFullscreen,
    selectedWidgetId,
    activePage,
    project.sheets,
    handleDeleteWidget,
    handleDuplicateWidget,
    updateActivePageWidgets,
    showToast,
  ]);

  if (locked) {
    return (
      <LockScreen
        security={pendingEncrypted?.security ?? project.security}
        projectName={project.name}
        onUnlock={handleUnlock}
      />
    );
  }

  const isTopbarNav = project.navigation.style === 'topbar';
  const activeFilterCount = activeFilters.length + crossFilters.length;
  const showEditingChrome = editMode && !zenFullscreen;

  return (
    <div className="relative flex h-full w-full flex-col overflow-hidden bg-slate-950">
      {/* Botão flutuante discreto para sair da Tela Cheia */}
      {zenFullscreen && (
        <button
          onClick={handleToggleFullscreen}
          className="fixed right-4 top-3 z-50 flex items-center gap-1.5 rounded-full border border-slate-600/80 bg-slate-900/90 px-3.5 py-1.5 text-xs font-semibold text-white shadow-2xl backdrop-blur-md transition hover:border-sky-400 hover:bg-slate-800"
          title="Sair da Tela Cheia (Esc)"
        >
          <Minimize2 className="h-3.5 w-3.5 text-sky-400" />
          <span>Sair Tela Cheia (Esc)</span>
        </button>
      )}

      {!zenFullscreen && (
        <TopToolbar
          projectName={project.name}
          excelConnected={excelConnected}
          integratedSheetsCount={integratedSheets.length}
          editMode={editMode}
          securityEnabled={project.security.enabled}
          activeFilterCount={activeFilterCount}
          isFullscreen={zenFullscreen}
          saveStatus={saveStatus}
          refreshingData={refreshingData}
          hasCopiedLayout={hasCopiedLayout}
          onRefreshData={() => {
            handleSyncExcelSheets().catch(() => {});
          }}
          onCopyLayout={handleCopyLayout}
          onPasteLayout={handlePasteLayout}
          onChangeProjectName={(name) => updateProject({ name })}
          onToggleEditMode={() => {
            setEditMode((v) => !v);
            setSelectedWidgetId(null);
          }}
          onToggleFullscreen={handleToggleFullscreen}
          onResetToStarter={handleResetToStarter}
          onAddWidget={handleAddWidget}
          onOpenDataSources={() => setShowDataSources(true)}
          onOpenSecurity={() => setShowSecurity(true)}
          onOpenExport={() => setShowExport(true)}
          onLockNow={() => setLocked(true)}
          onClearAllFilters={() => {
            setActiveFilters([]);
            setCrossFilters([]);
          }}
          onExpandFullscreen={
            excelConnected && !dialogBridgeMode
              ? () =>
                  openFullscreenDialog(async () => {
                    try {
                      const liveSheets = await readAllExcelSheets().catch(
                        () => [] as WorkbookSheet[],
                      );
                      const fileKey = computeWorkbookFileKey(liveSheets);
                      const savedState = await loadProjectFromExcelWorkbook(fileKey).catch(
                        (): LoadedWorkbookState => ({ found: false, fileKey }),
                      );
                      applyExcelWorkbookPayload(liveSheets, savedState, fileKey);
                    } catch {
                      // ignore
                    }
                  })
              : undefined
          }
        />
      )}

      {/* Barra de Fórmulas estilo Power BI / Excel (largura total no topo) */}
      {showEditingChrome && (
        <FormulaBar
          selectedWidget={selectedWidget}
          integratedSheets={integratedSheets}
          onUpdateWidget={handleUpdateWidget}
          inputRef={formulaInputRef}
        />
      )}

      {/* Main Studio Body */}
      <div className="flex min-h-0 flex-1 overflow-hidden">
        <div
          className={`flex min-h-0 flex-1 overflow-hidden ${
            isTopbarNav ? 'flex-col' : 'flex-row'
          }`}
        >
          <NavigationMenu
            pages={project.pages}
            activePageId={activePage.id}
            navigation={project.navigation}
            theme={theme}
            editMode={showEditingChrome}
            onSelectPage={(pageId) => {
              updateProject({ activePageId: pageId });
              setSelectedWidgetId(null);
            }}
            onAddPage={handleAddPage}
            onDuplicatePage={handleDuplicatePage}
            onRenamePage={handleRenamePage}
            onDeletePage={handleDeletePage}
          />

          <DashboardCanvas
            page={activePage}
            sheets={project.sheets}
            theme={theme}
            background={background}
            editMode={showEditingChrome}
            selectedWidgetId={selectedWidgetId}
            activeFilters={activeFilters}
            crossFilters={crossFilters}
            onSelectWidget={setSelectedWidgetId}
            onUpdateWidget={handleUpdateWidget}
            onDuplicateWidget={handleDuplicateWidget}
            onDeleteWidget={handleDeleteWidget}
            onBringToFront={handleBringToFront}
            onChangeFilter={handleChangeFilter}
            onCrossFilter={handleCrossFilter}
            onRemoveCrossFilter={handleRemoveCrossFilter}
            onQuickAddWidget={handleAddWidget}
            onOpenDataSources={() => setShowDataSources(true)}
            onLoadDemoTemplate={!excelConnected ? handleLoadDemoTemplate : undefined}
            onPasteLayout={handlePasteLayout}
            hasCopiedLayout={hasCopiedLayout}
            onSelectTheme={(themeId) =>
              updateProject({ themeId, customBackground: undefined })
            }
            syncingExcel={syncingExcel}
          />
        </div>

        {showEditingChrome && (
          <PropertiesPanel
            project={project}
            selectedWidget={selectedWidget}
            onUpdateWidget={handleUpdateWidget}
            onUpdateProject={updateProject}
            onFocusFormulaBar={() => formulaInputRef.current?.focus()}
          />
        )}
      </div>

      {/* Modals */}
      {showDataSources && (
        <DataSourcesModal
          sheets={project.sheets}
          excelConnected={excelConnected}
          onSyncExcel={excelConnected ? handleSyncExcelSheets : undefined}
          onUpdateSheets={handleUpdateSheets}
          onClose={() => setShowDataSources(false)}
        />
      )}

      {showSecurity && (
        <SecurityModal
          security={project.security}
          hasActiveSessionPassword={Boolean(sessionPassword)}
          onSaveSecurity={handleSaveSecurity}
          onLockNow={() => setLocked(true)}
          onClose={() => setShowSecurity(false)}
        />
      )}

      {showExport && (
        <ExportModal
          project={project}
          excelConnected={excelConnected}
          sessionPassword={sessionPassword}
          onRequestSecurityModal={() => setShowSecurity(true)}
          onClose={() => setShowExport(false)}
        />
      )}

      {/* Toast de feedback (Copiar / Colar Layout) */}
      {toastMsg && (
        <div
          className={`fixed bottom-5 left-1/2 z-[120] -translate-x-1/2 rounded-full border px-4 py-2 text-xs font-semibold shadow-2xl backdrop-blur-xl ${
            toastMsg.kind === 'ok'
              ? 'border-emerald-400/50 bg-slate-950/95 text-emerald-300'
              : 'border-amber-400/50 bg-slate-950/95 text-amber-300'
          }`}
        >
          {toastMsg.text}
        </div>
      )}
    </div>
  );
}
