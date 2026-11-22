import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  ActiveFilter,
  CrossFilter,
  DashboardProject,
  DashboardWidget,
  DEFAULT_ANALYTICS,
  DEFAULT_WIDGET_STYLE,
  SecurityConfig,
  WidgetType,
  WorkbookSheet,
} from './types/dashboard';
import { createInitialProject, createStarterProject } from './data/sampleWorkbook';
import { getThemeById } from './engine/themes';
import {
  initOfficeReady,
  LoadedWorkbookState,
  loadProjectFromExcelWorkbook,
  openFullscreenDialog,
  readAllExcelSheets,
  saveProjectToExcelWorkbook,
  toggleBaseSheetsVisibilityInExcel,
} from './services/excelBridge';
import {
  decryptJsonPayload,
  EncryptedEnvelope,
  encryptJsonPayload,
} from './services/cryptoService';
import { TopToolbar } from './components/TopToolbar';
import { FormulaBar } from './components/FormulaBar';
import { NavigationMenu } from './components/NavigationMenu';
import { DashboardCanvas } from './components/DashboardCanvas';
import { PropertiesPanel } from './components/PropertiesPanel';
import { DataSourcesModal } from './components/DataSourcesModal';
import { SecurityModal } from './components/SecurityModal';
import { ExportModal } from './components/ExportModal';
import { LockScreen } from './components/LockScreen';

export default function App() {
  // Sempre abre com o Layout Padrão limpo (sem puxar layout/senha de arquivos antigos!)
  const [project, setProject] = useState<DashboardProject>(() => createStarterProject());
  const [excelConnected, setExcelConnected] = useState(false);
  const [editMode, setEditMode] = useState(true);
  const [isFullscreen, setIsFullscreen] = useState(false);
  const [selectedWidgetId, setSelectedWidgetId] = useState<string | null>(null);
  const formulaInputRef = useRef<HTMLTextAreaElement | null>(null);
  const [activeFilters, setActiveFilters] = useState<ActiveFilter[]>([]);
  const [crossFilter, setCrossFilter] = useState<CrossFilter | null>(null);

  // Modals (podem ser abertos diretamente pela aba da Ribbon do Excel via query string ?view=...)
  const initialView = useMemo(() => {
    const params = new URLSearchParams(window.location.search);
    return params.get('view') || 'studio';
  }, []);

  const [showDataSources, setShowDataSources] = useState(initialView === 'datasources');
  const [showExport, setShowExport] = useState(initialView === 'export');
  const [showSecurity, setShowSecurity] = useState(initialView === 'security');

  // Senha 1 por arquivo (somente bloqueia se ESTE arquivo tiver proteção ativa)
  const [locked, setLocked] = useState<boolean>(false);
  const [sessionPassword, setSessionPassword] = useState<string>('');
  const [pendingEncrypted, setPendingEncrypted] = useState<{
    envelope: EncryptedEnvelope;
    security: SecurityConfig;
    liveSheets: WorkbookSheet[];
  } | null>(null);

  // Monitora estado real de Tela Inteira do navegador / WebView2
  useEffect(() => {
    const onFsChange = () => {
      setIsFullscreen(Boolean(document.fullscreenElement));
    };
    document.addEventListener('fullscreenchange', onFsChange);
    return () => document.removeEventListener('fullscreenchange', onFsChange);
  }, []);

  const handleToggleFullscreen = useCallback(async () => {
    try {
      if (!document.fullscreenElement) {
        await document.documentElement.requestFullscreen();
      } else {
        await document.exitFullscreen();
      }
    } catch {
      // Fallback caso o container restrinja Fullscreen API
      if (excelConnected) openFullscreenDialog();
    }
  }, [excelConnected]);

  // Inicializa Office.js e lê APENAS o estado salvo DESTE arquivo Excel (se houver)
  useEffect(() => {
    let mounted = true;
    initOfficeReady().then(async (isExcel) => {
      if (!mounted) return;
      setExcelConnected(isExcel);
      if (!isExcel) return;

      try {
        const [liveSheets, savedState] = await Promise.all([
          readAllExcelSheets().catch(() => [] as WorkbookSheet[]),
          loadProjectFromExcelWorkbook().catch((): LoadedWorkbookState => ({ found: false })),
        ]);
        if (!mounted) return;

        if (savedState.found && savedState.encrypted && savedState.envelope) {
          // Este arquivo específico foi salvo com senha AES-256!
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
          setProject((prev) => ({ ...prev, security: sec }));
          setLocked(true);
          return;
        }

        if (savedState.found && savedState.project) {
          // Este arquivo específico já possui um Dashboard salvo — restaura com os dados atuais da planilha
          const savedProj = savedState.project;
          const mergedSheets =
            liveSheets.length > 0
              ? liveSheets.map((ls) => {
                  const prevMeta = savedProj.sheets?.find((s) => s.name === ls.name);
                  return prevMeta ? { ...ls, integrated: prevMeta.integrated } : ls;
                })
              : savedProj.sheets;

          setProject({
            ...savedProj,
            sheets: mergedSheets,
          });
          if (savedProj.security?.enabled && savedProj.security.passwordVerifier) {
            setLocked(true);
          }
          return;
        }

        // Arquivo Excel novo (sem dashboard salvo): abre layout padrão limpo conectado às abas reais dele!
        if (liveSheets.some((s) => s.rows.length > 0)) {
          setProject(createStarterProject(liveSheets));
          setLocked(false);
        }
      } catch {
        // Mantém layout padrão limpo se a planilha ainda estiver vazia
      }
    });
    return () => {
      mounted = false;
    };
  }, []);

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
    (type: WidgetType, preset?: 'dateRange') => {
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
        bar: { w: 560, h: 320, title: valCol && strCol ? `${valCol} por ${strCol}` : 'Gráfico de Colunas' },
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
        numberFormat: 'auto',
        sortBy: type === 'bar' || type === 'horizontalBar' ? 'value-desc' : 'none',
        useExcelFormula: false,
        excelFormula:
          type === 'kpi' && defaultSheet && valCol
            ? `=SOMA(${defaultSheet.name}[${valCol}])`
            : undefined,
        kpiTargetMode: 'none',
        kpiIcon: 'TrendingUp',
        matrixRowField: strCol,
        matrixColField:
          defaultSheet?.columns.find((c) => c.type === 'string' && c.name !== strCol)?.name,
        matrixShowHeatmap: true,
        matrixShowTotals: true,
        tableColumns: defaultSheet?.columns.slice(0, 6).map((c) => c.name),
        tableShowTotals: true,
        tableDataBarColumn: valCol,
        slicerField: preset === 'dateRange' ? dateCol : strCol,
        slicerMode: preset === 'dateRange' ? 'dateRange' : 'buttons',
        slicerGlobal: true,
        textContent:
          type === 'text'
            ? `Relatório Executivo — ${valCol || 'Total'}: {=SOMA(${defaultSheet?.name || 'Vendas'}[${valCol || 'Receita'}])}`
            : undefined,
        textSize: 'xl',
        textAlign: 'left',
        analytics: {
          ...DEFAULT_ANALYTICS,
          regressionType: type === 'scatter' ? 'auto' : 'none',
        },
        style: { ...DEFAULT_WIDGET_STYLE },
      };

      updateActivePageWidgets((widgets) => [...widgets, newWidget]);
      setSelectedWidgetId(newWidget.id);
    },
    [integratedSheets, project.sheets, activePage.widgets.length, updateActivePageWidgets],
  );

  const handleResetToStarter = useCallback(() => {
    setProject((prev) => createStarterProject(prev.sheets));
    setSelectedWidgetId(null);
    setActiveFilters([]);
    setCrossFilter(null);
    setLocked(false);
    setSessionPassword('');
  }, []);

  const handleLoadDemoTemplate = useCallback(() => {
    setProject(createInitialProject());
    setSelectedWidgetId(null);
    setActiveFilters([]);
    setCrossFilter(null);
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
        const encrypted =
          nextSec.enabled && activePwd
            ? await encryptJsonPayload(updatedProject, activePwd)
            : undefined;
        await saveProjectToExcelWorkbook(updatedProject, encrypted);
        if (nextSec.enabled && nextSec.hideBaseSheetsInExcel) {
          await toggleBaseSheetsVisibilityInExcel(
            integratedSheets.map((s) => s.name),
            true,
          );
        }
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
          ? pendingEncrypted.liveSheets.map((ls) => {
              const prevMeta = decryptedProj.sheets?.find((s) => s.name === ls.name);
              return prevMeta ? { ...ls, integrated: prevMeta.integrated } : ls;
            })
          : decryptedProj.sheets;

      setProject({
        ...decryptedProj,
        sheets: mergedSheets,
      });
      setPendingEncrypted(null);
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

  // Keyboard shortcuts in edit mode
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

      if (e.key === 'Escape') {
        setSelectedWidgetId(null);
      } else if ((e.key === 'Delete' || e.key === 'Backspace') && editMode && selectedWidgetId) {
        handleDeleteWidget(selectedWidgetId);
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [editMode, selectedWidgetId, handleDeleteWidget]);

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
  const activeFilterCount = activeFilters.length + (crossFilter ? 1 : 0);

  return (
    <div className="flex h-full w-full flex-col overflow-hidden bg-slate-950">
      <TopToolbar
        projectName={project.name}
        excelConnected={excelConnected}
        integratedSheetsCount={integratedSheets.length}
        editMode={editMode}
        securityEnabled={project.security.enabled}
        activeFilterCount={activeFilterCount}
        isFullscreen={isFullscreen}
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
          setCrossFilter(null);
        }}
        onExpandFullscreen={excelConnected ? openFullscreenDialog : undefined}
      />

      {/* Barra de Fórmulas estilo Power BI / Excel (largura total no topo) */}
      {editMode && (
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
            editMode={editMode}
            onSelectPage={(pageId) => {
              updateProject({ activePageId: pageId });
              setSelectedWidgetId(null);
            }}
            onAddPage={handleAddPage}
            onRenamePage={handleRenamePage}
            onDeletePage={handleDeletePage}
          />

          <DashboardCanvas
            page={activePage}
            sheets={project.sheets}
            theme={theme}
            background={background}
            editMode={editMode}
            selectedWidgetId={selectedWidgetId}
            activeFilters={activeFilters}
            crossFilter={crossFilter}
            onSelectWidget={setSelectedWidgetId}
            onUpdateWidget={handleUpdateWidget}
            onDuplicateWidget={handleDuplicateWidget}
            onDeleteWidget={handleDeleteWidget}
            onBringToFront={handleBringToFront}
            onChangeFilter={handleChangeFilter}
            onCrossFilter={setCrossFilter}
            onQuickAddWidget={handleAddWidget}
            onOpenDataSources={() => setShowDataSources(true)}
            onLoadDemoTemplate={!excelConnected ? handleLoadDemoTemplate : undefined}
          />
        </div>

        {editMode && (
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
    </div>
  );
}
