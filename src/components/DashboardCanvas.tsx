import React, { useMemo, useRef, useState } from 'react';
import {
  ArrowLeftRight,
  BarChart3,
  Calendar,
  ClipboardPaste,
  Copy,
  Database,
  Filter,
  Grid,
  GripHorizontal,
  Layers,
  Sparkles,
  Table2,
  Trash2,
  X,
} from 'lucide-react';
import {
  ActiveFilter,
  BackgroundConfig,
  CrossFilter,
  CrossFilterClick,
  DashboardPage,
  DashboardTheme,
  DashboardWidget,
  WidgetType,
  WorkbookSheet,
} from '../types/dashboard';
import { applyFiltersToSheets } from '../engine/dataProcessor';
import { buildPivotPatch, PIVOTABLE_VISUALS } from '../engine/widgetConverter';
import { WidgetRenderer } from './widgets/WidgetRenderer';

const SNAP_THRESHOLD = 7;
const MIN_W = 160;
const MIN_H = 64;

type ResizeDir = 'n' | 's' | 'e' | 'w' | 'nw' | 'ne' | 'sw' | 'se';

interface GuideLine {
  orientation: 'v' | 'h';
  pos: number;
  start: number;
  end: number;
}

interface Props {
  page: DashboardPage;
  sheets: WorkbookSheet[];
  theme: DashboardTheme;
  background: BackgroundConfig;
  editMode: boolean;
  selectedWidgetId: string | null;
  activeFilters: ActiveFilter[];
  crossFilters: CrossFilter[];
  onSelectWidget: (id: string | null) => void;
  onUpdateWidget: (id: string, patch: Partial<DashboardWidget>) => void;
  onDuplicateWidget: (id: string) => void;
  onDeleteWidget: (id: string) => void;
  onBringToFront: (id: string) => void;
  onChangeFilter: (widgetId: string, filter: ActiveFilter | null) => void;
  onCrossFilter: (click: CrossFilterClick | null, additive?: boolean) => void;
  onRemoveCrossFilter?: (sourceWidgetId: string, field?: string) => void;
  onQuickAddWidget?: (type: WidgetType, preset?: 'dateRange' | 'search') => void;
  onOpenDataSources?: () => void;
  onLoadDemoTemplate?: () => void;
  onPasteLayout?: () => void;
  hasCopiedLayout?: boolean;
  onSelectTheme?: (themeId: string) => void;
  syncingExcel?: boolean;
}

const SHADOW_MAP: Record<string, string> = {
  none: 'none',
  sm: '0 2px 10px rgba(0,0,0,0.14)',
  md: '0 10px 28px rgba(0,0,0,0.22)',
  lg: '0 18px 46px rgba(0,0,0,0.34)',
};

function computeMoveSnap(
  target: { x: number; y: number; w: number; h: number },
  others: DashboardWidget[],
): { x: number; y: number; guides: GuideLine[] } {
  let bestDx = SNAP_THRESHOLD + 1;
  let snappedX = target.x;
  let vGuide: GuideLine | null = null;

  let bestDy = SNAP_THRESHOLD + 1;
  let snappedY = target.y;
  let hGuide: GuideLine | null = null;

  const tLeft = target.x;
  const tRight = target.x + target.w;
  const tCenterX = target.x + target.w / 2;

  const tTop = target.y;
  const tBottom = target.y + target.h;
  const tCenterY = target.y + target.h / 2;

  for (const o of others) {
    const oLeft = o.x;
    const oRight = o.x + o.w;
    const oCenterX = o.x + o.w / 2;

    const oTop = o.y;
    const oBottom = o.y + o.h;
    const oCenterY = o.y + o.h / 2;

    const spanStartY = Math.min(tTop, oTop) - 12;
    const spanEndY = Math.max(tBottom, oBottom) + 12;

    const xPairs: [number, number, number][] = [
      [tLeft, oLeft, oLeft],
      [tLeft, oRight, oRight],
      [tRight, oRight, oRight - target.w],
      [tRight, oLeft, oLeft - target.w],
      [tCenterX, oCenterX, oCenterX - target.w / 2],
      // Standard 16px neighbor gap alignment
      [tLeft, oRight + 16, oRight + 16],
      [tRight, oLeft - 16, oLeft - 16 - target.w],
    ];

    for (const [a, b, nextX] of xPairs) {
      const diff = Math.abs(a - b);
      if (diff <= SNAP_THRESHOLD && diff < bestDx) {
        bestDx = diff;
        snappedX = Math.max(0, Math.round(nextX));
        vGuide = {
          orientation: 'v',
          pos: Math.round(b),
          start: spanStartY,
          end: spanEndY,
        };
      }
    }

    const spanStartX = Math.min(tLeft, oLeft) - 12;
    const spanEndX = Math.max(tRight, oRight) + 12;

    const yPairs: [number, number, number][] = [
      [tTop, oTop, oTop],
      [tTop, oBottom, oBottom],
      [tBottom, oBottom, oBottom - target.h],
      [tBottom, oTop, oTop - target.h],
      [tCenterY, oCenterY, oCenterY - target.h / 2],
      // Standard 16px vertical gap alignment
      [tTop, oBottom + 16, oBottom + 16],
      [tBottom, oTop - 16, oTop - 16 - target.h],
    ];

    for (const [a, b, nextY] of yPairs) {
      const diff = Math.abs(a - b);
      if (diff <= SNAP_THRESHOLD && diff < bestDy) {
        bestDy = diff;
        snappedY = Math.max(0, Math.round(nextY));
        hGuide = {
          orientation: 'h',
          pos: Math.round(b),
          start: spanStartX,
          end: spanEndX,
        };
      }
    }
  }

  const guides: GuideLine[] = [];
  if (vGuide) guides.push(vGuide);
  if (hGuide) guides.push(hGuide);
  return { x: snappedX, y: snappedY, guides };
}

function computeResizeSnap(
  rect: { x: number; y: number; w: number; h: number },
  dir: ResizeDir,
  others: DashboardWidget[],
): { x: number; y: number; w: number; h: number; guides: GuideLine[] } {
  let { x, y, w, h } = rect;
  const guides: GuideLine[] = [];

  const right = x + w;
  const bottom = y + h;

  // Snap horizontal edge being resized
  if (dir.includes('e')) {
    let best = SNAP_THRESHOLD + 1;
    let snapVal: number | null = null;
    let guide: GuideLine | null = null;
    for (const o of others) {
      for (const candidate of [o.x, o.x + o.w, o.x - 16]) {
        const d = Math.abs(right - candidate);
        if (d <= SNAP_THRESHOLD && d < best && candidate - x >= MIN_W) {
          best = d;
          snapVal = candidate;
          guide = {
            orientation: 'v',
            pos: Math.round(candidate),
            start: Math.min(y, o.y) - 12,
            end: Math.max(bottom, o.y + o.h) + 12,
          };
        }
      }
    }
    if (snapVal !== null) {
      w = Math.round(snapVal - x);
      if (guide) guides.push(guide);
    }
  } else if (dir.includes('w')) {
    let best = SNAP_THRESHOLD + 1;
    let snapVal: number | null = null;
    let guide: GuideLine | null = null;
    for (const o of others) {
      for (const candidate of [o.x, o.x + o.w, o.x + o.w + 16]) {
        const d = Math.abs(x - candidate);
        if (d <= SNAP_THRESHOLD && d < best && right - candidate >= MIN_W) {
          best = d;
          snapVal = candidate;
          guide = {
            orientation: 'v',
            pos: Math.round(candidate),
            start: Math.min(y, o.y) - 12,
            end: Math.max(bottom, o.y + o.h) + 12,
          };
        }
      }
    }
    if (snapVal !== null) {
      const nextX = Math.max(0, Math.round(snapVal));
      w = Math.round(right - nextX);
      x = nextX;
      if (guide) guides.push(guide);
    }
  }

  // Snap vertical edge being resized
  if (dir.includes('s')) {
    let best = SNAP_THRESHOLD + 1;
    let snapVal: number | null = null;
    let guide: GuideLine | null = null;
    for (const o of others) {
      for (const candidate of [o.y, o.y + o.h, o.y - 16]) {
        const d = Math.abs(bottom - candidate);
        if (d <= SNAP_THRESHOLD && d < best && candidate - y >= MIN_H) {
          best = d;
          snapVal = candidate;
          guide = {
            orientation: 'h',
            pos: Math.round(candidate),
            start: Math.min(x, o.x) - 12,
            end: Math.max(x + w, o.x + o.w) + 12,
          };
        }
      }
    }
    if (snapVal !== null) {
      h = Math.round(snapVal - y);
      if (guide) guides.push(guide);
    }
  } else if (dir.includes('n')) {
    let best = SNAP_THRESHOLD + 1;
    let snapVal: number | null = null;
    let guide: GuideLine | null = null;
    for (const o of others) {
      for (const candidate of [o.y, o.y + o.h, o.y + o.h + 16]) {
        const d = Math.abs(y - candidate);
        if (d <= SNAP_THRESHOLD && d < best && bottom - candidate >= MIN_H) {
          best = d;
          snapVal = candidate;
          guide = {
            orientation: 'h',
            pos: Math.round(candidate),
            start: Math.min(x, o.x) - 12,
            end: Math.max(x + w, o.x + o.w) + 12,
          };
        }
      }
    }
    if (snapVal !== null) {
      const nextY = Math.max(0, Math.round(snapVal));
      h = Math.round(bottom - nextY);
      y = nextY;
      if (guide) guides.push(guide);
    }
  }

  return { x, y, w, h, guides };
}

export const DashboardCanvas: React.FC<Props> = ({
  page,
  sheets,
  theme,
  background,
  editMode,
  selectedWidgetId,
  activeFilters,
  crossFilters,
  onSelectWidget,
  onUpdateWidget,
  onDuplicateWidget,
  onDeleteWidget,
  onBringToFront,
  onChangeFilter,
  onCrossFilter,
  onRemoveCrossFilter,
  onQuickAddWidget,
  onOpenDataSources,
  onLoadDemoTemplate,
  onPasteLayout,
  hasCopiedLayout,
  onSelectTheme,
  syncingExcel,
}) => {
  const stageRef = useRef<HTMLDivElement>(null);
  const [guides, setGuides] = useState<GuideLine[]>([]);
  const [pivotMenuWidgetId, setPivotMenuWidgetId] = useState<string | null>(null);
  const [dragState, setDragState] = useState<{
    id: string;
    mode: 'move' | 'resize';
    dir?: ResizeDir;
    startX: number;
    startY: number;
    origX: number;
    origY: number;
    origW: number;
    origH: number;
  } | null>(null);

  const stageHeight = useMemo(() => {
    return page.widgets.reduce((m, w) => Math.max(m, w.y + w.h + 80), 840);
  }, [page.widgets]);

  const stageWidth = useMemo(() => {
    return page.widgets.reduce((m, w) => Math.max(m, w.x + w.w + 32), 1248);
  }, [page.widgets]);

  const bgStyle: React.CSSProperties = useMemo(() => {
    if (background.mode === 'gradient') {
      const stops = [
        background.gradientFrom,
        background.gradientVia,
        background.gradientTo,
      ]
        .filter(Boolean)
        .join(', ');
      return {
        backgroundImage: `linear-gradient(${background.gradientAngle}deg, ${stops})`,
      };
    }
    return {
      backgroundColor: background.color,
    };
  }, [background]);

  const handlePointerDown = (
    e: React.PointerEvent,
    widget: DashboardWidget,
    mode: 'move' | 'resize',
    dir?: ResizeDir,
  ) => {
    if (!editMode) return;
    e.stopPropagation();
    e.preventDefault();
    onSelectWidget(widget.id);
    (e.currentTarget as HTMLElement).setPointerCapture(e.pointerId);
    setDragState({
      id: widget.id,
      mode,
      dir,
      startX: e.clientX,
      startY: e.clientY,
      origX: widget.x,
      origY: widget.y,
      origW: widget.w,
      origH: widget.h,
    });
  };

  const handlePointerMove = (e: React.PointerEvent) => {
    if (!dragState) return;
    const dx = e.clientX - dragState.startX;
    const dy = e.clientY - dragState.startY;
    const others = page.widgets.filter((w) => w.id !== dragState.id);
    const disableSnap = e.altKey;

    if (dragState.mode === 'move') {
      const rawX = Math.max(0, Math.round(dragState.origX + dx));
      const rawY = Math.max(0, Math.round(dragState.origY + dy));
      if (disableSnap) {
        setGuides([]);
        onUpdateWidget(dragState.id, { x: rawX, y: rawY });
      } else {
        const snapped = computeMoveSnap(
          { x: rawX, y: rawY, w: dragState.origW, h: dragState.origH },
          others,
        );
        setGuides(snapped.guides);
        onUpdateWidget(dragState.id, { x: snapped.x, y: snapped.y });
      }
    } else if (dragState.dir) {
      const dir = dragState.dir;
      let nextX = dragState.origX;
      let nextY = dragState.origY;
      let nextW = dragState.origW;
      let nextH = dragState.origH;

      if (dir.includes('e')) {
        nextW = Math.max(MIN_W, Math.round(dragState.origW + dx));
      }
      if (dir.includes('s')) {
        nextH = Math.max(MIN_H, Math.round(dragState.origH + dy));
      }
      if (dir.includes('w')) {
        const maxLeft = dragState.origX + dragState.origW - MIN_W;
        nextX = Math.max(0, Math.min(maxLeft, Math.round(dragState.origX + dx)));
        nextW = dragState.origX + dragState.origW - nextX;
      }
      if (dir.includes('n')) {
        const maxTop = dragState.origY + dragState.origH - MIN_H;
        nextY = Math.max(0, Math.min(maxTop, Math.round(dragState.origY + dy)));
        nextH = dragState.origY + dragState.origH - nextY;
      }

      if (disableSnap) {
        setGuides([]);
        onUpdateWidget(dragState.id, { x: nextX, y: nextY, w: nextW, h: nextH });
      } else {
        const snapped = computeResizeSnap(
          { x: nextX, y: nextY, w: nextW, h: nextH },
          dir,
          others,
        );
        setGuides(snapped.guides);
        onUpdateWidget(dragState.id, {
          x: snapped.x,
          y: snapped.y,
          w: snapped.w,
          h: snapped.h,
        });
      }
    }
  };

  const handlePointerUp = () => {
    if (dragState) {
      setDragState(null);
      setGuides([]);
    }
  };

  return (
    <div
      className="relative flex-1 overflow-auto"
      style={bgStyle}
      onClick={() => {
        onSelectWidget(null);
        setPivotMenuWidgetId(null);
      }}
      onPointerMove={handlePointerMove}
      onPointerUp={handlePointerUp}
      onPointerCancel={handlePointerUp}
    >
      {/* Barra flutuante executiva de Filtro Cruzado (Cross-Filter com suporte a Shift+Clique múltiplo!) */}
      {crossFilters.length > 0 && (
        <div
          onClick={(e) => e.stopPropagation()}
          className="sticky top-2 z-50 mx-auto flex max-w-[95%] flex-wrap items-center justify-center gap-1.5 rounded-2xl border border-sky-400/50 bg-slate-950/92 px-3.5 py-1.5 text-xs text-white shadow-xl backdrop-blur-md"
        >
          <Filter className="h-3.5 w-3.5 shrink-0 text-sky-400" />
          {crossFilters.map((cf) => (
            <span
              key={`${cf.sourceWidgetId}-${cf.field}`}
              className="inline-flex items-center gap-1 rounded-full border border-sky-500/40 bg-sky-500/15 px-2 py-0.5 text-[11px]"
            >
              <strong className="text-sky-300">{cf.field}:</strong>
              <span className="font-semibold text-white">{cf.values.join(', ')}</span>
              {onRemoveCrossFilter && (
                <button
                  type="button"
                  onClick={() => onRemoveCrossFilter(cf.sourceWidgetId, cf.field)}
                  className="ml-0.5 rounded-full p-0.5 text-sky-200 hover:bg-rose-500/30 hover:text-rose-200"
                  title="Remover este filtro"
                >
                  <X className="h-2.5 w-2.5" />
                </button>
              )}
            </span>
          ))}
          <span className="hidden text-[10px] text-slate-400 md:inline">
            (Shift+clique para combinar)
          </span>
          <button
            type="button"
            onClick={() => onCrossFilter(null)}
            className="ml-1 inline-flex items-center gap-0.5 rounded-full bg-slate-800 px-2 py-0.5 text-[11px] font-semibold text-slate-200 hover:bg-rose-500/30 hover:text-rose-200"
          >
            <X className="h-3 w-3" />
            Limpar
          </button>
        </div>
      )}
      {/* Background image layer */}
      {background.mode === 'image' && background.imageDataUrl && (
        <div
          className="pointer-events-none fixed inset-0 bg-cover bg-center"
          style={{
            backgroundImage: `url(${background.imageDataUrl})`,
            opacity: background.imageOpacity,
            filter: background.imageBlur ? `blur(${background.imageBlur}px)` : undefined,
          }}
        />
      )}

      {/* Subtle pattern layer */}
      {background.pattern !== 'none' && (
        <div
          className="pointer-events-none absolute inset-0"
          style={{
            minWidth: stageWidth,
            minHeight: stageHeight,
            backgroundImage:
              background.pattern === 'dots'
                ? `radial-gradient(${theme.mode === 'dark' ? 'rgba(148,163,184,0.16)' : 'rgba(15,23,42,0.1)'} 1px, transparent 1px)`
                : `linear-gradient(${theme.mode === 'dark' ? 'rgba(148,163,184,0.06)' : 'rgba(15,23,42,0.05)'} 1px, transparent 1px), linear-gradient(90deg, ${theme.mode === 'dark' ? 'rgba(148,163,184,0.06)' : 'rgba(15,23,42,0.05)'} 1px, transparent 1px)`,
            backgroundSize: background.pattern === 'dots' ? '20px 20px' : '32px 32px',
          }}
        />
      )}

      <div
        ref={stageRef}
        className="relative mx-auto p-2"
        style={{ width: stageWidth, height: stageHeight }}
      >
        {/* Layout padrão inicial limpo quando a página ainda não tem visuais */}
        {page.widgets.length === 0 && editMode && (
          <div className="absolute inset-0 flex items-center justify-center p-6">
            <div
              className="w-full max-w-xl rounded-3xl border p-8 text-center shadow-2xl backdrop-blur-xl"
              style={{
                backgroundColor: theme.surfaceColor,
                borderColor: theme.surfaceBorder,
                color: theme.textColor,
              }}
              onClick={(e) => e.stopPropagation()}
            >
              <div
                className="mx-auto mb-4 flex h-14 w-14 items-center justify-center rounded-2xl text-white shadow-lg"
                style={{
                  background: `linear-gradient(135deg, ${theme.accentColor}, ${theme.palette[1] || '#009fe3'})`,
                }}
              >
                <BarChart3 className="h-7 w-7" />
              </div>

              <h2 className="text-xl font-extrabold tracking-tight">
                Comece seu Dashboard
              </h2>
              <p className="mt-1.5 text-xs leading-relaxed" style={{ color: theme.mutedTextColor }}>
                {syncingExcel
                  ? 'Sincronizando automaticamente as abas do seu arquivo Excel...'
                  : sheets.filter((s) => s.integrated).length > 0
                    ? `${sheets.filter((s) => s.integrated).length} aba(s) deste arquivo conectada(s) automaticamente.`
                    : 'Nenhuma aba com dados encontrada neste arquivo ainda. Preencha a planilha ou importe um .xlsx.'}
              </p>

              {/* Badges com os nomes das abas reais carregadas deste arquivo */}
              {sheets.filter((s) => s.integrated).length > 0 && (
                <div className="mt-3 flex flex-wrap items-center justify-center gap-1.5">
                  {sheets
                    .filter((s) => s.integrated)
                    .map((s) => (
                      <span
                        key={s.id}
                        className="rounded-full border px-2.5 py-0.5 text-[11px] font-semibold"
                        style={{
                          borderColor: `${theme.accentColor}55`,
                          backgroundColor: `${theme.accentColor}18`,
                          color: theme.accentColor,
                        }}
                      >
                        {s.name} ({s.rows.length})
                      </span>
                    ))}
                </div>
              )}

              {/* Seletor rápido Saint-Gobain Dark / Corporate */}
              {onSelectTheme && (
                <div className="mt-4 flex items-center justify-center gap-2">
                  <button
                    type="button"
                    onClick={() => onSelectTheme('saint-gobain-dark')}
                    className={`rounded-full border px-3 py-1 text-[11px] font-semibold transition ${
                      theme.id === 'saint-gobain-dark'
                        ? 'border-sky-400 bg-sky-500/20 text-sky-300'
                        : 'border-slate-500/30 opacity-75 hover:opacity-100'
                    }`}
                  >
                    Saint-Gobain Dark
                  </button>
                  <button
                    type="button"
                    onClick={() => onSelectTheme('saint-gobain-light')}
                    className={`rounded-full border px-3 py-1 text-[11px] font-semibold transition ${
                      theme.id === 'saint-gobain-light'
                        ? 'border-sky-600 bg-sky-600/15 text-sky-600'
                        : 'border-slate-500/30 opacity-75 hover:opacity-100'
                    }`}
                  >
                    Saint-Gobain Corporate (Claro)
                  </button>
                </div>
              )}

              <div className="mt-6 grid grid-cols-2 gap-2.5 sm:grid-cols-3">
                {[
                  { label: 'Card KPI', type: 'kpi' as WidgetType, icon: Sparkles },
                  { label: 'Gráfico Colunas', type: 'bar' as WidgetType, icon: BarChart3 },
                  { label: 'Filtro de Data', type: 'slicer' as WidgetType, preset: 'dateRange' as const, icon: Calendar },
                  { label: 'Matriz (Pivot)', type: 'matrix' as WidgetType, icon: Grid },
                  { label: 'Tabela Dados', type: 'table' as WidgetType, icon: Table2 },
                ].map((btn) => {
                  const Icon = btn.icon;
                  return (
                    <button
                      key={btn.label}
                      type="button"
                      onClick={() => onQuickAddWidget?.(btn.type, btn.preset)}
                      className="flex flex-col items-center justify-center gap-1.5 rounded-2xl border p-3.5 text-xs font-semibold transition hover:-translate-y-0.5 hover:shadow-md"
                      style={{
                        borderColor: theme.surfaceBorder,
                        backgroundColor:
                          theme.mode === 'dark' ? 'rgba(15, 23, 42, 0.55)' : 'rgba(241, 245, 249, 0.7)',
                      }}
                    >
                      <Icon className="h-5 w-5" style={{ color: theme.accentColor }} />
                      <span>{btn.label}</span>
                    </button>
                  );
                })}

                <button
                  type="button"
                  onClick={onOpenDataSources}
                  className="flex flex-col items-center justify-center gap-1.5 rounded-2xl border p-3.5 text-xs font-semibold transition hover:-translate-y-0.5 hover:shadow-md"
                  style={{
                    borderColor: theme.surfaceBorder,
                    backgroundColor:
                      theme.mode === 'dark' ? 'rgba(15, 23, 42, 0.55)' : 'rgba(241, 245, 249, 0.7)',
                  }}
                >
                  <Database className="h-5 w-5" style={{ color: theme.palette[2] || '#00a99d' }} />
                  <span>Escolher Abas</span>
                </button>
              </div>

              {hasCopiedLayout && onPasteLayout && (
                <div className="mt-5">
                  <button
                    type="button"
                    onClick={onPasteLayout}
                    className="inline-flex items-center gap-2 rounded-xl px-4 py-2.5 text-xs font-bold text-white shadow-lg transition hover:brightness-110"
                    style={{ backgroundColor: theme.accentColor }}
                  >
                    <ClipboardPaste className="h-4 w-4" />
                    Colar Layout Copiado de Outro Arquivo
                  </button>
                </div>
              )}

              {onLoadDemoTemplate && (
                <div className="mt-5 border-t pt-4" style={{ borderColor: theme.surfaceBorder }}>
                  <button
                    type="button"
                    onClick={onLoadDemoTemplate}
                    className="text-xs font-semibold underline-offset-4 hover:underline"
                    style={{ color: theme.accentColor }}
                  >
                    Ou carregar o Dashboard de Demonstração Completo (3 páginas)
                  </button>
                </div>
              )}
            </div>
          </div>
        )}
        {/* Smart Alignment Guide Lines (Power BI / Figma style) */}
        {guides.map((g, idx) =>
          g.orientation === 'v' ? (
            <div
              key={`gv-${idx}`}
              className="pointer-events-none absolute z-50 border-l border-dashed border-fuchsia-400"
              style={{
                left: g.pos,
                top: Math.max(0, g.start),
                height: Math.max(20, g.end - Math.max(0, g.start)),
                boxShadow: '0 0 8px rgba(232, 121, 249, 0.7)',
              }}
            />
          ) : (
            <div
              key={`gh-${idx}`}
              className="pointer-events-none absolute z-50 border-t border-dashed border-fuchsia-400"
              style={{
                top: g.pos,
                left: Math.max(0, g.start),
                width: Math.max(20, g.end - Math.max(0, g.start)),
                boxShadow: '0 0 8px rgba(232, 121, 249, 0.7)',
              }}
            />
          ),
        )}

        {page.widgets.map((widget) => {
          const isSelected = editMode && selectedWidgetId === widget.id;
          const isDraggingThis = dragState?.id === widget.id;
          const widgetFilteredSheets = applyFiltersToSheets(
            sheets,
            activeFilters,
            crossFilters,
            widget.id,
          );
          const widgetCrossFilters = crossFilters.filter((cf) => cf.sourceWidgetId === widget.id);
          const widgetFilter = activeFilters.find((f) => f.widgetId === widget.id);

          return (
            <div
              key={widget.id}
              onClick={(e) => {
                e.stopPropagation();
                if (editMode) onSelectWidget(widget.id);
              }}
              className="group absolute flex flex-col backdrop-blur-md transition-shadow"
              style={{
                left: widget.x,
                top: widget.y,
                width: widget.w,
                height: widget.h,
                zIndex:
                  pivotMenuWidgetId === widget.id
                    ? 60
                    : isSelected
                      ? 40
                      : widget.zIndex || 2,
                backgroundColor: widget.style.backgroundColor || theme.surfaceColor,
                border: isSelected
                  ? `2px solid ${theme.accentColor}`
                  : `1px solid ${widget.style.borderColor || theme.surfaceBorder}`,
                borderRadius: widget.style.borderRadius,
                padding: widget.style.padding,
                opacity: widget.style.opacity,
                boxShadow: isSelected
                  ? `0 0 0 4px ${theme.accentColor}28, ${SHADOW_MAP[widget.style.shadow]}`
                  : SHADOW_MAP[widget.style.shadow],
              }}
            >
              {/* Live dimension/position pill while moving or resizing */}
              {isDraggingThis && (
                <div className="pointer-events-none absolute -bottom-7 left-1/2 z-50 -translate-x-1/2 rounded-md border border-fuchsia-400/50 bg-slate-950/95 px-2 py-0.5 font-mono text-[10px] font-semibold text-fuchsia-300 shadow-lg whitespace-nowrap">
                  {dragState.mode === 'move'
                    ? `X: ${widget.x}px  Y: ${widget.y}px`
                    : `${widget.w} × ${widget.h}px`}
                </div>
              )}

              {/* Edit mode floating actions */}
              {editMode && (
                <div
                  className={`absolute -top-3.5 right-3 z-50 flex items-center gap-1 rounded-full border border-slate-700 bg-slate-900/95 px-2 py-0.5 text-slate-300 shadow-lg transition-opacity ${
                    isSelected || pivotMenuWidgetId === widget.id
                      ? 'opacity-100'
                      : 'opacity-0 group-hover:opacity-100'
                  }`}
                >
                  <button
                    onPointerDown={(e) => handlePointerDown(e, widget, 'move')}
                    title="Arrastar elemento"
                    className="cursor-grab p-1 hover:text-indigo-400 active:cursor-grabbing"
                  >
                    <GripHorizontal className="h-3.5 w-3.5" />
                  </button>

                  {widget.type !== 'text' && (
                    <div className="relative">
                      <button
                        onClick={(e) => {
                          e.stopPropagation();
                          setPivotMenuWidgetId((curr) => (curr === widget.id ? null : widget.id));
                        }}
                        title="Pivotar / Converter para outro tipo de visual mantendo os dados"
                        className={`p-1 transition ${
                          pivotMenuWidgetId === widget.id
                            ? 'text-sky-400'
                            : 'hover:text-sky-400'
                        }`}
                      >
                        <ArrowLeftRight className="h-3 w-3" />
                      </button>

                      {pivotMenuWidgetId === widget.id && (
                        <div
                          onClick={(e) => e.stopPropagation()}
                          className="absolute right-0 top-7 z-[70] w-64 rounded-2xl border border-slate-700 bg-slate-950/98 p-2.5 shadow-2xl backdrop-blur-xl"
                        >
                          <div className="mb-1.5 flex items-center justify-between px-1">
                            <span className="text-[10px] font-bold tracking-wider text-sky-400 uppercase">
                              Trocar Visual (Mantém Dados)
                            </span>
                            <button
                              type="button"
                              onClick={() => setPivotMenuWidgetId(null)}
                              className="text-slate-400 hover:text-white"
                            >
                              <X className="h-3 w-3" />
                            </button>
                          </div>
                          <div className="grid grid-cols-3 gap-1">
                            {PIVOTABLE_VISUALS.map((v) => {
                              const active = widget.type === v.type;
                              return (
                                <button
                                  key={v.type}
                                  type="button"
                                  onClick={() => {
                                    onUpdateWidget(
                                      widget.id,
                                      buildPivotPatch(widget, v.type, sheets),
                                    );
                                    setPivotMenuWidgetId(null);
                                  }}
                                  className={`rounded-lg border px-1.5 py-1.5 text-[10px] font-semibold transition ${
                                    active
                                      ? 'border-sky-400 bg-sky-500/25 text-white'
                                      : 'border-slate-800 bg-slate-900/80 text-slate-300 hover:border-sky-500/50 hover:text-white'
                                  }`}
                                >
                                  {v.shortLabel}
                                </button>
                              );
                            })}
                          </div>
                        </div>
                      )}
                    </div>
                  )}

                  <button
                    onClick={(e) => {
                      e.stopPropagation();
                      onBringToFront(widget.id);
                    }}
                    title="Trazer para frente"
                    className="p-1 hover:text-cyan-400"
                  >
                    <Layers className="h-3 w-3" />
                  </button>
                  <button
                    onClick={(e) => {
                      e.stopPropagation();
                      onDuplicateWidget(widget.id);
                    }}
                    title="Duplicar"
                    className="p-1 hover:text-emerald-400"
                  >
                    <Copy className="h-3 w-3" />
                  </button>
                  <button
                    onClick={(e) => {
                      e.stopPropagation();
                      onDeleteWidget(widget.id);
                    }}
                    title="Excluir"
                    className="p-1 hover:text-rose-400"
                  >
                    <Trash2 className="h-3 w-3" />
                  </button>
                </div>
              )}

              {/* Header (also drag handle in edit mode) */}
              {widget.style.showHeader && widget.type !== 'text' && (
                <div
                  onPointerDown={(e) => handlePointerDown(e, widget, 'move')}
                  className={`mb-2 flex shrink-0 items-start justify-between gap-2 ${
                    editMode ? 'cursor-grab active:cursor-grabbing' : ''
                  }`}
                >
                  <div className="min-w-0">
                    <div
                      className="truncate text-xs font-bold tracking-tight sm:text-[13px]"
                      style={{ color: widget.style.titleColor || theme.textColor }}
                    >
                      {widget.title}
                    </div>
                    {widget.subtitle && (
                      <div
                        className="truncate text-[10px]"
                        style={{ color: theme.mutedTextColor }}
                      >
                        {widget.subtitle}
                      </div>
                    )}
                  </div>
                  {widgetCrossFilters.length > 0 && (
                    <button
                      type="button"
                      onClick={(e) => {
                        e.stopPropagation();
                        if (onRemoveCrossFilter) onRemoveCrossFilter(widget.id);
                        else onCrossFilter(null);
                      }}
                      title="Limpar seleção deste visual"
                      className="max-w-[160px] shrink-0 truncate rounded-full border border-sky-400/50 bg-sky-500/20 px-2 py-0.5 text-[10px] font-semibold text-sky-300 hover:bg-rose-500/25 hover:text-rose-200"
                    >
                      {widgetCrossFilters.flatMap((cf) => cf.values).join(', ')} ×
                    </button>
                  )}
                </div>
              )}

              {/* Body */}
              <div className="min-h-0 flex-1">
                <WidgetRenderer
                  widget={widget}
                  filteredSheets={widgetFilteredSheets}
                  rawSheets={sheets}
                  theme={theme}
                  activeFilter={widgetFilter}
                  crossFilters={crossFilters}
                  onChangeFilter={(f) => onChangeFilter(widget.id, f)}
                  onCrossFilter={onCrossFilter}
                />
              </div>

              {/* 8-Point Resize Handles (all 4 edges + all 4 corners) */}
              {editMode && pivotMenuWidgetId !== widget.id && (
                <>
                  {/* Edge handles */}
                  <div
                    onPointerDown={(e) => handlePointerDown(e, widget, 'resize', 'n')}
                    className="absolute inset-x-3 -top-1 z-20 h-2 cursor-ns-resize"
                  />
                  <div
                    onPointerDown={(e) => handlePointerDown(e, widget, 'resize', 's')}
                    className="absolute inset-x-3 -bottom-1 z-20 h-2 cursor-ns-resize"
                  />
                  <div
                    onPointerDown={(e) => handlePointerDown(e, widget, 'resize', 'w')}
                    className="absolute inset-y-3 -left-1 z-20 w-2 cursor-ew-resize"
                  />
                  <div
                    onPointerDown={(e) => handlePointerDown(e, widget, 'resize', 'e')}
                    className="absolute inset-y-3 -right-1 z-20 w-2 cursor-ew-resize"
                  />

                  {/* Corner handles */}
                  {(
                    [
                      { dir: 'nw' as ResizeDir, pos: '-top-1.5 -left-1.5 cursor-nwse-resize' },
                      { dir: 'ne' as ResizeDir, pos: '-top-1.5 -right-1.5 cursor-nesw-resize' },
                      { dir: 'sw' as ResizeDir, pos: '-bottom-1.5 -left-1.5 cursor-nesw-resize' },
                      { dir: 'se' as ResizeDir, pos: '-bottom-1.5 -right-1.5 cursor-nwse-resize' },
                    ] as const
                  ).map((c) => (
                    <div
                      key={c.dir}
                      onPointerDown={(e) => handlePointerDown(e, widget, 'resize', c.dir)}
                      title="Arraste para redimensionar"
                      className={`absolute z-30 h-3 w-3 rounded-full border-2 border-white shadow transition-opacity ${c.pos} ${
                        isSelected ? 'opacity-100' : 'opacity-0 group-hover:opacity-90'
                      }`}
                      style={{ backgroundColor: theme.accentColor }}
                    />
                  ))}
                </>
              )}
            </div>
          );
        })}
      </div>
    </div>
  );
};
