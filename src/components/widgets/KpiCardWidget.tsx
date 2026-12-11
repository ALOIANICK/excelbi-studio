import React, { useMemo } from 'react';
import {
  Activity,
  Award,
  BarChart3,
  Briefcase,
  CheckCircle2,
  Clock,
  DollarSign,
  Factory,
  Package,
  Percent,
  ShoppingBag,
  Sparkles,
  Target,
  TrendingDown,
  TrendingUp,
  Users,
} from 'lucide-react';
import {
  CrossFilter,
  DashboardTheme,
  DashboardWidget,
  WorkbookSheet,
} from '../../types/dashboard';
import { aggregateValues, formatValue, toNumeric } from '../../engine/dataProcessor';
import { evaluateExcelFormula } from '../../engine/formulaEngine';

export const KPI_ICON_OPTIONS: {
  id: string;
  label: string;
  Icon?: React.FC<{ className?: string; style?: React.CSSProperties }>;
}[] = [
  { id: 'none', label: 'Sem ícone' },
  { id: 'DollarSign', label: 'Financeiro ($)', Icon: DollarSign },
  { id: 'TrendingUp', label: 'Crescimento', Icon: TrendingUp },
  { id: 'TrendingDown', label: 'Queda', Icon: TrendingDown },
  { id: 'Percent', label: 'Percentual (%)', Icon: Percent },
  { id: 'Target', label: 'Meta / Alvo', Icon: Target },
  { id: 'ShoppingBag', label: 'Vendas', Icon: ShoppingBag },
  { id: 'Users', label: 'Pessoas / Equipe', Icon: Users },
  { id: 'BarChart3', label: 'Indicador', Icon: BarChart3 },
  { id: 'Package', label: 'Estoque / Produto', Icon: Package },
  { id: 'Factory', label: 'Indústria / Obra', Icon: Factory },
  { id: 'Briefcase', label: 'Negócios', Icon: Briefcase },
  { id: 'Award', label: 'Destaque / NPS', Icon: Award },
  { id: 'CheckCircle2', label: 'Conclusão', Icon: CheckCircle2 },
  { id: 'Clock', label: 'Prazo / Tempo', Icon: Clock },
  { id: 'Activity', label: 'Performance', Icon: Activity },
  { id: 'Sparkles', label: 'Analytics', Icon: Sparkles },
];

const ICON_MAP = Object.fromEntries(
  KPI_ICON_OPTIONS.filter((o) => o.Icon).map((o) => [o.id, o.Icon!]),
) as Record<string, React.FC<{ className?: string; style?: React.CSSProperties }>>;

export function resolveWidgetTarget(
  widget: DashboardWidget,
  sheets: WorkbookSheet[],
): number | null {
  const mode =
    widget.kpiTargetMode ??
    (widget.kpiTargetField
      ? 'field'
      : widget.kpiTarget !== undefined
        ? 'fixed'
        : 'none');

  if (mode === 'none') return null;

  if (mode === 'field' && widget.kpiTargetField) {
    const tSheet =
      sheets.find((s) => s.name === (widget.kpiTargetSheet || widget.sheetName)) ??
      sheets.find((s) => s.integrated) ??
      sheets[0];
    if (!tSheet || tSheet.rows.length === 0) return null;
    const val = aggregateValues(
      tSheet.rows.map((r) => r[widget.kpiTargetField!]),
      widget.kpiTargetAggregation || 'avg',
    );
    return Number.isFinite(val) ? val : null;
  }

  if (mode === 'fixed' && widget.kpiTarget !== undefined && Number.isFinite(widget.kpiTarget)) {
    return widget.kpiTarget;
  }

  return null;
}

interface Props {
  widget: DashboardWidget;
  sheets: WorkbookSheet[];
  rawSheets?: WorkbookSheet[];
  crossFilters?: CrossFilter[];
  theme: DashboardTheme;
}

export const KpiCardWidget: React.FC<Props> = ({
  widget,
  sheets,
  rawSheets,
  crossFilters = [],
  theme,
}) => {
  const sheet = useMemo(
    () => sheets.find((s) => s.name === widget.sheetName) ?? sheets.find((s) => s.integrated) ?? sheets[0],
    [sheets, widget.sheetName],
  );

  const rawSheet = useMemo(
    () =>
      rawSheets?.find((s) => s.name === sheet?.name) ??
      rawSheets?.find((s) => s.name === widget.sheetName),
    [rawSheets, sheet?.name, widget.sheetName],
  );

  const computed = useMemo(() => {
    if (widget.useExcelFormula && widget.excelFormula) {
      return evaluateExcelFormula(widget.excelFormula, sheets, widget.sheetName);
    }
    if (!sheet || !widget.valueField) {
      return { value: 0 };
    }
    const vals = sheet.rows.map((r) => r[widget.valueField!]);
    return { value: aggregateValues(vals, widget.aggregation) };
  }, [widget, sheets, sheet]);

  const numericVal = typeof computed.value === 'number' ? computed.value : toNumeric(computed.value);

  // Quando há filtro/cross-filter ativo nesta aba, mostra a participação % sobre o total original!
  const filterShareBadge = useMemo(() => {
    if (!sheet || !rawSheet || sheet.rows.length >= rawSheet.rows.length) return null;
    if (typeof computed.value !== 'number') return null;

    let unfilteredVal: number | null = null;
    if (widget.useExcelFormula && widget.excelFormula && rawSheets) {
      const r = evaluateExcelFormula(widget.excelFormula, rawSheets, widget.sheetName);
      if (typeof r.value === 'number') unfilteredVal = r.value;
    } else if (
      widget.valueField &&
      (widget.aggregation === 'sum' ||
        widget.aggregation === 'count' ||
        widget.aggregation === 'countDistinct')
    ) {
      unfilteredVal = aggregateValues(
        rawSheet.rows.map((r) => r[widget.valueField!]),
        widget.aggregation,
      );
    }

    const sharePct =
      unfilteredVal && unfilteredVal > 0 ? (numericVal / unfilteredVal) * 100 : null;
    const sheetCross = crossFilters.filter((cf) => cf.sheetName === sheet.name);
    const label =
      sheetCross.length > 0
        ? sheetCross.flatMap((cf) => cf.values).slice(0, 3).join(' + ') +
          (sheetCross.flatMap((cf) => cf.values).length > 3 ? '…' : '')
        : 'Filtrado';

    return {
      label,
      sharePct,
    };
  }, [sheet, rawSheet, rawSheets, widget, computed.value, numericVal, crossFilters]);

  const resolvedTarget = useMemo(() => resolveWidgetTarget(widget, sheets), [widget, sheets]);

  const targetProgress = useMemo(() => {
    if (resolvedTarget === null || resolvedTarget === 0 || typeof computed.value !== 'number') {
      return null;
    }
    const pct = (numericVal / resolvedTarget) * 100;
    return {
      targetVal: resolvedTarget,
      pct,
      clamped: Math.min(100, Math.max(0, pct)),
      isPositive: pct >= 100,
    };
  }, [resolvedTarget, numericVal, computed.value]);

  const sparklinePath = useMemo(() => {
    if (!sheet || !widget.kpiSparklineField || sheet.rows.length < 2) return null;
    const raw = sheet.rows.slice(-18).map((r) => toNumeric(r[widget.kpiSparklineField!]));
    const min = Math.min(...raw);
    const max = Math.max(...raw);
    const span = max - min || 1;
    const width = 92;
    const height = 28;
    const pts = raw.map((v, i) => {
      const x = (i / Math.max(1, raw.length - 1)) * width;
      const y = height - ((v - min) / span) * (height - 4) - 2;
      return `${x.toFixed(1)},${y.toFixed(1)}`;
    });
    return `M ${pts.join(' L ')}`;
  }, [sheet, widget.kpiSparklineField]);

  const accent = widget.style.accentColor || theme.accentColor;
  const showIcon = widget.kpiIcon !== 'none';
  const IconComp = showIcon ? ICON_MAP[widget.kpiIcon || 'TrendingUp'] ?? TrendingUp : null;

  return (
    <div className="flex h-full flex-col justify-between gap-1.5 select-none">
      <div className="flex items-start justify-between gap-2">
        <div className="min-w-0 flex-1">
          {computed.error ? (
            <div className="rounded-lg border border-rose-500/40 bg-rose-500/10 px-2.5 py-1.5 text-xs text-rose-400">
              Erro na fórmula: {computed.error}
            </div>
          ) : (
            <div
              className="truncate text-2xl font-extrabold tracking-tight sm:text-3xl"
              style={{ color: theme.textColor }}
              title={formatValue(computed.value, widget.numberFormat)}
            >
              {widget.kpiPrefix || ''}
              {formatValue(computed.value, widget.numberFormat)}
              {widget.kpiSuffix || ''}
            </div>
          )}
        </div>

        {IconComp && (
          <div
            className="flex h-9 w-9 shrink-0 items-center justify-center rounded-xl"
            style={{
              backgroundColor: `${accent}22`,
              border: `1px solid ${accent}44`,
            }}
          >
            <IconComp className="h-4 w-4" style={{ color: accent }} />
          </div>
        )}
      </div>

      <div className="flex items-end justify-between gap-2">
        <div className="min-w-0 flex-1">
          {targetProgress ? (
            <div className="space-y-1">
              <div className="flex items-center gap-1.5 text-[11px] font-medium">
                <span
                  className="inline-flex items-center gap-0.5 rounded-full px-1.5 py-0.5 text-[10px] font-semibold"
                  style={{
                    backgroundColor: targetProgress.isPositive
                      ? 'rgba(16, 185, 129, 0.18)'
                      : 'rgba(245, 158, 11, 0.18)',
                    color: targetProgress.isPositive ? '#10b981' : '#f59e0b',
                  }}
                >
                  {targetProgress.isPositive ? (
                    <TrendingUp className="h-3 w-3" />
                  ) : (
                    <TrendingDown className="h-3 w-3" />
                  )}
                  {targetProgress.pct.toFixed(1)}%
                </span>
                <span className="truncate opacity-75" style={{ color: theme.mutedTextColor }}>
                  Ref: {formatValue(targetProgress.targetVal, widget.numberFormat)}
                </span>
              </div>
              <div className="h-1.5 w-full overflow-hidden rounded-full bg-slate-500/20">
                <div
                  className="h-full rounded-full transition-all duration-300"
                  style={{
                    width: `${targetProgress.clamped}%`,
                    backgroundColor: targetProgress.isPositive ? '#10b981' : accent,
                  }}
                />
              </div>
            </div>
          ) : filterShareBadge ? (
            <div className="flex flex-wrap items-center gap-1.5 text-[10px] font-semibold">
              <span
                className="inline-flex items-center gap-1 rounded-full px-2 py-0.5"
                style={{
                  backgroundColor: `${accent}22`,
                  color: accent,
                }}
              >
                ⚡ {filterShareBadge.label}
              </span>
              {filterShareBadge.sharePct !== null && (
                <span style={{ color: theme.mutedTextColor }}>
                  {filterShareBadge.sharePct.toFixed(1).replace('.', ',')}% do total
                </span>
              )}
            </div>
          ) : null}
        </div>

        {sparklinePath && (
          <svg width="92" height="28" className="shrink-0 overflow-visible opacity-85">
            <path
              d={sparklinePath}
              fill="none"
              stroke={accent}
              strokeWidth="2"
              strokeLinecap="round"
              strokeLinejoin="round"
            />
          </svg>
        )}
      </div>
    </div>
  );
};
