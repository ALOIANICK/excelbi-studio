import React, { useMemo } from 'react';
import {
  Activity,
  Award,
  BarChart3,
  DollarSign,
  Percent,
  ShoppingBag,
  Sparkles,
  Target,
  TrendingDown,
  TrendingUp,
  Users,
} from 'lucide-react';
import { DashboardTheme, DashboardWidget, WorkbookSheet } from '../../types/dashboard';
import { aggregateValues, formatValue, toNumeric } from '../../engine/dataProcessor';
import { evaluateExcelFormula } from '../../engine/formulaEngine';

const ICONS: Record<string, React.FC<{ className?: string; style?: React.CSSProperties }>> = {
  DollarSign,
  TrendingUp,
  Percent,
  ShoppingBag,
  Users,
  Target,
  Sparkles,
  Activity,
  BarChart3,
  Award,
};

interface Props {
  widget: DashboardWidget;
  sheets: WorkbookSheet[];
  theme: DashboardTheme;
}

export const KpiCardWidget: React.FC<Props> = ({ widget, sheets, theme }) => {
  const sheet = useMemo(
    () => sheets.find((s) => s.name === widget.sheetName) ?? sheets.find((s) => s.integrated) ?? sheets[0],
    [sheets, widget.sheetName],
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

  const targetProgress = useMemo(() => {
    if (!widget.kpiTarget || widget.kpiTarget === 0 || typeof computed.value !== 'number') return null;
    const pct = (numericVal / widget.kpiTarget) * 100;
    return {
      pct,
      clamped: Math.min(100, Math.max(0, pct)),
      isPositive: pct >= 100,
    };
  }, [widget.kpiTarget, numericVal, computed.value]);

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
  const IconComp = ICONS[widget.kpiIcon || 'TrendingUp'] ?? TrendingUp;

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

        <div
          className="flex h-9 w-9 shrink-0 items-center justify-center rounded-xl"
          style={{
            backgroundColor: `${accent}22`,
            border: `1px solid ${accent}44`,
          }}
        >
          <IconComp className="h-4 w-4" style={{ color: accent }} />
        </div>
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
                    color: targetProgress.isPositive ? '#34d399' : '#fbbf24',
                  }}
                >
                  {targetProgress.isPositive ? (
                    <TrendingUp className="h-3 w-3" />
                  ) : (
                    <TrendingDown className="h-3 w-3" />
                  )}
                  {targetProgress.pct.toFixed(1)}%
                </span>
                <span className="truncate opacity-70" style={{ color: theme.mutedTextColor }}>
                  Meta: {formatValue(widget.kpiTarget, widget.numberFormat)}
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
