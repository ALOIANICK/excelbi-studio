import React, { useEffect, useMemo, useRef } from 'react';
import * as echarts from 'echarts';
import {
  CrossFilter,
  CrossFilterClick,
  DashboardTheme,
  DashboardWidget,
  WorkbookSheet,
} from '../../types/dashboard';
import {
  AGGREGATION_LABELS,
  aggregateValues,
  formatValue,
  getCrossFilterSelectedValues,
  groupAndAggregate,
  toNumeric,
} from '../../engine/dataProcessor';
import {
  computeDescriptiveStats,
  computeMovingAverage,
  computeParetoCumulative,
  computeRegression,
  detectOutliers,
  RegressionResult,
} from '../../engine/analyticsEngine';
import { resolveWidgetTarget } from './KpiCardWidget';

interface Props {
  widget: DashboardWidget;
  sheets: WorkbookSheet[];
  theme: DashboardTheme;
  crossFilters: CrossFilter[];
  onCrossFilter: (click: CrossFilterClick | null, additive?: boolean) => void;
}

function buildLegendOption(
  show: boolean,
  pos: 'bottom' | 'right' | 'top' | undefined,
  mutedColor: string,
): echarts.LegendComponentOption {
  const base: echarts.LegendComponentOption = {
    show,
    type: 'scroll',
    textStyle: { color: mutedColor, fontSize: 11 },
    pageTextStyle: { color: mutedColor, fontSize: 10 },
  };
  if (pos === 'right') {
    return { ...base, orient: 'vertical', right: 4, top: 'middle' };
  }
  if (pos === 'top') {
    return { ...base, orient: 'horizontal', top: 0, left: 'center' };
  }
  return { ...base, orient: 'horizontal', bottom: 0, left: 'center' };
}

function formatDataLabel(val: number, fmt: DashboardWidget['numberFormat']): string {
  if (fmt === 'percent' || fmt === 'integer' || fmt === 'decimal2') {
    return formatValue(val, fmt);
  }
  if (Math.abs(val) >= 10_000) {
    return formatValue(val, 'compact');
  }
  return formatValue(val, fmt);
}

export const EChartWidget: React.FC<Props> = ({
  widget,
  sheets,
  theme,
  crossFilters,
  onCrossFilter,
}) => {
  const containerRef = useRef<HTMLDivElement>(null);
  const chartRef = useRef<echarts.ECharts | null>(null);
  const multiKeyHeldRef = useRef(false);

  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.shiftKey || e.ctrlKey || e.metaKey) multiKeyHeldRef.current = true;
    };
    const onKeyUp = (e: KeyboardEvent) => {
      multiKeyHeldRef.current = Boolean(e.shiftKey || e.ctrlKey || e.metaKey);
    };
    const onBlur = () => {
      multiKeyHeldRef.current = false;
    };
    window.addEventListener('keydown', onKeyDown);
    window.addEventListener('keyup', onKeyUp);
    window.addEventListener('blur', onBlur);
    return () => {
      window.removeEventListener('keydown', onKeyDown);
      window.removeEventListener('keyup', onKeyUp);
      window.removeEventListener('blur', onBlur);
    };
  }, []);

  const sheet = useMemo(
    () =>
      sheets.find((s) => s.name === widget.sheetName) ??
      sheets.find((s) => s.integrated) ??
      sheets[0],
    [sheets, widget.sheetName],
  );

  // Campo de categoria sempre resolvido (garante que o cross-filter nunca falhe!)
  const resolvedCategoryField = useMemo(() => {
    if (widget.categoryField) return widget.categoryField;
    if (!sheet) return '';
    return (
      sheet.columns.find((c) => c.type === 'string')?.name ??
      sheet.columns[0]?.name ??
      ''
    );
  }, [widget.categoryField, sheet]);

  const { option, regressionInfo, outlierCount } = useMemo(() => {
    const palette =
      widget.style.colorPalette && widget.style.colorPalette.length > 0
        ? widget.style.colorPalette
        : theme.palette;
    const seriesColors = widget.style.seriesColors ?? {};
    const colorForKey = (key: string, idx: number) =>
      seriesColors[key] || palette[idx % palette.length];

    if (!sheet || sheet.rows.length === 0) {
      return {
        option: {
          title: {
            text: 'Sem dados para os filtros atuais',
            left: 'center',
            top: 'middle',
            textStyle: { color: theme.mutedTextColor, fontSize: 12 },
          },
        } as echarts.EChartsOption,
        regressionInfo: null as RegressionResult | null,
        outlierCount: 0,
      };
    }

    const textColor = theme.textColor;
    const mutedColor = theme.mutedTextColor;
    const gridBorder = theme.surfaceBorder;
    const legendPos = widget.style.legendPosition || 'bottom';
    const legendOpt = buildLegendOption(widget.style.showLegend, legendPos, mutedColor);

    const tooltipStyle = {
      backgroundColor:
        theme.mode === 'dark' ? 'rgba(12, 20, 36, 0.96)' : 'rgba(255,255,255,0.98)',
      borderColor: theme.surfaceBorder,
      borderWidth: 1,
      textStyle: { color: textColor, fontSize: 12 },
    };

    // 1. GAUGE
    if (widget.type === 'gauge') {
      const val = widget.valueField
        ? aggregateValues(
            sheet.rows.map((r) => r[widget.valueField!]),
            widget.aggregation,
          )
        : 0;
      const dynamicTarget = resolveWidgetTarget(widget, sheets);
      const target = dynamicTarget && dynamicTarget > 0 ? dynamicTarget : Math.max(100, val * 1.25);
      const pct = target > 0 ? (val / target) * 100 : 0;
      const formattedVal = formatValue(val, widget.numberFormat);
      const displayVal =
        formattedVal.length > 10 && widget.numberFormat === 'currency-brl'
          ? `R$ ${formatValue(val, 'compact')}`
          : formattedVal;
      const primaryColor = colorForKey(widget.valueField || 'Principal', 0);
      const secondaryColor = colorForKey('Meta', 2);

      return {
        regressionInfo: null,
        outlierCount: 0,
        option: {
          tooltip: {
            ...tooltipStyle,
            formatter: () =>
              `<b>${widget.title}</b><br/>Atual: ${formattedVal}<br/>Meta: ${formatValue(target, widget.numberFormat)} (${pct.toFixed(1)}%)`,
          },
          series: [
            {
              type: 'gauge',
              startAngle: 185,
              endAngle: -5,
              center: ['50%', '72%'],
              radius: '104%',
              min: 0,
              max: target,
              progress: {
                show: true,
                roundCap: true,
                width: 14,
                itemStyle: {
                  color: new echarts.graphic.LinearGradient(0, 0, 1, 0, [
                    { offset: 0, color: primaryColor },
                    { offset: 1, color: secondaryColor },
                  ]),
                },
              },
              pointer: { show: false },
              axisLine: {
                roundCap: true,
                lineStyle: { width: 14, color: [[1, 'rgba(148,163,184,0.18)']] },
              },
              axisTick: { show: false },
              splitLine: { show: false },
              axisLabel: { show: false },
              title: {
                show: true,
                offsetCenter: [0, '14%'],
                color: mutedColor,
                fontSize: 11,
                fontWeight: 500,
              },
              detail: {
                valueAnimation: true,
                offsetCenter: [0, '-16%'],
                fontSize: displayVal.length > 9 ? 16 : 20,
                fontWeight: 800,
                color: textColor,
                formatter: () => displayVal,
              },
              data: [{ value: val, name: `${pct.toFixed(1)}% da meta` }],
            },
          ],
        } as echarts.EChartsOption,
      };
    }

    // 2. SCATTER
    if (widget.type === 'scatter') {
      const xField =
        widget.categoryField || sheet.columns.find((c) => c.type === 'number')?.name || '';
      const yField =
        widget.valueField ||
        sheet.columns.find((c) => c.type === 'number' && c.name !== xField)?.name ||
        xField;

      const pts = sheet.rows.map((r, idx) => ({
        x: toNumeric(r[xField]),
        y: toNumeric(r[yField]),
        label: String(r[sheet.columns[0]?.name] ?? `#${idx + 1}`),
      }));

      const ys = pts.map((p) => p.y);
      const outlierFlags = widget.analytics.highlightOutliers
        ? detectOutliers(ys)
        : ys.map(() => false);
      const normalData: (number | string)[][] = [];
      const outlierData: (number | string)[][] = [];

      pts.forEach((p, idx) => {
        if (outlierFlags[idx]) outlierData.push([p.x, p.y, p.label]);
        else normalData.push([p.x, p.y, p.label]);
      });

      const series: echarts.SeriesOption[] = [
        {
          name: `${xField} × ${yField}`,
          type: 'scatter',
          data: normalData,
          symbolSize: 10,
          itemStyle: { color: colorForKey(yField, 0), opacity: 0.85 },
        },
      ];

      if (outlierData.length > 0) {
        series.push({
          name: `Outliers (${outlierData.length})`,
          type: 'effectScatter',
          data: outlierData,
          symbolSize: 12,
          rippleEffect: { scale: 2.6, brushType: 'stroke' },
          itemStyle: { color: '#f43f5e' },
        });
      }

      let reg: RegressionResult | null = null;
      if (widget.analytics.regressionType !== 'none' && pts.length >= 2) {
        reg = computeRegression(pts, widget.analytics.regressionType, 0);
        if (reg) {
          const xs = pts.map((p) => p.x);
          const minX = Math.min(...xs);
          const maxX = Math.max(...xs);
          const steps = 40;
          const curvePts: [number, number][] = [];
          const upperPts: [number, number][] = [];
          const lowerPts: [number, number][] = [];

          for (let i = 0; i <= steps; i++) {
            const x = minX + ((maxX - minX) * i) / steps;
            const y = reg.predict(x);
            if (Number.isFinite(y)) {
              curvePts.push([x, y]);
              const margin = 1.96 * reg.stdError;
              upperPts.push([x, y + margin]);
              lowerPts.push([x, y - margin]);
            }
          }

          if (widget.analytics.showConfidenceBand) {
            series.push({
              name: 'IC 95% Superior',
              type: 'line',
              data: upperPts,
              showSymbol: false,
              lineStyle: { width: 1, type: 'dotted', color: 'rgba(245, 158, 11, 0.5)' },
            });
            series.push({
              name: 'IC 95% Inferior',
              type: 'line',
              data: lowerPts,
              showSymbol: false,
              lineStyle: { width: 1, type: 'dotted', color: 'rgba(245, 158, 11, 0.5)' },
            });
          }

          series.push({
            name: reg.label,
            type: 'line',
            data: curvePts,
            smooth: true,
            showSymbol: false,
            lineStyle: { width: 2.8, color: '#f59e0b' },
            itemStyle: { color: '#f59e0b' },
          });
        }
      }

      return {
        regressionInfo: reg,
        outlierCount: outlierData.length,
        option: {
          color: palette,
          tooltip: {
            ...tooltipStyle,
            trigger: 'item',
            formatter: (params: unknown) => {
              const p = params as { seriesName: string; value: number[] };
              if (!Array.isArray(p.value)) return p.seriesName;
              return `<b>${p.seriesName}</b><br/>${xField}: ${formatValue(p.value[0], 'auto')}<br/>${yField}: ${formatValue(p.value[1], widget.numberFormat)}`;
            },
          },
          legend: legendOpt,
          grid: {
            top: legendPos === 'top' && widget.style.showLegend ? 32 : 18,
            right: legendPos === 'right' && widget.style.showLegend ? 115 : 20,
            bottom: legendPos === 'bottom' && widget.style.showLegend ? 38 : 22,
            left: 62,
          },
          xAxis: {
            type: 'value',
            name: xField,
            nameLocation: 'middle',
            nameGap: 22,
            nameTextStyle: { color: mutedColor, fontSize: 11 },
            axisLabel: { color: mutedColor, fontSize: 11 },
            splitLine: { show: widget.style.showGridLines, lineStyle: { color: gridBorder } },
          },
          yAxis: {
            type: 'value',
            axisLabel: {
              color: mutedColor,
              fontSize: 11,
              formatter: (v: number) => formatValue(v, 'compact'),
            },
            splitLine: { show: widget.style.showGridLines, lineStyle: { color: gridBorder } },
          },
          series,
        } as echarts.EChartsOption,
      };
    }

    // 3. GROUPED CHARTS
    const catField = resolvedCategoryField;
    const valField =
      widget.valueField ||
      sheet.columns.find((c) => c.type === 'number')?.name ||
      sheet.columns[1]?.name ||
      catField;

    const grouped = groupAndAggregate(
      sheet.rows,
      catField,
      valField,
      widget.aggregation,
      widget.secondaryValueField,
      widget.secondaryAggregation || 'avg',
      widget.sortBy,
      widget.topN,
      widget.sortByField,
      Boolean(widget.reverseOrder),
    );

    const labels = grouped.map((g) => g.label);
    const values = grouped.map((g) => g.value);
    const grandSum = values.reduce((s, v) => s + Math.max(0, v), 0) || 1;
    const selectedCrossValues = getCrossFilterSelectedValues(crossFilters, sheet.name, catField);
    const hasCrossOnCat = selectedCrossValues.size > 0;

    // PIE / DONUT (com rótulos ricos + Total central no Donut + destaque de seleção cross-filter!)
    if (widget.type === 'pie' || widget.type === 'donut') {
      const labelMode = widget.style.dataLabelMode || 'value-percent';
      const labelPos = widget.style.dataLabelPosition || 'outside';
      const showDonutTotal =
        widget.type === 'donut' && widget.style.showDonutCenterTotal !== false;
      const centerX = legendPos === 'right' && widget.style.showLegend ? '38%' : '50%';
      const centerY =
        legendPos === 'top' && widget.style.showLegend
          ? '56%'
          : legendPos === 'bottom' && widget.style.showLegend
            ? '44%'
            : '50%';

      const pieRadius =
        widget.type === 'donut'
          ? widget.style.showDataLabels && labelPos === 'outside'
            ? ['44%', '66%']
            : ['48%', '74%']
          : widget.style.showDataLabels && labelPos === 'outside'
            ? '64%'
            : '74%';

      const pieLabelFormatter = (p: unknown) => {
        const item = p as { name: string; value: number; percent: number };
        const fVal = formatDataLabel(item.value, widget.numberFormat);
        const pctStr = `${item.percent.toFixed(1).replace('.', ',')}%`;
        switch (labelMode) {
          case 'value':
            return fVal;
          case 'percent':
            return pctStr;
          case 'name-percent':
            return `${item.name}: ${pctStr}`;
          case 'name-value-percent':
            return `${item.name}\n${fVal} (${pctStr})`;
          case 'value-percent':
          default:
            return `${fVal} (${pctStr})`;
        }
      };

      const totalDisplay = formatDataLabel(grandSum, widget.numberFormat);

      return {
        regressionInfo: null,
        outlierCount: 0,
        option: {
          color: palette,
          title: showDonutTotal
            ? {
                text: totalDisplay,
                subtext: 'Total',
                left: centerX,
                top: centerY,
                textAlign: 'center',
                textVerticalAlign: 'middle',
                itemGap: 2,
                textStyle: {
                  color: textColor,
                  fontSize: totalDisplay.length > 9 ? 14 : 18,
                  fontWeight: 800,
                },
                subtextStyle: {
                  color: mutedColor,
                  fontSize: 10,
                  fontWeight: 500,
                },
              }
            : undefined,
          tooltip: {
            ...tooltipStyle,
            trigger: 'item',
            formatter: (p: unknown) => {
              const item = p as { name: string; value: number; percent: number };
              return `<b>${item.name}</b><br/>${valField}: <strong>${formatValue(item.value, widget.numberFormat)}</strong> (${item.percent}%)<br/><span style="opacity:0.65;font-size:10px">Clique para filtrar • Shift+clique para combinar</span>`;
            },
          },
          legend: legendOpt,
          series: [
            {
              type: 'pie',
              radius: pieRadius,
              center: [centerX, centerY],
              avoidLabelOverlap: true,
              selectedMode: false,
              itemStyle: {
                borderRadius: 6,
                borderColor: theme.mode === 'dark' ? '#0b1320' : '#ffffff',
                borderWidth: 2,
              },
              label: {
                show: widget.style.showDataLabels,
                position: labelPos,
                color: labelPos === 'inside' ? '#ffffff' : textColor,
                fontSize: 11,
                fontWeight: labelPos === 'inside' ? 700 : 500,
                formatter: pieLabelFormatter,
              },
              labelLine: {
                show: widget.style.showDataLabels && labelPos === 'outside',
                length: 10,
                length2: 10,
                smooth: 0.2,
              },
              data: grouped.map((g, idx) => {
                const isSelectedSlice = hasCrossOnCat && selectedCrossValues.has(g.label);
                const isDimmed = hasCrossOnCat && !selectedCrossValues.has(g.label);
                return {
                  name: g.label,
                  value: g.value,
                  selected: isSelectedSlice,
                  itemStyle: {
                    color: colorForKey(g.label, idx),
                    opacity: isDimmed ? 0.3 : 1,
                    shadowBlur: isSelectedSlice ? 14 : 0,
                    shadowColor: isSelectedSlice ? colorForKey(g.label, idx) : 'transparent',
                  },
                };
              }),
            },
          ],
        } as echarts.EChartsOption,
      };
    }

    // FUNNEL
    if (widget.type === 'funnel') {
      return {
        regressionInfo: null,
        outlierCount: 0,
        option: {
          color: palette,
          tooltip: {
            ...tooltipStyle,
            trigger: 'item',
            formatter: (p: unknown) => {
              const item = p as { name: string; value: number };
              const pct = ((item.value / grandSum) * 100).toFixed(1);
              return `<b>${item.name}</b><br/>${formatValue(item.value, widget.numberFormat)} (${pct}%)`;
            },
          },
          legend: legendOpt,
          series: [
            {
              type: 'funnel',
              left: '8%',
              right: '8%',
              top: legendPos === 'top' && widget.style.showLegend ? 32 : 12,
              bottom: legendPos === 'bottom' && widget.style.showLegend ? 36 : 12,
              sort: 'descending',
              gap: 4,
              label: {
                show: widget.style.showDataLabels !== false,
                position: 'inside',
                color: '#fff',
                fontSize: 11,
                fontWeight: 600,
                formatter: (p: unknown) => {
                  const item = p as { name: string; value: number };
                  const pct = ((item.value / grandSum) * 100).toFixed(0);
                  return `${item.name} — ${formatDataLabel(item.value, widget.numberFormat)} (${pct}%)`;
                },
              },
              data: grouped.map((g, idx) => ({
                name: g.label,
                value: g.value,
                itemStyle: {
                  color: colorForKey(g.label, idx),
                  opacity: hasCrossOnCat && !selectedCrossValues.has(g.label) ? 0.32 : 1,
                },
              })),
            },
          ],
        } as echarts.EChartsOption,
      };
    }

    // TREEMAP
    if (widget.type === 'treemap') {
      return {
        regressionInfo: null,
        outlierCount: 0,
        option: {
          color: palette,
          tooltip: {
            ...tooltipStyle,
            formatter: (p: unknown) => {
              const item = p as { name: string; value: number };
              const pct = ((item.value / grandSum) * 100).toFixed(1);
              return `<b>${item.name}</b><br/>${formatValue(item.value, widget.numberFormat)} (${pct}%)`;
            },
          },
          series: [
            {
              type: 'treemap',
              roam: false,
              nodeClick: false,
              breadcrumb: { show: false },
              itemStyle: { borderRadius: 6, gapWidth: 3 },
              label: {
                show: true,
                color: '#fff',
                fontWeight: 600,
                formatter: (p: unknown) => {
                  const item = p as { name: string; value: number };
                  const pct = ((item.value / grandSum) * 100).toFixed(1);
                  return widget.style.showDataLabels
                    ? `${item.name}\n${formatDataLabel(item.value, widget.numberFormat)} (${pct}%)`
                    : item.name;
                },
              },
              data: grouped.map((g, idx) => ({
                name: g.label,
                value: g.value,
                itemStyle: {
                  color: colorForKey(g.label, idx),
                  opacity: hasCrossOnCat && !selectedCrossValues.has(g.label) ? 0.32 : 1,
                },
              })),
            },
          ],
        } as echarts.EChartsOption,
      };
    }

    // RADAR
    if (widget.type === 'radar') {
      const maxVal = Math.max(...values, 1) * 1.15;
      const radarColor = colorForKey(valField, 0);
      return {
        regressionInfo: null,
        outlierCount: 0,
        option: {
          color: [radarColor, ...palette],
          tooltip: tooltipStyle,
          radar: {
            indicator: labels.map((l) => ({ name: l, max: maxVal })),
            axisName: { color: mutedColor, fontSize: 11 },
            splitArea: { areaStyle: { color: ['rgba(99,102,241,0.03)', 'rgba(99,102,241,0.07)'] } },
            splitLine: { lineStyle: { color: gridBorder } },
          },
          series: [
            {
              type: 'radar',
              data: [
                {
                  value: values,
                  name: valField,
                  areaStyle: { opacity: 0.25, color: radarColor },
                  lineStyle: { color: radarColor, width: 2.2 },
                  itemStyle: { color: radarColor },
                },
              ],
            },
          ],
        } as echarts.EChartsOption,
      };
    }

    // CARTESIAN CHARTS: bar, horizontalBar, line, area, combo
    const isHoriz = widget.type === 'horizontalBar';
    const isLine = widget.type === 'line' || widget.type === 'area';
    const hasMultiSeries =
      Boolean(widget.seriesField) &&
      widget.seriesField !== catField &&
      widget.type !== 'combo';

    // 4A. MULTI-SERIES (Quebra por Legenda / Empilhado ou Agrupado estilo Power BI!)
    if (hasMultiSeries && widget.seriesField) {
      const sField = widget.seriesField;
      const seriesKeys = Array.from(
        new Set(sheet.rows.map((r) => String(r[sField] ?? '(Vazio)'))),
      ).slice(0, 12);

      const multiSeries: echarts.SeriesOption[] = seriesKeys.map((sKey, sIdx) => {
        const sColor = colorForKey(sKey, sIdx);
        const sData = labels.map((catLabel) => {
          const subset = sheet.rows.filter(
            (r) =>
              String(r[catField] ?? '(Vazio)') === catLabel &&
              String(r[sField] ?? '(Vazio)') === sKey,
          );
          const v = subset.length
            ? aggregateValues(
                subset.map((r) => r[valField]),
                widget.aggregation,
              )
            : 0;
          const dimmed = hasCrossOnCat && !selectedCrossValues.has(catLabel);
          return {
            value: v,
            itemStyle: {
              color: sColor,
              opacity: dimmed ? 0.32 : 1,
              borderRadius: isLine || widget.style.stacked ? 0 : isHoriz ? [0, 5, 5, 0] : [5, 5, 0, 0],
            },
          };
        });

        return {
          name: sKey,
          type: isLine ? 'line' : 'bar',
          stack: widget.style.stacked ? 'total' : undefined,
          smooth: widget.style.smoothLine,
          barMaxWidth: 38,
          data: sData,
          areaStyle: widget.type === 'area' ? { opacity: 0.25 } : undefined,
          lineStyle: isLine ? { color: sColor, width: 2.2 } : undefined,
          itemStyle: { color: sColor },
          label: {
            show: widget.style.showDataLabels,
            position: widget.style.stacked ? 'inside' : isHoriz ? 'right' : 'top',
            color: widget.style.stacked ? '#ffffff' : mutedColor,
            fontSize: 10,
            formatter: (p: unknown) => {
              const v = (p as { value: number }).value;
              return v ? formatDataLabel(v, widget.numberFormat) : '';
            },
          },
        };
      });

      const needsRotate = !isHoriz && labels.length > 7;
      return {
        regressionInfo: null,
        outlierCount: 0,
        option: {
          color: palette,
          tooltip: {
            ...tooltipStyle,
            trigger: 'axis',
            axisPointer: { type: isLine ? 'line' : 'shadow' },
          },
          legend: legendOpt,
          grid: {
            top: legendPos === 'top' && widget.style.showLegend ? 34 : 16,
            right: legendPos === 'right' && widget.style.showLegend ? 115 : 18,
            bottom:
              (legendPos === 'bottom' && widget.style.showLegend ? 38 : 20) +
              (needsRotate ? 22 : 0),
            left: isHoriz ? 96 : 58,
          },
          xAxis: isHoriz
            ? {
                type: 'value',
                axisLabel: {
                  color: mutedColor,
                  fontSize: 11,
                  formatter: (v: number) => formatValue(v, 'compact'),
                },
                splitLine: { show: widget.style.showGridLines, lineStyle: { color: gridBorder } },
              }
            : {
                type: 'category',
                data: labels,
                axisLabel: {
                  color: mutedColor,
                  fontSize: 11,
                  rotate: needsRotate ? 28 : 0,
                },
                axisLine: { lineStyle: { color: gridBorder } },
              },
          yAxis: isHoriz
            ? {
                type: 'category',
                data: labels,
                axisLabel: { color: mutedColor, fontSize: 11 },
                axisLine: { lineStyle: { color: gridBorder } },
              }
            : {
                type: 'value',
                axisLabel: {
                  color: mutedColor,
                  fontSize: 11,
                  formatter: (v: number) => formatValue(v, 'compact'),
                },
                splitLine: { show: widget.style.showGridLines, lineStyle: { color: gridBorder } },
              },
          series: multiSeries,
        } as echarts.EChartsOption,
      };
    }

    // 4B. SINGLE SERIES + FULL ANALYTICS OVERLAYS
    const stats = computeDescriptiveStats(values);
    const outliers = widget.analytics.highlightOutliers
      ? detectOutliers(values)
      : values.map(() => false);
    const outCount = outliers.filter(Boolean).length;

    let reg: RegressionResult | null = null;
    const extendedLabels = [...labels];
    if (!isHoriz && widget.analytics.regressionType !== 'none' && values.length >= 2) {
      reg = computeRegression(
        values.map((y, idx) => ({ x: idx + 1, y, label: labels[idx] })),
        widget.analytics.regressionType,
        widget.analytics.forecastPeriods,
      );
      if (reg && reg.forecastPoints.length > 0) {
        reg.forecastPoints.forEach((_, idx) => extendedLabels.push(`Prev +${idx + 1}`));
      }
    }

    const mainSeriesColor = colorForKey(valField, 0);
    const paddedMainData = values.map((v, idx) => {
      const label = labels[idx];
      const dimmed = hasCrossOnCat && !selectedCrossValues.has(label);
      const isOutlier = outliers[idx];
      const barColor = isOutlier ? '#f43f5e' : seriesColors[label] || mainSeriesColor;
      return {
        value: v,
        itemStyle: {
          color: barColor,
          opacity: dimmed ? 0.32 : 1,
          borderRadius: isLine ? 0 : isHoriz ? [0, 6, 6, 0] : [6, 6, 0, 0],
        },
      };
    });

    const forecastPad = reg ? reg.forecastPoints.length : 0;
    const mainDataWithForecast = [...paddedMainData, ...Array(forecastPad).fill(null)];

    let resolvedAnalyticsTarget: number | undefined = undefined;
    const tMode =
      widget.analytics.targetMode ??
      (widget.analytics.targetField
        ? 'field'
        : widget.analytics.targetValue !== undefined
          ? 'fixed'
          : 'none');
    if (tMode === 'field' && widget.analytics.targetField) {
      const tSheet =
        sheets.find((s) => s.name === (widget.analytics.targetSheet || widget.sheetName)) ?? sheet;
      if (tSheet && tSheet.rows.length > 0) {
        resolvedAnalyticsTarget = aggregateValues(
          tSheet.rows.map((r) => r[widget.analytics.targetField!]),
          widget.analytics.targetAggregation || 'avg',
        );
      }
    } else if (tMode === 'fixed' && widget.analytics.targetValue !== undefined) {
      resolvedAnalyticsTarget = widget.analytics.targetValue;
    }

    const markLineData: Record<string, unknown>[] = [];
    if (widget.analytics.showAverageLine && !isHoriz) {
      markLineData.push({
        yAxis: stats.mean,
        name: 'Média',
        lineStyle: { color: '#38bdf8', type: 'dashed', width: 1.5 },
        label: {
          formatter: `Média: ${formatValue(stats.mean, 'compact')}`,
          color: '#38bdf8',
          fontSize: 10,
        },
      });
    }
    if (widget.analytics.showMedianLine && !isHoriz) {
      markLineData.push({
        yAxis: stats.median,
        name: 'Mediana',
        lineStyle: { color: '#a855f7', type: 'dotted', width: 1.5 },
        label: {
          formatter: `Mediana: ${formatValue(stats.median, 'compact')}`,
          color: '#a855f7',
          fontSize: 10,
        },
      });
    }
    if (
      resolvedAnalyticsTarget !== undefined &&
      Number.isFinite(resolvedAnalyticsTarget) &&
      !isHoriz
    ) {
      const tLabel = widget.analytics.targetLabel || widget.analytics.targetField || 'Meta';
      markLineData.push({
        yAxis: resolvedAnalyticsTarget,
        name: tLabel,
        lineStyle: { color: '#10b981', type: 'solid', width: 2 },
        label: {
          formatter: `${tLabel}: ${formatValue(resolvedAnalyticsTarget, 'compact')}`,
          color: '#10b981',
          fontSize: 10,
        },
      });
    }

    const markAreaData: unknown[] = [];
    if (widget.analytics.showStdDevBand && !isHoriz && stats.stdDev > 0) {
      markAreaData.push([
        {
          yAxis: Math.max(0, stats.mean - stats.stdDev),
          itemStyle: { color: 'rgba(99, 102, 241, 0.09)' },
          label: {
            show: true,
            position: 'insideTopRight',
            formatter: 'Banda ±1σ',
            color: mutedColor,
            fontSize: 10,
          },
        },
        { yAxis: stats.mean + stats.stdDev },
      ]);
    }

    const series: echarts.SeriesOption[] = [
      {
        name: valField,
        type: isLine ? 'line' : 'bar',
        smooth: widget.style.smoothLine,
        barMaxWidth: 42,
        symbolSize: 7,
        lineStyle: isLine ? { color: mainSeriesColor, width: 2.5 } : undefined,
        itemStyle: { color: mainSeriesColor },
        data: mainDataWithForecast,
        areaStyle:
          widget.type === 'area'
            ? {
                color: new echarts.graphic.LinearGradient(0, 0, 0, 1, [
                  { offset: 0, color: `${mainSeriesColor}66` },
                  { offset: 1, color: `${mainSeriesColor}05` },
                ]),
              }
            : undefined,
        label: {
          show: widget.style.showDataLabels,
          position: isHoriz ? 'right' : 'top',
          color: textColor,
          fontSize: 10,
          fontWeight: 600,
          formatter: (p: unknown) => {
            const val = (p as { value: number }).value;
            if (val === null || val === undefined) return '';
            const lblMode = widget.style.dataLabelMode || 'value';
            const pctStr = `${((val / grandSum) * 100).toFixed(1).replace('.', ',')}%`;
            if (lblMode === 'percent') return pctStr;
            if (lblMode === 'value-percent') {
              return `${formatDataLabel(val, widget.numberFormat)} (${pctStr})`;
            }
            return formatDataLabel(val, widget.numberFormat);
          },
        },
        markLine:
          markLineData.length > 0 ? { symbol: 'none', data: markLineData as never } : undefined,
        markArea:
          markAreaData.length > 0 ? { silent: true, data: markAreaData as never } : undefined,
      },
    ];

    const useParetoRightAxis = !isHoriz && widget.analytics.showParetoLine;
    const useComboRightAxis =
      !isHoriz &&
      !useParetoRightAxis &&
      widget.type === 'combo' &&
      Boolean(widget.secondaryValueField) &&
      widget.secondaryYAxis !== false;

    const secAgg = widget.secondaryAggregation || 'avg';
    const secFormat = widget.secondaryNumberFormat || widget.numberFormat;
    const secSeriesName = widget.secondaryValueField
      ? `${widget.secondaryValueField} (${AGGREGATION_LABELS[secAgg] || secAgg})`
      : '';
    const secColor = widget.secondaryValueField
      ? colorForKey(widget.secondaryValueField, 1)
      : '#009fe3';

    if (widget.type === 'combo' && widget.secondaryValueField) {
      series.push({
        name: secSeriesName,
        type: 'line',
        yAxisIndex: useComboRightAxis ? 1 : 0,
        smooth: widget.style.smoothLine,
        symbolSize: 7,
        data: [...grouped.map((g) => g.secondaryValue ?? 0), ...Array(forecastPad).fill(null)],
        lineStyle: { width: 2.6, color: secColor },
        itemStyle: { color: secColor },
        label: {
          show: widget.style.showDataLabels,
          position: 'top',
          distance: 10,
          color: secColor,
          fontSize: 10,
          fontWeight: 700,
          backgroundColor: theme.mode === 'dark' ? 'rgba(9,13,22,0.75)' : 'rgba(255,255,255,0.85)',
          padding: [1, 4],
          borderRadius: 4,
          formatter: (p: unknown) => {
            const val = (p as { value: number }).value;
            if (val === null || val === undefined) return '';
            return formatDataLabel(val, secFormat);
          },
        },
      });
    }

    if (!isHoriz && widget.analytics.movingAveragePeriod >= 2) {
      const ma = computeMovingAverage(values, widget.analytics.movingAveragePeriod);
      series.push({
        name: `Média Móvel (${widget.analytics.movingAveragePeriod}p)`,
        type: 'line',
        smooth: true,
        showSymbol: false,
        data: [...ma, ...Array(forecastPad).fill(null)],
        lineStyle: { color: '#22d3ee', width: 2.2 },
        itemStyle: { color: '#22d3ee' },
      });
    }

    if (reg && !isHoriz) {
      const regValues = reg.predictedPoints.map((p) => Number(p.y.toFixed(2)));
      const forecastValues = reg.forecastPoints.map((p) => Number(p.y.toFixed(2)));

      if (widget.analytics.showConfidenceBand) {
        const allUpper = [
          ...reg.predictedPoints.map((p) => Number(p.upper.toFixed(2))),
          ...reg.forecastPoints.map((p) => Number(p.upper.toFixed(2))),
        ];
        const allLower = [
          ...reg.predictedPoints.map((p) => Number(Math.max(0, p.lower).toFixed(2))),
          ...reg.forecastPoints.map((p) => Number(Math.max(0, p.lower).toFixed(2))),
        ];
        series.push({
          name: 'IC 95% (Limite Sup.)',
          type: 'line',
          smooth: true,
          showSymbol: false,
          data: allUpper,
          lineStyle: { color: 'rgba(245, 158, 11, 0.4)', width: 1, type: 'dotted' },
        });
        series.push({
          name: 'IC 95% (Limite Inf.)',
          type: 'line',
          smooth: true,
          showSymbol: false,
          data: allLower,
          lineStyle: { color: 'rgba(245, 158, 11, 0.4)', width: 1, type: 'dotted' },
        });
      }

      series.push({
        name: reg.label,
        type: 'line',
        smooth: true,
        showSymbol: false,
        data: [...regValues, ...Array(forecastPad).fill(null)],
        lineStyle: { color: '#f59e0b', width: 2.4, type: 'dashed' },
        itemStyle: { color: '#f59e0b' },
      });

      if (forecastValues.length > 0) {
        const lastReg = regValues[regValues.length - 1];
        series.push({
          name: `Previsão (${forecastValues.length}p)`,
          type: 'line',
          smooth: true,
          symbolSize: 7,
          data: [
            ...Array(Math.max(0, regValues.length - 1)).fill(null),
            lastReg,
            ...forecastValues,
          ],
          lineStyle: { color: '#10b981', width: 2.6, type: 'dashed' },
          itemStyle: { color: '#10b981' },
        });
      }
    }

    const useRightYAxis = useParetoRightAxis || useComboRightAxis;
    if (useParetoRightAxis) {
      const pareto = computeParetoCumulative(values);
      series.push({
        name: 'Acumulado Pareto (%)',
        type: 'line',
        yAxisIndex: 1,
        smooth: true,
        symbolSize: 6,
        data: [...pareto, ...Array(forecastPad).fill(null)],
        lineStyle: { color: '#f59e0b', width: 2.4 },
        itemStyle: { color: '#f59e0b' },
        markLine: {
          symbol: 'none',
          data: [
            {
              yAxis: 80,
              lineStyle: { color: '#f43f5e', type: 'dashed', width: 1.2 },
              label: { formatter: '80%', color: '#f43f5e', fontSize: 10 },
            },
          ],
        },
      });
    }

    const formatAxisTick = (v: number, fmt: DashboardWidget['numberFormat']) =>
      fmt === 'percent' || fmt === 'integer'
        ? formatValue(v, fmt)
        : formatValue(v, 'compact');

    const yAxes: echarts.YAXisComponentOption[] = isHoriz
      ? [
          {
            type: 'category',
            data: labels,
            axisLabel: { color: mutedColor, fontSize: 11 },
            axisLine: { lineStyle: { color: gridBorder } },
          },
        ]
      : [
          {
            type: 'value',
            axisLabel: {
              color: mutedColor,
              fontSize: 11,
              formatter: (v: number) => formatAxisTick(v, widget.numberFormat),
            },
            splitLine: { show: widget.style.showGridLines, lineStyle: { color: gridBorder } },
          },
        ];

    if (useParetoRightAxis) {
      yAxes.push({
        type: 'value',
        min: 0,
        max: 100,
        axisLabel: { color: '#f59e0b', fontSize: 10, formatter: '{value}%' },
        splitLine: { show: false },
      });
    } else if (useComboRightAxis) {
      yAxes.push({
        type: 'value',
        axisLabel: {
          color: secColor,
          fontSize: 10,
          formatter: (v: number) => formatAxisTick(v, secFormat),
        },
        splitLine: { show: false },
      });
    }

    const needsRotate = !isHoriz && extendedLabels.length > 7;

    return {
      regressionInfo: reg,
      outlierCount: outCount,
      option: {
        color: palette,
        tooltip: {
          ...tooltipStyle,
          trigger: 'axis',
          axisPointer: { type: isLine ? 'line' : 'shadow' },
          formatter: (params: unknown) => {
            const arr = Array.isArray(params) ? params : [params];
            const first = arr[0] as { axisValueLabel?: string; value?: number } | undefined;
            if (!first) return '';
            const lines = [`<b>${first.axisValueLabel || ''}</b>`];
            for (const item of arr as {
              marker: string;
              seriesName: string;
              value: number | null;
            }[]) {
              if (item.value === null || item.value === undefined) continue;
              const isParetoSeries = item.seriesName.includes('Pareto');
              const isSecondarySeries = Boolean(secSeriesName) && item.seriesName === secSeriesName;
              const formatted = isParetoSeries
                ? `${item.value}%`
                : isSecondarySeries
                  ? formatValue(item.value, secFormat)
                  : formatValue(item.value, widget.numberFormat);
              const share =
                !isParetoSeries && !isSecondarySeries && item.seriesName === valField
                  ? ` <span style="opacity:0.7">(${((item.value / grandSum) * 100).toFixed(1)}%)</span>`
                  : '';
              lines.push(`${item.marker} ${item.seriesName}: <strong>${formatted}</strong>${share}`);
            }
            return lines.join('<br/>');
          },
        },
        legend: legendOpt,
        grid: {
          top: legendPos === 'top' && widget.style.showLegend ? 34 : 18,
          right: useRightYAxis
            ? 56
            : legendPos === 'right' && widget.style.showLegend
              ? 115
              : 18,
          bottom:
            (legendPos === 'bottom' && widget.style.showLegend ? 40 : 20) +
            (needsRotate ? 38 : 0),
          left: isHoriz ? 96 : 58,
        },
        xAxis: isHoriz
          ? {
              type: 'value',
              axisLabel: {
                color: mutedColor,
                fontSize: 11,
                formatter: (v: number) => formatValue(v, 'compact'),
              },
              splitLine: { show: widget.style.showGridLines, lineStyle: { color: gridBorder } },
            }
          : {
              type: 'category',
              data: extendedLabels,
              axisLabel: {
                color: mutedColor,
                fontSize: 11,
                rotate: needsRotate ? 28 : 0,
                formatter: (v: string) => (v.length > 16 ? `${v.slice(0, 15)}…` : v),
              },
              axisLine: { lineStyle: { color: gridBorder } },
            },
        yAxis: yAxes,
        series,
      } as echarts.EChartsOption,
    };
  }, [widget, sheet, sheets, theme, crossFilters, resolvedCategoryField]);

  useEffect(() => {
    if (!containerRef.current) return;
    if (!chartRef.current) {
      chartRef.current = echarts.init(containerRef.current);
    }
    const chart = chartRef.current;
    chart.setOption(option, true);

    chart.off('click');
    chart.on(
      'click',
      (params: {
        name?: string;
        event?: { event?: { shiftKey?: boolean; ctrlKey?: boolean; metaKey?: boolean } };
      }) => {
        if (
          !params.name ||
          !resolvedCategoryField ||
          !sheet ||
          widget.type === 'scatter' ||
          widget.type === 'gauge'
        ) {
          return;
        }
        if (params.name.startsWith('Prev +')) return;
        const domEv = params.event?.event;
        const additive = Boolean(
          domEv?.shiftKey || domEv?.ctrlKey || domEv?.metaKey || multiKeyHeldRef.current,
        );
        onCrossFilter(
          {
            sourceWidgetId: widget.id,
            sheetName: sheet.name,
            field: resolvedCategoryField,
            value: params.name,
          },
          additive,
        );
      },
    );

    const ro = new ResizeObserver(() => {
      chart.resize();
    });
    ro.observe(containerRef.current);

    return () => {
      ro.disconnect();
    };
  }, [option, widget.id, resolvedCategoryField, widget.type, sheet, onCrossFilter]);

  useEffect(() => {
    return () => {
      chartRef.current?.dispose();
      chartRef.current = null;
    };
  }, []);

  return (
    <div className="relative flex h-full w-full flex-col">
      {(regressionInfo && (widget.analytics.showEquation || widget.analytics.showR2)) ||
      outlierCount > 0 ? (
        <div className="mb-1.5 flex flex-wrap items-center gap-1.5 text-[10px]">
          {regressionInfo && (
            <span className="inline-flex items-center gap-1.5 rounded-full border border-amber-500/35 bg-amber-500/12 px-2 py-0.5 font-medium text-amber-300">
              <span>{regressionInfo.label}</span>
              {widget.analytics.showEquation && (
                <span className="font-mono text-[10px] opacity-95">{regressionInfo.equation}</span>
              )}
              {widget.analytics.showR2 && (
                <span className="rounded bg-amber-500/25 px-1 font-bold">
                  R² = {(regressionInfo.r2 * 100).toFixed(1)}%
                </span>
              )}
              {regressionInfo.pearsonR !== undefined && (
                <span className="opacity-80">r = {regressionInfo.pearsonR.toFixed(2)}</span>
              )}
            </span>
          )}
          {outlierCount > 0 && (
            <span className="inline-flex items-center rounded-full border border-rose-500/40 bg-rose-500/15 px-2 py-0.5 font-semibold text-rose-300">
              ⚠ {outlierCount} outlier(s)
            </span>
          )}
        </div>
      ) : null}
      <div ref={containerRef} className="min-h-0 flex-1 w-full cursor-pointer" />
    </div>
  );
};
