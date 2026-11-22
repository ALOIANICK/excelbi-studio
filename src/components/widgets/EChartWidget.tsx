import React, { useEffect, useMemo, useRef } from 'react';
import * as echarts from 'echarts';
import {
  CrossFilter,
  DashboardTheme,
  DashboardWidget,
  WorkbookSheet,
} from '../../types/dashboard';
import {
  aggregateValues,
  formatValue,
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
  crossFilter: CrossFilter | null;
  onCrossFilter: (cf: CrossFilter | null) => void;
}

export const EChartWidget: React.FC<Props> = ({
  widget,
  sheets,
  theme,
  crossFilter,
  onCrossFilter,
}) => {
  const containerRef = useRef<HTMLDivElement>(null);
  const chartRef = useRef<echarts.ECharts | null>(null);

  const sheet = useMemo(
    () => sheets.find((s) => s.name === widget.sheetName) ?? sheets.find((s) => s.integrated) ?? sheets[0],
    [sheets, widget.sheetName],
  );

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
            text: 'Sem dados filtrados',
            left: 'center',
            top: 'middle',
            textStyle: { color: theme.mutedTextColor, fontSize: 13 },
          },
        } as echarts.EChartsOption,
        regressionInfo: null as RegressionResult | null,
        outlierCount: 0,
      };
    }

    const textColor = theme.textColor;
    const mutedColor = theme.mutedTextColor;
    const gridBorder = theme.surfaceBorder;
    const tooltipStyle = {
      backgroundColor: theme.mode === 'dark' ? 'rgba(15, 23, 42, 0.96)' : 'rgba(255,255,255,0.97)',
      borderColor: theme.surfaceBorder,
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

    // 2. SCATTER (X vs Y com Regressão, Banda de Confiança e Outliers)
    if (widget.type === 'scatter') {
      const xField = widget.categoryField || sheet.columns.find((c) => c.type === 'number')?.name || '';
      const yField = widget.valueField || sheet.columns.find((c) => c.type === 'number' && c.name !== xField)?.name || xField;

      const pts = sheet.rows.map((r, idx) => ({
        x: toNumeric(r[xField]),
        y: toNumeric(r[yField]),
        label: String(r[sheet.columns[0]?.name] ?? `#${idx + 1}`),
      }));

      const ys = pts.map((p) => p.y);
      const outlierFlags = widget.analytics.highlightOutliers ? detectOutliers(ys) : ys.map(() => false);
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
          legend: {
            show: widget.style.showLegend,
            bottom: 0,
            textStyle: { color: mutedColor, fontSize: 11 },
          },
          grid: { top: 20, right: 20, bottom: widget.style.showLegend ? 38 : 22, left: 62 },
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
    const catField = widget.categoryField || sheet.columns[0]?.name || '';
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
      widget.secondaryAggregation,
      widget.sortBy,
      widget.topN,
    );

    const labels = grouped.map((g) => g.label);
    const values = grouped.map((g) => g.value);

    // PIE / DONUT
    if (widget.type === 'pie' || widget.type === 'donut') {
      return {
        regressionInfo: null,
        outlierCount: 0,
        option: {
          color: palette,
          tooltip: {
            ...tooltipStyle,
            trigger: 'item',
            formatter: (p: unknown) => {
              const item = p as { name: string; value: number; percent: number };
              return `<b>${item.name}</b><br/>${formatValue(item.value, widget.numberFormat)} (${item.percent}%)`;
            },
          },
          legend: {
            show: widget.style.showLegend,
            bottom: 0,
            textStyle: { color: mutedColor, fontSize: 11 },
          },
          series: [
            {
              type: 'pie',
              radius: widget.type === 'donut' ? ['46%', '72%'] : '70%',
              center: ['50%', widget.style.showLegend ? '45%' : '50%'],
              itemStyle: { borderRadius: 6, borderColor: 'transparent', borderWidth: 2 },
              label: {
                show: widget.style.showDataLabels,
                color: textColor,
                fontSize: 11,
                formatter: '{b}: {d}%',
              },
              data: grouped.map((g, idx) => ({
                name: g.label,
                value: g.value,
                itemStyle: {
                  color: colorForKey(g.label, idx),
                  opacity:
                    crossFilter && crossFilter.field === catField && crossFilter.value !== g.label
                      ? 0.35
                      : 1,
                },
              })),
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
              return `<b>${item.name}</b><br/>${formatValue(item.value, widget.numberFormat)}`;
            },
          },
          series: [
            {
              type: 'funnel',
              left: '8%',
              right: '8%',
              top: 12,
              bottom: 12,
              sort: 'descending',
              gap: 4,
              label: {
                show: true,
                position: 'inside',
                color: '#fff',
                fontSize: 11,
                formatter: (p: unknown) => {
                  const item = p as { name: string; value: number };
                  return `${item.name}\n${formatValue(item.value, 'compact')}`;
                },
              },
              data: grouped.map((g, idx) => ({
                name: g.label,
                value: g.value,
                itemStyle: { color: colorForKey(g.label, idx) },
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
              return `<b>${item.name}</b><br/>${formatValue(item.value, widget.numberFormat)}`;
            },
          },
          series: [
            {
              type: 'treemap',
              roam: false,
              nodeClick: false,
              breadcrumb: { show: false },
              itemStyle: { borderRadius: 6, gapWidth: 3 },
              label: { show: true, color: '#fff', fontWeight: 600 },
              data: grouped.map((g, idx) => ({
                name: g.label,
                value: g.value,
                itemStyle: { color: colorForKey(g.label, idx) },
              })),
            },
          ],
        } as echarts.EChartsOption,
      };
    }

    // RADAR
    if (widget.type === 'radar') {
      const maxVal = Math.max(...values, 1) * 1.15;
      return {
        regressionInfo: null,
        outlierCount: 0,
        option: {
          color: palette,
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
                  areaStyle: { opacity: 0.25 },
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
    const stats = computeDescriptiveStats(values);
    const outliers = widget.analytics.highlightOutliers ? detectOutliers(values) : values.map(() => false);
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
      const dimmed =
        crossFilter && crossFilter.field === catField && crossFilter.value !== label;
      const isOutlier = outliers[idx];
      const barColor = isOutlier
        ? '#f43f5e'
        : seriesColors[label] || mainSeriesColor;
      return {
        value: v,
        itemStyle: {
          color: barColor,
          opacity: dimmed ? 0.35 : 1,
          borderRadius: isLine ? 0 : isHoriz ? [0, 6, 6, 0] : [6, 6, 0, 0],
        },
      };
    });

    const forecastPad = reg ? reg.forecastPoints.length : 0;
    const mainDataWithForecast = [...paddedMainData, ...Array(forecastPad).fill(null)];

    // Resolve dynamic target value from spreadsheet column OR fixed value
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
        label: { formatter: `Média: ${formatValue(stats.mean, 'compact')}`, color: '#38bdf8', fontSize: 10 },
      });
    }
    if (widget.analytics.showMedianLine && !isHoriz) {
      markLineData.push({
        yAxis: stats.median,
        name: 'Mediana',
        lineStyle: { color: '#a855f7', type: 'dotted', width: 1.5 },
        label: { formatter: `Mediana: ${formatValue(stats.median, 'compact')}`, color: '#a855f7', fontSize: 10 },
      });
    }
    if (resolvedAnalyticsTarget !== undefined && Number.isFinite(resolvedAnalyticsTarget) && !isHoriz) {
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
          label: { show: true, position: 'insideTopRight', formatter: 'Banda ±1σ', color: mutedColor, fontSize: 10 },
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
          color: mutedColor,
          fontSize: 10,
          formatter: (p: unknown) => {
            const val = (p as { value: number }).value;
            return val !== null && val !== undefined ? formatValue(val, 'compact') : '';
          },
        },
        markLine: markLineData.length > 0 ? { symbol: 'none', data: markLineData as never } : undefined,
        markArea: markAreaData.length > 0 ? { silent: true, data: markAreaData as never } : undefined,
      },
    ];

    // Secondary series for Combo chart
    if (widget.type === 'combo' && widget.secondaryValueField) {
      const secColor = colorForKey(widget.secondaryValueField, 1);
      series.push({
        name: widget.secondaryValueField,
        type: 'line',
        smooth: true,
        symbolSize: 7,
        data: [...grouped.map((g) => g.secondaryValue ?? 0), ...Array(forecastPad).fill(null)],
        lineStyle: { width: 2.5, color: secColor },
        itemStyle: { color: secColor },
      });
    }

    // Moving Average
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

    // Regression + Confidence Band + Forecast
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

    // Pareto 80-20
    const useRightYAxis = !isHoriz && widget.analytics.showParetoLine;
    if (useRightYAxis) {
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
              formatter: (v: number) => formatValue(v, 'compact'),
            },
            splitLine: { show: widget.style.showGridLines, lineStyle: { color: gridBorder } },
          },
        ];

    if (useRightYAxis) {
      yAxes.push({
        type: 'value',
        min: 0,
        max: 100,
        axisLabel: { color: '#f59e0b', fontSize: 10, formatter: '{value}%' },
        splitLine: { show: false },
      });
    }

    return {
      regressionInfo: reg,
      outlierCount: outCount,
      option: {
        color: palette,
        tooltip: {
          ...tooltipStyle,
          trigger: 'axis',
          axisPointer: { type: isLine ? 'line' : 'shadow' },
        },
        legend: {
          show: widget.style.showLegend,
          bottom: 0,
          type: 'scroll',
          textStyle: { color: mutedColor, fontSize: 11 },
        },
        grid: {
          top: 16,
          right: useRightYAxis ? 46 : 18,
          bottom: widget.style.showLegend ? 36 : 20,
          left: isHoriz ? 92 : 58,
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
              axisLabel: { color: mutedColor, fontSize: 11 },
              axisLine: { lineStyle: { color: gridBorder } },
            },
        yAxis: yAxes,
        series,
      } as echarts.EChartsOption,
    };
  }, [widget, sheet, sheets, theme, crossFilter]);

  useEffect(() => {
    if (!containerRef.current) return;
    if (!chartRef.current) {
      chartRef.current = echarts.init(containerRef.current);
    }
    const chart = chartRef.current;
    chart.setOption(option, true);

    chart.off('click');
    chart.on('click', (params: { name?: string }) => {
      if (!params.name || !widget.categoryField || !sheet || widget.type === 'scatter' || widget.type === 'gauge') {
        return;
      }
      if (params.name.startsWith('Prev +')) return;
      if (
        crossFilter &&
        crossFilter.sourceWidgetId === widget.id &&
        crossFilter.value === params.name
      ) {
        onCrossFilter(null);
      } else {
        onCrossFilter({
          sourceWidgetId: widget.id,
          sheetName: sheet.name,
          field: widget.categoryField,
          value: params.name,
        });
      }
    });

    const ro = new ResizeObserver(() => {
      chart.resize();
    });
    ro.observe(containerRef.current);

    return () => {
      ro.disconnect();
    };
  }, [option, widget.id, widget.categoryField, widget.type, sheet, crossFilter, onCrossFilter]);

  useEffect(() => {
    return () => {
      chartRef.current?.dispose();
      chartRef.current = null;
    };
  }, []);

  return (
    <div className="relative flex h-full w-full flex-col">
      {(regressionInfo && (widget.analytics.showEquation || widget.analytics.showR2)) || outlierCount > 0 ? (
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
      <div ref={containerRef} className="min-h-0 flex-1 w-full" />
    </div>
  );
};
