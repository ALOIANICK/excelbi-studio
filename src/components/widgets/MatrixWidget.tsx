import React, { useMemo } from 'react';
import {
  CrossFilter,
  DashboardTheme,
  DashboardWidget,
  WorkbookSheet,
} from '../../types/dashboard';
import { buildMatrixPivot, formatValue } from '../../engine/dataProcessor';

interface Props {
  widget: DashboardWidget;
  sheets: WorkbookSheet[];
  theme: DashboardTheme;
  crossFilter: CrossFilter | null;
  onCrossFilter: (cf: CrossFilter | null) => void;
}

export const MatrixWidget: React.FC<Props> = ({
  widget,
  sheets,
  theme,
  crossFilter,
  onCrossFilter,
}) => {
  const sheet = useMemo(
    () => sheets.find((s) => s.name === widget.sheetName) ?? sheets.find((s) => s.integrated) ?? sheets[0],
    [sheets, widget.sheetName],
  );

  const rowField = widget.matrixRowField || widget.categoryField || sheet?.columns[0]?.name || '';
  const colField = widget.matrixColField;
  const valField =
    widget.valueField || sheet?.columns.find((c) => c.type === 'number')?.name || '';

  const pivot = useMemo(() => {
    if (!sheet || !rowField || !valField) return null;
    const raw = buildMatrixPivot(sheet.rows, rowField, colField, valField, widget.aggregation);
    const sortedRows = [...raw.rowHeaders];
    if (widget.sortBy === 'value-desc') {
      sortedRows.sort((a, b) => (raw.rowTotals[b] ?? 0) - (raw.rowTotals[a] ?? 0));
    } else if (widget.sortBy === 'value-asc') {
      sortedRows.sort((a, b) => (raw.rowTotals[a] ?? 0) - (raw.rowTotals[b] ?? 0));
    } else if (widget.sortBy === 'label-asc') {
      sortedRows.sort((a, b) => a.localeCompare(b, 'pt-BR'));
    }
    return { ...raw, rowHeaders: sortedRows };
  }, [sheet, rowField, colField, valField, widget.aggregation, widget.sortBy]);

  if (!pivot || pivot.rowHeaders.length === 0) {
    return (
      <div className="flex h-full items-center justify-center text-xs opacity-60">
        Configure Linhas, Colunas e Valor no painel lateral.
      </div>
    );
  }

  const accent = widget.style.accentColor || theme.accentColor;
  const span = pivot.maxCell - pivot.minCell || 1;

  return (
    <div className="h-full w-full overflow-auto rounded-lg border" style={{ borderColor: theme.surfaceBorder }}>
      <table className="w-full border-separate border-spacing-0 text-xs">
        <thead>
          <tr>
            <th
              className="sticky top-0 z-20 px-3 py-2 text-left font-semibold"
              style={{
                color: theme.mutedTextColor,
                backgroundColor: theme.mode === 'dark' ? '#0d1729' : '#f1f5f9',
                borderBottom: `1px solid ${theme.surfaceBorder}`,
              }}
            >
              {rowField} {colField ? `\\ ${colField}` : ''}
            </th>
            {pivot.colHeaders.map((ch) => (
              <th
                key={ch}
                className="sticky top-0 z-20 px-3 py-2 text-right font-semibold whitespace-nowrap"
                style={{
                  color: theme.mutedTextColor,
                  backgroundColor: theme.mode === 'dark' ? '#0d1729' : '#f1f5f9',
                  borderBottom: `1px solid ${theme.surfaceBorder}`,
                }}
              >
                {ch}
              </th>
            ))}
            {widget.matrixShowTotals !== false && (
              <th
                className="sticky top-0 z-20 px-3 py-2 text-right font-bold whitespace-nowrap"
                style={{
                  color: theme.textColor,
                  backgroundColor: theme.mode === 'dark' ? '#0d1729' : '#f1f5f9',
                  borderBottom: `1px solid ${theme.surfaceBorder}`,
                }}
              >
                Total
              </th>
            )}
          </tr>
        </thead>
        <tbody>
          {pivot.rowHeaders.map((rh) => {
            const isSelected = crossFilter?.field === rowField && crossFilter.value === rh;
            return (
              <tr
                key={rh}
                onClick={() => {
                  if (!sheet) return;
                  if (isSelected) onCrossFilter(null);
                  else
                    onCrossFilter({
                      sourceWidgetId: widget.id,
                      sheetName: sheet.name,
                      field: rowField,
                      value: rh,
                    });
                }}
                className="cursor-pointer transition-colors hover:bg-indigo-500/10"
                style={{
                  borderBottom: `1px solid ${theme.surfaceBorder}`,
                  backgroundColor: isSelected ? `${accent}24` : undefined,
                }}
              >
                <td className="px-3 py-2 font-semibold whitespace-nowrap" style={{ color: theme.textColor }}>
                  {rh}
                </td>
                {pivot.colHeaders.map((ch) => {
                  const val = pivot.cells[rh][ch] ?? 0;
                  const intensity = widget.matrixShowHeatmap
                    ? Math.max(0.05, Math.min(0.42, ((val - pivot.minCell) / span) * 0.42))
                    : 0;
                  return (
                    <td
                      key={ch}
                      className="px-3 py-2 text-right font-mono tabular-nums whitespace-nowrap"
                      style={{
                        color: theme.textColor,
                        backgroundColor: widget.matrixShowHeatmap
                          ? `rgba(0, 159, 227, ${intensity.toFixed(2)})`
                          : undefined,
                      }}
                    >
                      <div>{formatValue(val, widget.numberFormat)}</div>
                      {widget.matrixShowPercent && pivot.grandTotal > 0 && (
                        <div className="text-[10px] opacity-65">
                          {((val / pivot.grandTotal) * 100).toFixed(1).replace('.', ',')}%
                        </div>
                      )}
                    </td>
                  );
                })}
                {widget.matrixShowTotals !== false && (
                  <td
                    className="px-3 py-2 text-right font-mono font-bold tabular-nums whitespace-nowrap"
                    style={{ color: accent }}
                  >
                    <div>{formatValue(pivot.rowTotals[rh], widget.numberFormat)}</div>
                    {widget.matrixShowPercent && pivot.grandTotal > 0 && (
                      <div className="text-[10px] font-normal opacity-70">
                        {((pivot.rowTotals[rh] / pivot.grandTotal) * 100)
                          .toFixed(1)
                          .replace('.', ',')}
                        %
                      </div>
                    )}
                  </td>
                )}
              </tr>
            );
          })}
        </tbody>
        {widget.matrixShowTotals !== false && (
          <tfoot>
            <tr className="font-bold">
              <td
                className="sticky bottom-0 z-20 px-3 py-2"
                style={{
                  color: theme.textColor,
                  backgroundColor: theme.mode === 'dark' ? '#0b1526' : '#e8eef5',
                  borderTop: `2px solid ${accent}66`,
                  boxShadow: '0 -4px 10px rgba(0, 0, 0, 0.22)',
                }}
              >
                Total Geral
              </td>
              {pivot.colHeaders.map((ch) => (
                <td
                  key={ch}
                  className="sticky bottom-0 z-20 px-3 py-2 text-right font-mono tabular-nums whitespace-nowrap"
                  style={{
                    color: theme.textColor,
                    backgroundColor: theme.mode === 'dark' ? '#0b1526' : '#e8eef5',
                    borderTop: `2px solid ${accent}66`,
                    boxShadow: '0 -4px 10px rgba(0, 0, 0, 0.22)',
                  }}
                >
                  {formatValue(pivot.colTotals[ch], widget.numberFormat)}
                </td>
              ))}
              <td
                className="sticky bottom-0 z-20 px-3 py-2 text-right font-mono tabular-nums whitespace-nowrap"
                style={{
                  color: accent,
                  backgroundColor: theme.mode === 'dark' ? '#0b1526' : '#e8eef5',
                  borderTop: `2px solid ${accent}66`,
                  boxShadow: '0 -4px 10px rgba(0, 0, 0, 0.22)',
                }}
              >
                {formatValue(pivot.grandTotal, widget.numberFormat)}
              </td>
            </tr>
          </tfoot>
        )}
      </table>
    </div>
  );
};
