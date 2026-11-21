import React, { useMemo, useState } from 'react';
import { ArrowDown, ArrowUp, Search } from 'lucide-react';
import { DashboardTheme, DashboardWidget, WorkbookSheet } from '../../types/dashboard';
import { formatValue, toNumeric } from '../../engine/dataProcessor';

interface Props {
  widget: DashboardWidget;
  sheets: WorkbookSheet[];
  theme: DashboardTheme;
}

export const TableWidget: React.FC<Props> = ({ widget, sheets, theme }) => {
  const [search, setSearch] = useState('');
  const [sortCol, setSortCol] = useState<string | null>(null);
  const [sortDir, setSortDir] = useState<'asc' | 'desc'>('desc');

  const sheet = useMemo(
    () => sheets.find((s) => s.name === widget.sheetName) ?? sheets.find((s) => s.integrated) ?? sheets[0],
    [sheets, widget.sheetName],
  );

  const columns = useMemo(() => {
    if (!sheet) return [];
    if (widget.tableColumns && widget.tableColumns.length > 0) {
      return widget.tableColumns.filter((c) => sheet.columns.some((sc) => sc.name === c));
    }
    return sheet.columns.slice(0, 8).map((c) => c.name);
  }, [sheet, widget.tableColumns]);

  const numericCols = useMemo(() => {
    const set = new Set<string>();
    sheet?.columns.forEach((c) => {
      if (c.type === 'number') set.add(c.name);
    });
    return set;
  }, [sheet]);

  const filteredRows = useMemo(() => {
    if (!sheet) return [];
    let rows = sheet.rows;
    if (search.trim()) {
      const q = search.toLowerCase();
      rows = rows.filter((r) =>
        columns.some((c) => String(r[c] ?? '').toLowerCase().includes(q)),
      );
    }
    if (sortCol) {
      const isNum = numericCols.has(sortCol);
      rows = [...rows].sort((a, b) => {
        const va = a[sortCol];
        const vb = b[sortCol];
        const cmp = isNum
          ? toNumeric(va) - toNumeric(vb)
          : String(va ?? '').localeCompare(String(vb ?? ''), 'pt-BR');
        return sortDir === 'asc' ? cmp : -cmp;
      });
    }
    return rows;
  }, [sheet, search, columns, sortCol, sortDir, numericCols]);

  const dataBarMax = useMemo(() => {
    if (!widget.tableDataBarColumn) return 1;
    const max = Math.max(
      ...filteredRows.map((r) => Math.abs(toNumeric(r[widget.tableDataBarColumn!]))),
      1,
    );
    return max;
  }, [filteredRows, widget.tableDataBarColumn]);

  const totals = useMemo(() => {
    const map: Record<string, number> = {};
    for (const c of columns) {
      if (numericCols.has(c)) {
        map[c] = filteredRows.reduce((s, r) => s + toNumeric(r[c]), 0);
      }
    }
    return map;
  }, [columns, numericCols, filteredRows]);

  const toggleSort = (col: string) => {
    if (sortCol === col) setSortDir((d) => (d === 'asc' ? 'desc' : 'asc'));
    else {
      setSortCol(col);
      setSortDir('desc');
    }
  };

  const accent = widget.style.accentColor || theme.accentColor;

  return (
    <div className="flex h-full flex-col gap-2">
      <div className="flex items-center justify-between gap-2">
        <div
          className="flex flex-1 items-center gap-1.5 rounded-lg border px-2.5 py-1"
          style={{
            borderColor: theme.surfaceBorder,
            backgroundColor: theme.mode === 'dark' ? 'rgba(2,6,23,0.45)' : '#f8fafc',
          }}
        >
          <Search className="h-3.5 w-3.5 opacity-50" />
          <input
            value={search}
            onChange={(e) => setSearch(e.target.value)}
            placeholder="Pesquisar registros..."
            className="w-full bg-transparent text-xs outline-none"
            style={{ color: theme.textColor }}
          />
        </div>
        <span className="text-[11px] opacity-65" style={{ color: theme.mutedTextColor }}>
          {filteredRows.length} linhas
        </span>
      </div>

      <div className="min-h-0 flex-1 overflow-auto rounded-lg border" style={{ borderColor: theme.surfaceBorder }}>
        <table className="w-full border-collapse text-xs">
          <thead>
            <tr
              className="sticky top-0 z-10"
              style={{
                backgroundColor: theme.mode === 'dark' ? 'rgba(15,23,42,0.96)' : '#f8fafc',
                borderBottom: `1px solid ${theme.surfaceBorder}`,
              }}
            >
              {columns.map((col) => (
                <th
                  key={col}
                  onClick={() => toggleSort(col)}
                  className={`cursor-pointer select-none px-3 py-2 font-semibold whitespace-nowrap hover:text-indigo-400 ${
                    numericCols.has(col) ? 'text-right' : 'text-left'
                  }`}
                  style={{ color: theme.mutedTextColor }}
                >
                  <span className="inline-flex items-center gap-1">
                    {col}
                    {sortCol === col &&
                      (sortDir === 'asc' ? (
                        <ArrowUp className="h-3 w-3" />
                      ) : (
                        <ArrowDown className="h-3 w-3" />
                      ))}
                  </span>
                </th>
              ))}
            </tr>
          </thead>
          <tbody>
            {filteredRows.slice(0, 120).map((row, rIdx) => (
              <tr
                key={rIdx}
                className="transition-colors hover:bg-indigo-500/8"
                style={{ borderBottom: `1px solid ${theme.surfaceBorder}` }}
              >
                {columns.map((col) => {
                  const isNum = numericCols.has(col);
                  const val = row[col];
                  const isDataBar = widget.tableDataBarColumn === col;
                  const pct = isDataBar
                    ? Math.min(100, (Math.abs(toNumeric(val)) / dataBarMax) * 100)
                    : 0;

                  return (
                    <td
                      key={col}
                      className={`relative px-3 py-1.5 whitespace-nowrap ${
                        isNum ? 'text-right font-mono tabular-nums' : 'text-left'
                      }`}
                      style={{ color: theme.textColor }}
                    >
                      {isDataBar && (
                        <div
                          className="pointer-events-none absolute inset-y-1 left-1 rounded"
                          style={{
                            width: `${pct}%`,
                            backgroundColor: `${accent}26`,
                          }}
                        />
                      )}
                      <span className="relative z-10">
                        {isNum ? formatValue(toNumeric(val), widget.numberFormat) : String(val ?? '')}
                      </span>
                    </td>
                  );
                })}
              </tr>
            ))}
          </tbody>
          {widget.tableShowTotals && (
            <tfoot>
              <tr
                className="sticky bottom-0 font-bold"
                style={{
                  backgroundColor: theme.mode === 'dark' ? 'rgba(15,23,42,0.96)' : '#f1f5f9',
                  borderTop: `2px solid ${accent}55`,
                }}
              >
                {columns.map((col, idx) => (
                  <td
                    key={col}
                    className={`px-3 py-2 whitespace-nowrap ${
                      numericCols.has(col) ? 'text-right font-mono tabular-nums' : 'text-left'
                    }`}
                    style={{ color: idx === 0 ? theme.textColor : accent }}
                  >
                    {idx === 0 && !numericCols.has(col)
                      ? 'Total'
                      : numericCols.has(col)
                        ? formatValue(totals[col], widget.numberFormat)
                        : ''}
                  </td>
                ))}
              </tr>
            </tfoot>
          )}
        </table>
      </div>
    </div>
  );
};
