import React, { useEffect, useMemo, useState } from 'react';
import { ArrowDown, ArrowUp, Download, Link2, Search, X } from 'lucide-react';
import {
  ActiveFilter,
  CrossFilter,
  DashboardTheme,
  DashboardWidget,
  WorkbookSheet,
} from '../../types/dashboard';
import { formatValue, normalizeSearchText, toNumeric } from '../../engine/dataProcessor';

interface Props {
  widget: DashboardWidget;
  sheets: WorkbookSheet[];
  theme: DashboardTheme;
  activeFilter?: ActiveFilter;
  crossFilter?: CrossFilter | null;
  onChangeFilter?: (filter: ActiveFilter | null) => void;
  onCrossFilter?: (cf: CrossFilter | null) => void;
}

export const TableWidget: React.FC<Props> = ({
  widget,
  sheets,
  theme,
  activeFilter,
  crossFilter,
  onChangeFilter,
  onCrossFilter,
}) => {
  const [search, setSearch] = useState(activeFilter?.searchQuery ?? '');
  const [syncWithDash, setSyncWithDash] = useState(true);
  const [sortCol, setSortCol] = useState<string | null>(widget.tableSortColumn || null);
  const [sortDir, setSortDir] = useState<'asc' | 'desc'>(widget.tableSortDir || 'desc');

  // Sincroniza quando o usuário limpa filtros na barra superior
  useEffect(() => {
    if (!activeFilter?.searchQuery && syncWithDash && search) {
      setSearch('');
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [activeFilter?.searchQuery]);

  // Sincroniza se o analista mudar a ordenação padrão no painel lateral
  useEffect(() => {
    setSortCol(widget.tableSortColumn || null);
  }, [widget.tableSortColumn]);

  useEffect(() => {
    if (widget.tableSortDir) setSortDir(widget.tableSortDir);
  }, [widget.tableSortDir]);

  const sheet = useMemo(
    () =>
      sheets.find((s) => s.name === widget.sheetName) ??
      sheets.find((s) => s.integrated) ??
      sheets[0],
    [sheets, widget.sheetName],
  );

  // Respeita a ORDEM exata das colunas configuradas em widget.tableColumns!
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
      const needle = normalizeSearchText(search);
      rows = rows.filter((r) =>
        columns.some((c) => normalizeSearchText(r[c]).includes(needle)),
      );
    }
    if (sortCol) {
      const isNum = numericCols.has(sortCol);
      rows = [...rows].sort((a, b) => {
        const va = a[sortCol];
        const vb = b[sortCol];
        const cmp = isNum
          ? toNumeric(va) - toNumeric(vb)
          : String(va ?? '').localeCompare(String(vb ?? ''), 'pt-BR', { numeric: true });
        return sortDir === 'asc' ? cmp : -cmp;
      });
    }
    return rows;
  }, [sheet, search, columns, sortCol, sortDir, numericCols]);

  const handleSearchChange = (nextVal: string) => {
    setSearch(nextVal);
    if (syncWithDash && onChangeFilter && sheet) {
      if (nextVal.trim()) {
        onChangeFilter({
          widgetId: widget.id,
          sheetName: sheet.name,
          field: columns[0] || sheet.columns[0]?.name || '',
          searchQuery: nextVal,
          searchFields: columns,
          global: true,
        });
      } else {
        onChangeFilter(null);
      }
    }
  };

  const toggleSyncWithDash = () => {
    const nextSync = !syncWithDash;
    setSyncWithDash(nextSync);
    if (!onChangeFilter || !sheet) return;
    if (nextSync && search.trim()) {
      onChangeFilter({
        widgetId: widget.id,
        sheetName: sheet.name,
        field: columns[0] || sheet.columns[0]?.name || '',
        searchQuery: search,
        searchFields: columns,
        global: true,
      });
    } else if (!nextSync) {
      onChangeFilter(null);
    }
  };

  const dataBarMax = useMemo(() => {
    if (!widget.tableDataBarColumn) return 1;
    return Math.max(
      ...filteredRows.map((r) => Math.abs(toNumeric(r[widget.tableDataBarColumn!]))),
      1,
    );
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

  const handleExportCsv = () => {
    if (columns.length === 0 || filteredRows.length === 0) return;
    const esc = (v: unknown) => `"${String(v ?? '').replace(/"/g, '""')}"`;
    const lines = [
      columns.map(esc).join(';'),
      ...filteredRows.map((r) => columns.map((c) => esc(r[c])).join(';')),
    ];
    const blob = new Blob(['\ufeff' + lines.join('\n')], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${(widget.title || 'tabela').replace(/[^\wÀ-ÿ-]+/g, '_')}.csv`;
    a.click();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  };

  const accent = widget.style.accentColor || theme.accentColor;

  return (
    <div className="flex h-full flex-col gap-2">
      <div className="flex items-center justify-between gap-1.5">
        <div
          className="flex min-w-0 flex-1 items-center gap-1.5 rounded-lg border px-2.5 py-1"
          style={{
            borderColor: search.trim() ? accent : theme.surfaceBorder,
            backgroundColor: theme.mode === 'dark' ? 'rgba(2,6,23,0.45)' : '#f8fafc',
          }}
        >
          <Search className="h-3.5 w-3.5 shrink-0 opacity-50" />
          <input
            value={search}
            onChange={(e) => handleSearchChange(e.target.value)}
            placeholder="Pesquisar registros..."
            className="w-full min-w-0 bg-transparent text-xs outline-none"
            style={{ color: theme.textColor }}
          />
          {search && (
            <button
              type="button"
              onClick={() => handleSearchChange('')}
              className="rounded p-0.5 opacity-70 hover:opacity-100"
              title="Limpar pesquisa"
            >
              <X className="h-3 w-3" />
            </button>
          )}
        </div>
        {onChangeFilter && (
          <button
            type="button"
            onClick={toggleSyncWithDash}
            title={
              syncWithDash
                ? 'Pesquisa sincronizada: filtra todos os gráficos do dashboard'
                : 'Pesquisa local: filtra apenas esta tabela (clique para sincronizar)'
            }
            className="flex shrink-0 items-center gap-1 rounded-lg border px-2 py-1 text-[10px] font-semibold transition"
            style={{
              borderColor: syncWithDash ? accent : theme.surfaceBorder,
              backgroundColor: syncWithDash ? `${accent}22` : 'transparent',
              color: syncWithDash ? accent : theme.mutedTextColor,
            }}
          >
            <Link2 className="h-3 w-3" />
            <span className="hidden sm:inline">Filtrar dash</span>
          </button>
        )}
        <span className="text-[11px] opacity-65 whitespace-nowrap" style={{ color: theme.mutedTextColor }}>
          {filteredRows.length} linhas
        </span>
        <button
          type="button"
          onClick={handleExportCsv}
          title="Exportar tabela filtrada em CSV"
          className="rounded-lg border p-1 opacity-75 transition hover:opacity-100"
          style={{ borderColor: theme.surfaceBorder, color: theme.textColor }}
        >
          <Download className="h-3.5 w-3.5" />
        </button>
      </div>

      <div
        className="min-h-0 flex-1 overflow-auto rounded-lg border"
        style={{ borderColor: theme.surfaceBorder }}
      >
        <table className="w-full border-separate border-spacing-0 text-xs">
          <thead>
            <tr>
              {columns.map((col) => (
                <th
                  key={col}
                  onClick={() => toggleSort(col)}
                  className={`sticky top-0 z-20 cursor-pointer select-none px-3 py-2 font-semibold whitespace-nowrap hover:text-sky-400 ${
                    numericCols.has(col) ? 'text-right' : 'text-left'
                  }`}
                  style={{
                    color: sortCol === col ? accent : theme.mutedTextColor,
                    backgroundColor: theme.mode === 'dark' ? '#0d1729' : '#f1f5f9',
                    borderBottom: `1px solid ${theme.surfaceBorder}`,
                  }}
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
            {filteredRows.slice(0, 150).map((row, rIdx) => (
              <tr
                key={rIdx}
                className="transition-colors hover:bg-sky-500/10"
                style={{
                  backgroundColor:
                    rIdx % 2 === 1
                      ? theme.mode === 'dark'
                        ? 'rgba(255,255,255,0.025)'
                        : 'rgba(15,23,42,0.025)'
                      : undefined,
                }}
              >
                {columns.map((col) => {
                  const isNum = numericCols.has(col);
                  const val = row[col];
                  const strVal = String(val ?? '');
                  const isDataBar = widget.tableDataBarColumn === col;
                  const pct = isDataBar
                    ? Math.min(100, (Math.abs(toNumeric(val)) / dataBarMax) * 100)
                    : 0;
                  const isCrossSelected =
                    !isNum &&
                    crossFilter &&
                    crossFilter.field === col &&
                    crossFilter.value === strVal;

                  return (
                    <td
                      key={col}
                      onClick={() => {
                        if (isNum || !sheet || !onCrossFilter || !strVal) return;
                        if (
                          crossFilter &&
                          crossFilter.sourceWidgetId === widget.id &&
                          crossFilter.field === col &&
                          crossFilter.value === strVal
                        ) {
                          onCrossFilter(null);
                        } else {
                          onCrossFilter({
                            sourceWidgetId: widget.id,
                            sheetName: sheet.name,
                            field: col,
                            value: strVal,
                          });
                        }
                      }}
                      title={!isNum ? 'Clique para filtrar o dashboard por este valor' : undefined}
                      className={`relative px-3 py-1.5 whitespace-nowrap ${
                        isNum
                          ? 'text-right font-mono tabular-nums'
                          : 'cursor-pointer text-left hover:underline'
                      }`}
                      style={{
                        color: isCrossSelected ? accent : theme.textColor,
                        fontWeight: isCrossSelected ? 700 : undefined,
                        backgroundColor: isCrossSelected ? `${accent}1f` : undefined,
                        borderBottom: `1px solid ${theme.surfaceBorder}`,
                      }}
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
                        {isNum ? formatValue(toNumeric(val), widget.numberFormat) : strVal}
                      </span>
                    </td>
                  );
                })}
              </tr>
            ))}
          </tbody>
          {widget.tableShowTotals && (
            <tfoot>
              <tr className="font-bold">
                {columns.map((col, idx) => (
                  <td
                    key={col}
                    className={`sticky bottom-0 z-20 px-3 py-2 whitespace-nowrap ${
                      numericCols.has(col) ? 'text-right font-mono tabular-nums' : 'text-left'
                    }`}
                    style={{
                      color: idx === 0 ? theme.textColor : accent,
                      backgroundColor: theme.mode === 'dark' ? '#0b1526' : '#e8eef5',
                      borderTop: `2px solid ${accent}66`,
                      boxShadow: '0 -4px 10px rgba(0, 0, 0, 0.22)',
                    }}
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
