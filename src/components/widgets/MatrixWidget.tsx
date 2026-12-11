import React, { useEffect, useMemo, useState } from 'react';
import {
  ChevronDown,
  ChevronRight,
  ChevronsDownUp,
  ChevronsUpDown,
  Link2,
  Search,
  X,
} from 'lucide-react';
import {
  ActiveFilter,
  CrossFilter,
  DashboardTheme,
  DashboardWidget,
  MatrixValueSpec,
  WorkbookSheet,
} from '../../types/dashboard';
import {
  AGGREGATION_LABELS,
  buildHierarchicalMatrix,
  formatValue,
  MatrixTreeNode,
  normalizeSearchText,
} from '../../engine/dataProcessor';

interface Props {
  widget: DashboardWidget;
  sheets: WorkbookSheet[];
  theme: DashboardTheme;
  activeFilter?: ActiveFilter;
  crossFilter: CrossFilter | null;
  onChangeFilter?: (filter: ActiveFilter | null) => void;
  onCrossFilter: (cf: CrossFilter | null) => void;
}

function collectExpandableIds(nodes: MatrixTreeNode[], out: Set<string>): void {
  for (const n of nodes) {
    if (n.children.length > 0) {
      out.add(n.id);
      collectExpandableIds(n.children, out);
    }
  }
}

export const MatrixWidget: React.FC<Props> = ({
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
  const [expandedIds, setExpandedIds] = useState<Set<string>>(() => new Set());

  // Sincroniza caso o usuário clique em "Limpar Filtros" na barra superior
  useEffect(() => {
    if (!activeFilter?.searchQuery && syncWithDash && search) {
      setSearch('');
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [activeFilter?.searchQuery]);

  const sheet = useMemo(
    () =>
      sheets.find((s) => s.name === widget.sheetName) ??
      sheets.find((s) => s.integrated) ??
      sheets[0],
    [sheets, widget.sheetName],
  );

  // Resolve hierarquia de linhas (compatível com matrixRowFields, matrixRowField e matrixSubRowField)
  const rowFields = useMemo(() => {
    if (widget.matrixRowFields && widget.matrixRowFields.length > 0) {
      return widget.matrixRowFields.filter(Boolean);
    }
    const list: string[] = [];
    const primary = widget.matrixRowField || widget.categoryField || sheet?.columns[0]?.name || '';
    if (primary) list.push(primary);
    if (widget.matrixSubRowField && widget.matrixSubRowField !== primary) {
      list.push(widget.matrixSubRowField);
    }
    return list;
  }, [widget.matrixRowFields, widget.matrixRowField, widget.matrixSubRowField, widget.categoryField, sheet]);

  const colField = widget.matrixColField;

  // Resolve múltiplos valores (compatível com matrixValues ou valueField único legado)
  const valueSpecs = useMemo<MatrixValueSpec[]>(() => {
    if (widget.matrixValues && widget.matrixValues.length > 0) {
      return widget.matrixValues.filter((v) => Boolean(v.field));
    }
    const fallbackField =
      widget.valueField || sheet?.columns.find((c) => c.type === 'number')?.name || '';
    if (!fallbackField) return [];
    return [
      {
        field: fallbackField,
        aggregation: widget.aggregation,
        numberFormat: widget.numberFormat,
      },
    ];
  }, [widget.matrixValues, widget.valueField, widget.aggregation, widget.numberFormat, sheet]);

  const searchableFields = useMemo(() => {
    const f = [...rowFields];
    if (colField && !f.includes(colField)) f.push(colField);
    return f;
  }, [rowFields, colField]);

  const handleSearchChange = (nextVal: string) => {
    setSearch(nextVal);
    if (syncWithDash && onChangeFilter && sheet) {
      if (nextVal.trim()) {
        onChangeFilter({
          widgetId: widget.id,
          sheetName: sheet.name,
          field: rowFields[0] || sheet.columns[0]?.name || '',
          searchQuery: nextVal,
          searchFields: searchableFields,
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
        field: rowFields[0] || sheet.columns[0]?.name || '',
        searchQuery: search,
        searchFields: searchableFields,
        global: true,
      });
    } else if (!nextSync) {
      onChangeFilter(null);
    }
  };

  // Filtra localmente as linhas da matriz conforme a busca
  const localRows = useMemo(() => {
    if (!sheet) return [];
    if (!search.trim()) return sheet.rows;
    const needle = normalizeSearchText(search);
    return sheet.rows.filter((r) =>
      searchableFields.some((f) => normalizeSearchText(r[f]).includes(needle)),
    );
  }, [sheet, search, searchableFields]);

  const matrix = useMemo(() => {
    if (!sheet || rowFields.length === 0 || valueSpecs.length === 0) return null;
    return buildHierarchicalMatrix(
      localRows,
      rowFields,
      colField,
      valueSpecs,
      widget.sortBy || 'none',
      widget.sortByField,
      Boolean(widget.reverseOrder),
    );
  }, [
    sheet,
    localRows,
    rowFields,
    colField,
    valueSpecs,
    widget.sortBy,
    widget.sortByField,
    widget.reverseOrder,
  ]);

  const hasHierarchy = rowFields.length > 1;

  // Ao digitar na busca com hierarquia, expande automaticamente os nós encontrados para o usuário ver os resultados!
  const effectiveExpanded = useMemo(() => {
    if (!matrix || !hasHierarchy) return expandedIds;
    if (search.trim()) {
      const all = new Set<string>();
      collectExpandableIds(matrix.nodes, all);
      return all;
    }
    return expandedIds;
  }, [matrix, hasHierarchy, search, expandedIds]);

  const flatVisibleNodes = useMemo(() => {
    if (!matrix) return [];
    const out: MatrixTreeNode[] = [];
    const walk = (list: MatrixTreeNode[]) => {
      for (const n of list) {
        out.push(n);
        if (n.children.length > 0 && effectiveExpanded.has(n.id)) {
          walk(n.children);
        }
      }
    };
    walk(matrix.nodes);
    return out;
  }, [matrix, effectiveExpanded]);

  const toggleNode = (id: string) => {
    setExpandedIds((prev) => {
      const next = new Set(prev);
      if (next.has(id)) next.delete(id);
      else next.add(id);
      return next;
    });
  };

  const expandAll = () => {
    if (!matrix) return;
    const all = new Set<string>();
    collectExpandableIds(matrix.nodes, all);
    setExpandedIds(all);
  };

  const collapseAll = () => {
    setExpandedIds(new Set());
  };

  if (!sheet || rowFields.length === 0 || valueSpecs.length === 0) {
    return (
      <div className="flex h-full items-center justify-center text-xs opacity-60">
        Configure a hierarquia de Linhas e os Valores no painel lateral.
      </div>
    );
  }

  const accent = widget.style.accentColor || theme.accentColor;
  const thBg = theme.mode === 'dark' ? '#0d1729' : '#f1f5f9';
  const tfBg = theme.mode === 'dark' ? '#0b1526' : '#e8eef5';
  const specs = matrix?.valueSpecs ?? valueSpecs;
  const colHeaders = matrix?.colHeaders ?? [];
  const hasColPivot = Boolean(matrix?.hasColPivot);
  const multiSpecWithPivot = hasColPivot && specs.length > 1;

  const specHeaderLabel = (sp: MatrixValueSpec) => {
    if (sp.label) return sp.label;
    const aggName = AGGREGATION_LABELS[sp.aggregation] || sp.aggregation;
    return `${sp.field} (${aggName})`;
  };

  return (
    <div className="flex h-full flex-col gap-2">
      {/* Barra superior: Pesquisa interativa + Expandir/Recolher hierarquia */}
      <div className="flex items-center gap-1.5">
        <div
          className="flex min-w-0 flex-1 items-center gap-1.5 rounded-lg border px-2 py-1"
          style={{
            borderColor: search.trim() ? accent : theme.surfaceBorder,
            backgroundColor: theme.mode === 'dark' ? 'rgba(2,6,23,0.45)' : '#f8fafc',
          }}
        >
          <Search className="h-3.5 w-3.5 shrink-0 opacity-55" />
          <input
            value={search}
            onChange={(e) => handleSearchChange(e.target.value)}
            placeholder={`Pesquisar em ${rowFields.join(', ')}...`}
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
                ? 'Pesquisa sincronizada: filtra todos os outros gráficos do dashboard'
                : 'Pesquisa local: filtra apenas esta matriz (clique para sincronizar com o dashboard)'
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

        {hasHierarchy && (
          <div className="flex shrink-0 items-center gap-1">
            <button
              type="button"
              onClick={expandAll}
              title="Expandir todos os níveis"
              className="rounded-lg border p-1 opacity-80 transition hover:opacity-100"
              style={{ borderColor: theme.surfaceBorder, color: theme.textColor }}
            >
              <ChevronsUpDown className="h-3.5 w-3.5" />
            </button>
            <button
              type="button"
              onClick={collapseAll}
              title="Recolher todos os níveis"
              className="rounded-lg border p-1 opacity-80 transition hover:opacity-100"
              style={{ borderColor: theme.surfaceBorder, color: theme.textColor }}
            >
              <ChevronsDownUp className="h-3.5 w-3.5" />
            </button>
          </div>
        )}
      </div>

      {/* Tabela Matricial Hierárquica */}
      <div
        className="min-h-0 flex-1 overflow-auto rounded-lg border"
        style={{ borderColor: theme.surfaceBorder }}
      >
        {!matrix || flatVisibleNodes.length === 0 ? (
          <div className="flex h-full items-center justify-center p-4 text-xs opacity-60">
            Nenhum registro encontrado para &ldquo;{search}&rdquo;.
          </div>
        ) : (
          <table className="w-full border-separate border-spacing-0 text-xs">
            <thead>
              {multiSpecWithPivot ? (
                <>
                  <tr>
                    <th
                      rowSpan={2}
                      className="sticky top-0 z-20 px-3 py-2 text-left font-semibold whitespace-nowrap"
                      style={{
                        color: theme.mutedTextColor,
                        backgroundColor: thBg,
                        borderBottom: `1px solid ${theme.surfaceBorder}`,
                      }}
                    >
                      {rowFields.join(' › ')} \ {colField}
                    </th>
                    {colHeaders.map((ch) => (
                      <th
                        key={ch}
                        colSpan={specs.length}
                        className="sticky top-0 z-20 px-3 py-1.5 text-center font-semibold whitespace-nowrap"
                        style={{
                          color: theme.textColor,
                          backgroundColor: thBg,
                          borderBottom: `1px solid ${theme.surfaceBorder}`,
                          borderLeft: `1px solid ${theme.surfaceBorder}`,
                        }}
                      >
                        {ch}
                      </th>
                    ))}
                    {widget.matrixShowTotals !== false && (
                      <th
                        colSpan={specs.length}
                        className="sticky top-0 z-20 px-3 py-1.5 text-center font-bold whitespace-nowrap"
                        style={{
                          color: accent,
                          backgroundColor: thBg,
                          borderBottom: `1px solid ${theme.surfaceBorder}`,
                          borderLeft: `1px solid ${theme.surfaceBorder}`,
                        }}
                      >
                        Total
                      </th>
                    )}
                  </tr>
                  <tr>
                    {colHeaders.map((ch) =>
                      specs.map((sp, sIdx) => (
                        <th
                          key={`${ch}-${sIdx}`}
                          className="sticky top-[30px] z-20 px-2.5 py-1.5 text-right text-[10px] font-semibold whitespace-nowrap"
                          style={{
                            color: theme.mutedTextColor,
                            backgroundColor: thBg,
                            borderBottom: `1px solid ${theme.surfaceBorder}`,
                            borderLeft: sIdx === 0 ? `1px solid ${theme.surfaceBorder}` : undefined,
                          }}
                        >
                          {specHeaderLabel(sp)}
                        </th>
                      )),
                    )}
                    {widget.matrixShowTotals !== false &&
                      specs.map((sp, sIdx) => (
                        <th
                          key={`tot-${sIdx}`}
                          className="sticky top-[30px] z-20 px-2.5 py-1.5 text-right text-[10px] font-bold whitespace-nowrap"
                          style={{
                            color: accent,
                            backgroundColor: thBg,
                            borderBottom: `1px solid ${theme.surfaceBorder}`,
                            borderLeft: sIdx === 0 ? `1px solid ${theme.surfaceBorder}` : undefined,
                          }}
                        >
                          {specHeaderLabel(sp)}
                        </th>
                      ))}
                  </tr>
                </>
              ) : (
                <tr>
                  <th
                    className="sticky top-0 z-20 px-3 py-2 text-left font-semibold whitespace-nowrap"
                    style={{
                      color: theme.mutedTextColor,
                      backgroundColor: thBg,
                      borderBottom: `1px solid ${theme.surfaceBorder}`,
                    }}
                  >
                    {rowFields.join(' › ')}
                    {colField ? ` \\ ${colField}` : ''}
                  </th>
                  {hasColPivot
                    ? colHeaders.map((ch) => (
                        <th
                          key={ch}
                          className="sticky top-0 z-20 px-3 py-2 text-right font-semibold whitespace-nowrap"
                          style={{
                            color: theme.mutedTextColor,
                            backgroundColor: thBg,
                            borderBottom: `1px solid ${theme.surfaceBorder}`,
                          }}
                        >
                          {ch}
                        </th>
                      ))
                    : specs.map((sp, sIdx) => (
                        <th
                          key={`sp-${sIdx}`}
                          className="sticky top-0 z-20 px-3 py-2 text-right font-semibold whitespace-nowrap"
                          style={{
                            color: theme.mutedTextColor,
                            backgroundColor: thBg,
                            borderBottom: `1px solid ${theme.surfaceBorder}`,
                          }}
                        >
                          {specHeaderLabel(sp)}
                        </th>
                      ))}
                  {hasColPivot && widget.matrixShowTotals !== false && (
                    <th
                      className="sticky top-0 z-20 px-3 py-2 text-right font-bold whitespace-nowrap"
                      style={{
                        color: theme.textColor,
                        backgroundColor: thBg,
                        borderBottom: `1px solid ${theme.surfaceBorder}`,
                      }}
                    >
                      Total
                    </th>
                  )}
                </tr>
              )}
            </thead>

            <tbody>
              {flatVisibleNodes.map((node) => {
                const isExpandable = node.children.length > 0;
                const isExpanded = effectiveExpanded.has(node.id);
                const isSelected =
                  crossFilter?.field === node.field && crossFilter.value === node.label;
                const isParentRow = node.depth === 0 && hasHierarchy;

                return (
                  <tr
                    key={node.id}
                    onClick={() => {
                      if (!sheet) return;
                      if (isSelected) onCrossFilter(null);
                      else
                        onCrossFilter({
                          sourceWidgetId: widget.id,
                          sheetName: sheet.name,
                          field: node.field,
                          value: node.label,
                        });
                    }}
                    className="cursor-pointer transition-colors hover:bg-sky-500/10"
                    style={{
                      backgroundColor: isSelected
                        ? `${accent}24`
                        : isParentRow
                          ? theme.mode === 'dark'
                            ? 'rgba(255,255,255,0.03)'
                            : 'rgba(15,23,42,0.03)'
                          : undefined,
                    }}
                  >
                    <td
                      className="py-2 pr-3 whitespace-nowrap"
                      style={{
                        paddingLeft: `${10 + node.depth * 18}px`,
                        color: theme.textColor,
                        fontWeight: isExpandable ? 700 : 500,
                        borderBottom: `1px solid ${theme.surfaceBorder}`,
                      }}
                    >
                      <div className="inline-flex items-center gap-1.5">
                        {isExpandable ? (
                          <button
                            type="button"
                            onClick={(e) => {
                              e.stopPropagation();
                              toggleNode(node.id);
                            }}
                            title={isExpanded ? 'Recolher nível' : 'Expandir nível'}
                            className="flex h-4 w-4 items-center justify-center rounded border transition hover:bg-sky-500/20"
                            style={{ borderColor: theme.surfaceBorder, color: accent }}
                          >
                            {isExpanded ? (
                              <ChevronDown className="h-3 w-3" />
                            ) : (
                              <ChevronRight className="h-3 w-3" />
                            )}
                          </button>
                        ) : hasHierarchy ? (
                          <span className="inline-block w-4 text-center text-[10px] opacity-40">
                            •
                          </span>
                        ) : null}
                        <span>{node.label}</span>
                        {isExpandable && (
                          <span className="text-[10px] font-normal opacity-50">
                            ({node.children.length})
                          </span>
                        )}
                      </div>
                    </td>

                    {hasColPivot
                      ? colHeaders.map((ch) =>
                          specs.map((sp, sIdx) => {
                            const val = node.values[ch]?.[sIdx] ?? 0;
                            const fmt = sp.numberFormat || widget.numberFormat;
                            const span =
                              (matrix.maxBySpec[sIdx] ?? 0) - (matrix.minBySpec[sIdx] ?? 0) || 1;
                            const intensity = widget.matrixShowHeatmap
                              ? Math.max(
                                  0.05,
                                  Math.min(
                                    0.42,
                                    ((val - (matrix.minBySpec[sIdx] ?? 0)) / span) * 0.42,
                                  ),
                                )
                              : 0;
                            const grand = matrix.grandTotals[sIdx] ?? 0;
                            return (
                              <td
                                key={`${ch}-${sIdx}`}
                                className="px-3 py-2 text-right font-mono tabular-nums whitespace-nowrap"
                                style={{
                                  color: theme.textColor,
                                  borderBottom: `1px solid ${theme.surfaceBorder}`,
                                  borderLeft:
                                    multiSpecWithPivot && sIdx === 0
                                      ? `1px solid ${theme.surfaceBorder}`
                                      : undefined,
                                  backgroundColor: widget.matrixShowHeatmap
                                    ? `rgba(0, 159, 227, ${intensity.toFixed(2)})`
                                    : undefined,
                                }}
                              >
                                <div>{formatValue(val, fmt)}</div>
                                {widget.matrixShowPercent && grand > 0 && sp.aggregation === 'sum' && (
                                  <div className="text-[10px] opacity-65">
                                    {((val / grand) * 100).toFixed(1).replace('.', ',')}%
                                  </div>
                                )}
                              </td>
                            );
                          }),
                        )
                      : specs.map((sp, sIdx) => {
                          const val = node.rowTotals[sIdx] ?? 0;
                          const fmt = sp.numberFormat || widget.numberFormat;
                          const span =
                            (matrix.maxBySpec[sIdx] ?? 0) - (matrix.minBySpec[sIdx] ?? 0) || 1;
                          const intensity = widget.matrixShowHeatmap
                            ? Math.max(
                                0.05,
                                Math.min(
                                  0.42,
                                  ((val - (matrix.minBySpec[sIdx] ?? 0)) / span) * 0.42,
                                ),
                              )
                            : 0;
                          const grand = matrix.grandTotals[sIdx] ?? 0;
                          return (
                            <td
                              key={`val-${sIdx}`}
                              className="px-3 py-2 text-right font-mono tabular-nums whitespace-nowrap"
                              style={{
                                color: theme.textColor,
                                borderBottom: `1px solid ${theme.surfaceBorder}`,
                                backgroundColor: widget.matrixShowHeatmap
                                  ? `rgba(0, 159, 227, ${intensity.toFixed(2)})`
                                  : undefined,
                              }}
                            >
                              <div>{formatValue(val, fmt)}</div>
                              {widget.matrixShowPercent && grand > 0 && sp.aggregation === 'sum' && (
                                <div className="text-[10px] opacity-65">
                                  {((val / grand) * 100).toFixed(1).replace('.', ',')}%
                                </div>
                              )}
                            </td>
                          );
                        })}

                    {hasColPivot &&
                      widget.matrixShowTotals !== false &&
                      specs.map((sp, sIdx) => {
                        const rTot = node.rowTotals[sIdx] ?? 0;
                        const fmt = sp.numberFormat || widget.numberFormat;
                        const grand = matrix.grandTotals[sIdx] ?? 0;
                        return (
                          <td
                            key={`rtot-${sIdx}`}
                            className="px-3 py-2 text-right font-mono font-bold tabular-nums whitespace-nowrap"
                            style={{
                              color: accent,
                              borderBottom: `1px solid ${theme.surfaceBorder}`,
                              borderLeft:
                                multiSpecWithPivot && sIdx === 0
                                  ? `1px solid ${theme.surfaceBorder}`
                                  : undefined,
                            }}
                          >
                            <div>{formatValue(rTot, fmt)}</div>
                            {widget.matrixShowPercent && grand > 0 && sp.aggregation === 'sum' && (
                              <div className="text-[10px] font-normal opacity-70">
                                {((rTot / grand) * 100).toFixed(1).replace('.', ',')}%
                              </div>
                            )}
                          </td>
                        );
                      })}
                  </tr>
                );
              })}
            </tbody>

            {widget.matrixShowTotals !== false && (
              <tfoot>
                <tr className="font-bold">
                  <td
                    className="sticky bottom-0 z-20 px-3 py-2 whitespace-nowrap"
                    style={{
                      color: theme.textColor,
                      backgroundColor: tfBg,
                      borderTop: `2px solid ${accent}66`,
                      boxShadow: '0 -4px 10px rgba(0, 0, 0, 0.22)',
                    }}
                  >
                    Total Geral
                  </td>
                  {hasColPivot
                    ? colHeaders.map((ch) =>
                        specs.map((sp, sIdx) => (
                          <td
                            key={`ct-${ch}-${sIdx}`}
                            className="sticky bottom-0 z-20 px-3 py-2 text-right font-mono tabular-nums whitespace-nowrap"
                            style={{
                              color: theme.textColor,
                              backgroundColor: tfBg,
                              borderTop: `2px solid ${accent}66`,
                              borderLeft:
                                multiSpecWithPivot && sIdx === 0
                                  ? `1px solid ${theme.surfaceBorder}`
                                  : undefined,
                              boxShadow: '0 -4px 10px rgba(0, 0, 0, 0.22)',
                            }}
                          >
                            {formatValue(
                              matrix.colTotals[ch]?.[sIdx] ?? 0,
                              sp.numberFormat || widget.numberFormat,
                            )}
                          </td>
                        )),
                      )
                    : specs.map((sp, sIdx) => (
                        <td
                          key={`gt-${sIdx}`}
                          className="sticky bottom-0 z-20 px-3 py-2 text-right font-mono tabular-nums whitespace-nowrap"
                          style={{
                            color: accent,
                            backgroundColor: tfBg,
                            borderTop: `2px solid ${accent}66`,
                            boxShadow: '0 -4px 10px rgba(0, 0, 0, 0.22)',
                          }}
                        >
                          {formatValue(
                            matrix.grandTotals[sIdx] ?? 0,
                            sp.numberFormat || widget.numberFormat,
                          )}
                        </td>
                      ))}
                  {hasColPivot &&
                    specs.map((sp, sIdx) => (
                      <td
                        key={`gtp-${sIdx}`}
                        className="sticky bottom-0 z-20 px-3 py-2 text-right font-mono tabular-nums whitespace-nowrap"
                        style={{
                          color: accent,
                          backgroundColor: tfBg,
                          borderTop: `2px solid ${accent}66`,
                          borderLeft:
                            multiSpecWithPivot && sIdx === 0
                              ? `1px solid ${theme.surfaceBorder}`
                              : undefined,
                          boxShadow: '0 -4px 10px rgba(0, 0, 0, 0.22)',
                        }}
                      >
                        {formatValue(
                          matrix.grandTotals[sIdx] ?? 0,
                          sp.numberFormat || widget.numberFormat,
                        )}
                      </td>
                    ))}
                </tr>
              </tfoot>
            )}
          </table>
        )}
      </div>
    </div>
  );
};
