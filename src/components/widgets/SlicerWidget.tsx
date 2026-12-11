import React, { useEffect, useMemo, useState } from 'react';
import { Calendar, FilterX, Search, X } from 'lucide-react';
import {
  ActiveFilter,
  DashboardTheme,
  DashboardWidget,
  WorkbookSheet,
} from '../../types/dashboard';
import {
  formatValue,
  normalizeSearchText,
  toIsoDateString,
  toNumeric,
} from '../../engine/dataProcessor';

interface Props {
  widget: DashboardWidget;
  rawSheets: WorkbookSheet[];
  theme: DashboardTheme;
  activeFilter?: ActiveFilter;
  onChangeFilter: (filter: ActiveFilter | null) => void;
}

export const SlicerWidget: React.FC<Props> = ({
  widget,
  rawSheets,
  theme,
  activeFilter,
  onChangeFilter,
}) => {
  const sheet = useMemo(
    () =>
      rawSheets.find((s) => s.name === widget.sheetName) ??
      rawSheets.find((s) => s.integrated) ??
      rawSheets[0],
    [rawSheets, widget.sheetName],
  );

  const field = widget.slicerField || widget.categoryField || sheet?.columns[0]?.name || '';
  const mode = widget.slicerMode || 'buttons';
  const accent = widget.style.accentColor || theme.accentColor;
  const [searchQuery, setSearchQuery] = useState(activeFilter?.searchQuery ?? '');

  // Sincroniza quando o usuário limpa todos os filtros externamente
  useEffect(() => {
    if (mode === 'search' && !activeFilter?.searchQuery && !activeFilter?.values?.length && searchQuery) {
      setSearchQuery('');
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [activeFilter?.searchQuery, activeFilter?.values, mode]);

  const uniqueValues = useMemo(() => {
    if (!sheet || !field) return [];
    return Array.from(
      new Set(sheet.rows.map((r) => String(r[field] ?? '')).filter((v) => v !== '')),
    ).sort((a, b) => a.localeCompare(b, 'pt-BR'));
  }, [sheet, field]);

  const visibleValues = useMemo(() => {
    if (!searchQuery.trim()) return uniqueValues;
    const needle = normalizeSearchText(searchQuery);
    return uniqueValues.filter((v) => normalizeSearchText(v).includes(needle));
  }, [uniqueValues, searchQuery]);

  const numericBounds = useMemo(() => {
    if (!sheet || !field) return { min: 0, max: 100 };
    const nums = sheet.rows.map((r) => toNumeric(r[field])).filter(Number.isFinite);
    if (nums.length === 0) return { min: 0, max: 100 };
    return { min: Math.min(...nums), max: Math.max(...nums) };
  }, [sheet, field]);

  const dateBounds = useMemo(() => {
    if (!sheet || !field) return { min: '', max: '', year: '2026' };
    const dates = sheet.rows
      .map((r) => toIsoDateString(r[field]))
      .filter((d): d is string => Boolean(d))
      .sort();
    if (dates.length === 0) return { min: '', max: '', year: String(new Date().getFullYear()) };
    return {
      min: dates[0],
      max: dates[dates.length - 1],
      year: dates[dates.length - 1].slice(0, 4),
    };
  }, [sheet, field]);

  const selectedValues = activeFilter?.values ?? [];

  const toggleValue = (val: string) => {
    if (!sheet) return;
    const next = selectedValues.includes(val)
      ? selectedValues.filter((v) => v !== val)
      : [...selectedValues, val];
    if (next.length === 0) {
      onChangeFilter(null);
    } else {
      onChangeFilter({
        widgetId: widget.id,
        sheetName: sheet.name,
        field,
        values: next,
        global: widget.slicerGlobal !== false,
      });
    }
  };

  const applyDateRange = (start: string, end: string) => {
    if (!sheet) return;
    if (!start && !end) {
      onChangeFilter(null);
      return;
    }
    onChangeFilter({
      widgetId: widget.id,
      sheetName: sheet.name,
      field,
      dateRange: [start, end],
      global: widget.slicerGlobal !== false,
    });
  };

  if (!sheet || !field) {
    return <div className="text-xs opacity-60">Selecione uma aba e coluna para o filtro.</div>;
  }

  const currentStart = activeFilter?.dateRange?.[0] ?? dateBounds.min;
  const currentEnd = activeFilter?.dateRange?.[1] ?? dateBounds.max;
  const hasActiveDate = Boolean(activeFilter?.dateRange);

  return (
    <div className="flex h-full flex-col justify-center gap-1.5">
      {mode === 'search' ? (
        <div className="flex h-full flex-col justify-center gap-1.5">
          <div className="flex items-center gap-1.5">
            <div
              className="flex min-w-0 flex-1 items-center gap-1.5 rounded-lg border px-2.5 py-1.5 transition"
              style={{
                borderColor:
                  searchQuery.trim() || selectedValues.length > 0 ? accent : theme.surfaceBorder,
                backgroundColor: theme.mode === 'dark' ? 'rgba(2,6,23,0.55)' : '#f8fafc',
              }}
            >
              <Search className="h-3.5 w-3.5 shrink-0 opacity-60" style={{ color: accent }} />
              <input
                value={searchQuery}
                onChange={(e) => {
                  const val = e.target.value;
                  setSearchQuery(val);
                  if (!val.trim()) {
                    onChangeFilter(null);
                  } else {
                    onChangeFilter({
                      widgetId: widget.id,
                      sheetName: sheet.name,
                      field,
                      searchQuery: val,
                      global: widget.slicerGlobal !== false,
                    });
                  }
                }}
                placeholder={`Pesquisar ${field}...`}
                className="w-full min-w-0 bg-transparent text-xs outline-none"
                style={{ color: theme.textColor }}
              />
              {(searchQuery || selectedValues.length > 0) && (
                <button
                  type="button"
                  onClick={() => {
                    setSearchQuery('');
                    onChangeFilter(null);
                  }}
                  className="rounded p-0.5 opacity-70 hover:opacity-100"
                  title="Limpar pesquisa"
                >
                  <X className="h-3.5 w-3.5" />
                </button>
              )}
            </div>
            <span
              className="shrink-0 rounded-md border px-1.5 py-1 text-[10px] font-semibold whitespace-nowrap"
              style={{
                borderColor: theme.surfaceBorder,
                color: searchQuery.trim() ? accent : theme.mutedTextColor,
              }}
            >
              {visibleValues.length}/{uniqueValues.length}
            </span>
          </div>

          {/* Sugestões clicáveis que combinam com a pesquisa (ou itens selecionados) */}
          {(searchQuery.trim() || selectedValues.length > 0) && (
            <div className="flex max-h-16 flex-wrap items-center gap-1 overflow-auto">
              {visibleValues.length === 0 ? (
                <span className="text-[11px] opacity-60">Nenhum resultado para &ldquo;{searchQuery}&rdquo;</span>
              ) : (
                visibleValues.slice(0, 18).map((v) => {
                  const isPicked = selectedValues.includes(v);
                  return (
                    <button
                      key={v}
                      type="button"
                      onClick={() => {
                        if (isPicked) {
                          setSearchQuery('');
                          onChangeFilter(null);
                        } else {
                          setSearchQuery(v);
                          onChangeFilter({
                            widgetId: widget.id,
                            sheetName: sheet.name,
                            field,
                            values: [v],
                            global: widget.slicerGlobal !== false,
                          });
                        }
                      }}
                      className="rounded-md border px-2 py-0.5 text-[10px] font-medium transition"
                      style={{
                        backgroundColor: isPicked ? accent : `${accent}16`,
                        borderColor: isPicked ? accent : `${accent}44`,
                        color: isPicked ? '#ffffff' : theme.textColor,
                      }}
                    >
                      {v}
                    </button>
                  );
                })
              )}
            </div>
          )}
        </div>
      ) : mode === 'dateRange' ? (
        <div className="flex flex-col gap-1.5">
          <div className="flex items-center gap-1.5">
            <div
              className="flex flex-1 items-center gap-1 rounded-lg border px-2 py-1"
              style={{
                borderColor: hasActiveDate ? accent : theme.surfaceBorder,
                backgroundColor: theme.mode === 'dark' ? 'rgba(2,6,23,0.5)' : '#f8fafc',
              }}
            >
              <Calendar className="h-3 w-3 shrink-0 opacity-60" />
              <input
                type="date"
                value={currentStart}
                min={dateBounds.min || undefined}
                max={currentEnd || dateBounds.max || undefined}
                onChange={(e) => applyDateRange(e.target.value, currentEnd)}
                className="w-full bg-transparent text-[11px] font-medium outline-none"
                style={{
                  color: theme.textColor,
                  colorScheme: theme.mode === 'dark' ? 'dark' : 'light',
                }}
                title="Data inicial"
              />
            </div>

            <span className="text-[10px] opacity-60">até</span>

            <div
              className="flex flex-1 items-center gap-1 rounded-lg border px-2 py-1"
              style={{
                borderColor: hasActiveDate ? accent : theme.surfaceBorder,
                backgroundColor: theme.mode === 'dark' ? 'rgba(2,6,23,0.5)' : '#f8fafc',
              }}
            >
              <Calendar className="h-3 w-3 shrink-0 opacity-60" />
              <input
                type="date"
                value={currentEnd}
                min={currentStart || dateBounds.min || undefined}
                max={dateBounds.max || undefined}
                onChange={(e) => applyDateRange(currentStart, e.target.value)}
                className="w-full bg-transparent text-[11px] font-medium outline-none"
                style={{
                  color: theme.textColor,
                  colorScheme: theme.mode === 'dark' ? 'dark' : 'light',
                }}
                title="Data final"
              />
            </div>

            {hasActiveDate && (
              <button
                onClick={() => onChangeFilter(null)}
                className="rounded-lg border p-1 hover:bg-rose-500/20"
                style={{ borderColor: theme.surfaceBorder }}
                title="Limpar filtro de data"
              >
                <FilterX className="h-3.5 w-3.5 text-rose-400" />
              </button>
            )}
          </div>

          {/* Atalhos rápidos de período */}
          <div className="flex flex-wrap items-center gap-1">
            {[
              { label: 'Tudo', start: '', end: '' },
              { label: '1º Tri', start: `${dateBounds.year}-01-01`, end: `${dateBounds.year}-03-31` },
              { label: '2º Tri', start: `${dateBounds.year}-04-01`, end: `${dateBounds.year}-06-30` },
              { label: '3º Tri', start: `${dateBounds.year}-07-01`, end: `${dateBounds.year}-09-30` },
              { label: '4º Tri', start: `${dateBounds.year}-10-01`, end: `${dateBounds.year}-12-31` },
              { label: '1º Sem', start: `${dateBounds.year}-01-01`, end: `${dateBounds.year}-06-30` },
              { label: '2º Sem', start: `${dateBounds.year}-07-01`, end: `${dateBounds.year}-12-31` },
            ].map((preset) => {
              const isPresetActive =
                preset.label === 'Tudo'
                  ? !hasActiveDate
                  : activeFilter?.dateRange?.[0] === preset.start &&
                    activeFilter?.dateRange?.[1] === preset.end;
              return (
                <button
                  key={preset.label}
                  onClick={() =>
                    preset.label === 'Tudo'
                      ? onChangeFilter(null)
                      : applyDateRange(preset.start, preset.end)
                  }
                  className="rounded-md border px-1.5 py-0.5 text-[10px] font-medium transition"
                  style={{
                    backgroundColor: isPresetActive ? accent : 'transparent',
                    borderColor: isPresetActive ? accent : theme.surfaceBorder,
                    color: isPresetActive ? '#ffffff' : theme.mutedTextColor,
                  }}
                >
                  {preset.label}
                </button>
              );
            })}
          </div>
        </div>
      ) : mode === 'range' ? (
        <div className="flex flex-col gap-2 px-1">
          <div className="flex items-center justify-between text-[11px] font-mono">
            <span>{formatValue(activeFilter?.range?.[0] ?? numericBounds.min, widget.numberFormat)}</span>
            <span>{formatValue(activeFilter?.range?.[1] ?? numericBounds.max, widget.numberFormat)}</span>
          </div>
          <div className="flex items-center gap-2">
            <input
              type="range"
              min={numericBounds.min}
              max={numericBounds.max}
              value={activeFilter?.range?.[0] ?? numericBounds.min}
              onChange={(e) => {
                const low = Number(e.target.value);
                const high = Math.max(low, activeFilter?.range?.[1] ?? numericBounds.max);
                onChangeFilter({
                  widgetId: widget.id,
                  sheetName: sheet.name,
                  field,
                  range: [low, high],
                  global: widget.slicerGlobal !== false,
                });
              }}
              className="w-full accent-indigo-500"
            />
            <input
              type="range"
              min={numericBounds.min}
              max={numericBounds.max}
              value={activeFilter?.range?.[1] ?? numericBounds.max}
              onChange={(e) => {
                const high = Number(e.target.value);
                const low = Math.min(high, activeFilter?.range?.[0] ?? numericBounds.min);
                onChangeFilter({
                  widgetId: widget.id,
                  sheetName: sheet.name,
                  field,
                  range: [low, high],
                  global: widget.slicerGlobal !== false,
                });
              }}
              className="w-full accent-indigo-500"
            />
          </div>
        </div>
      ) : mode === 'dropdown' ? (
        <div className="flex items-center gap-2">
          <select
            value={selectedValues[0] ?? ''}
            onChange={(e) => {
              const v = e.target.value;
              if (!v) onChangeFilter(null);
              else
                onChangeFilter({
                  widgetId: widget.id,
                  sheetName: sheet.name,
                  field,
                  values: [v],
                  global: widget.slicerGlobal !== false,
                });
            }}
            className="w-full rounded-lg border px-2.5 py-1.5 text-xs outline-none"
            style={{
              backgroundColor: theme.mode === 'dark' ? '#0f172a' : '#ffffff',
              borderColor: theme.surfaceBorder,
              color: theme.textColor,
            }}
          >
            <option value="">Todos ({uniqueValues.length})</option>
            {uniqueValues.map((v) => (
              <option key={v} value={v}>
                {v}
              </option>
            ))}
          </select>
          {selectedValues.length > 0 && (
            <button
              onClick={() => onChangeFilter(null)}
              className="rounded-lg border p-1.5 hover:bg-rose-500/20"
              style={{ borderColor: theme.surfaceBorder }}
              title="Limpar filtro"
            >
              <FilterX className="h-3.5 w-3.5 text-rose-400" />
            </button>
          )}
        </div>
      ) : mode === 'list' ? (
        <div className="flex h-full flex-col gap-1.5">
          {uniqueValues.length > 8 && (
            <div
              className="flex items-center gap-1.5 rounded-lg border px-2 py-1"
              style={{
                borderColor: theme.surfaceBorder,
                backgroundColor: theme.mode === 'dark' ? 'rgba(2,6,23,0.45)' : '#f8fafc',
              }}
            >
              <Search className="h-3 w-3 opacity-50" />
              <input
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
                placeholder="Buscar opção..."
                className="w-full bg-transparent text-[11px] outline-none"
                style={{ color: theme.textColor }}
              />
            </div>
          )}
          <div className="flex min-h-0 flex-1 flex-col gap-1 overflow-auto pr-1">
            {visibleValues.map((v) => {
              const active = selectedValues.includes(v);
              return (
                <label
                  key={v}
                  className="flex cursor-pointer items-center gap-2 rounded-lg px-2 py-1 text-xs transition-colors hover:bg-indigo-500/10"
                  style={{
                    backgroundColor: active ? `${accent}22` : undefined,
                    color: theme.textColor,
                  }}
                >
                  <input
                    type="checkbox"
                    checked={active}
                    onChange={() => toggleValue(v)}
                    className="accent-indigo-500"
                  />
                  <span className="truncate">{v}</span>
                </label>
              );
            })}
          </div>
        </div>
      ) : (
        <div className="flex flex-wrap items-center gap-1.5 overflow-auto">
          <button
            onClick={() => onChangeFilter(null)}
            className="rounded-lg border px-2.5 py-1 text-xs font-medium transition-all"
            style={{
              backgroundColor: selectedValues.length === 0 ? accent : 'transparent',
              borderColor: selectedValues.length === 0 ? accent : theme.surfaceBorder,
              color: selectedValues.length === 0 ? '#ffffff' : theme.mutedTextColor,
            }}
          >
            Todos
          </button>
          {visibleValues.map((v) => {
            const active = selectedValues.includes(v);
            return (
              <button
                key={v}
                onClick={() => toggleValue(v)}
                className="rounded-lg border px-2.5 py-1 text-xs font-medium transition-all hover:opacity-100"
                style={{
                  backgroundColor: active ? accent : 'transparent',
                  borderColor: active ? accent : theme.surfaceBorder,
                  color: active ? '#ffffff' : theme.textColor,
                  opacity: active || selectedValues.length === 0 ? 1 : 0.65,
                }}
              >
                {v}
              </button>
            );
          })}
        </div>
      )}
    </div>
  );
};
