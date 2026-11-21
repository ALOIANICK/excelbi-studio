import {
  ActiveFilter,
  AggregationType,
  ColumnDataType,
  CrossFilter,
  NumberFormatType,
  SheetColumn,
  WorkbookSheet,
} from '../types/dashboard';
import { computeDescriptiveStats } from './analyticsEngine';

export function toNumeric(val: unknown): number {
  if (typeof val === 'number') return Number.isFinite(val) ? val : 0;
  if (val === null || val === undefined || val === '') return 0;
  const s = String(val)
    .trim()
    .replace(/^R\$\s*/i, '')
    .replace(/\s+/g, '');
  if (/^-?\d{1,3}(\.\d{3})+(,\d+)?$/.test(s)) {
    const n = Number(s.replace(/\./g, '').replace(',', '.'));
    return Number.isFinite(n) ? n : 0;
  }
  if (/^-?\d+,\d+$/.test(s)) {
    const n = Number(s.replace(',', '.'));
    return Number.isFinite(n) ? n : 0;
  }
  const n = Number(s.replace('%', ''));
  return Number.isFinite(n) ? (s.endsWith('%') ? n / 100 : n) : 0;
}

export function inferSheetColumns(rows: Record<string, unknown>[]): SheetColumn[] {
  if (rows.length === 0) return [];
  const keys = Array.from(new Set(rows.flatMap((r) => Object.keys(r))));

  return keys.map((name) => {
    const samples = rows
      .map((r) => r[name])
      .filter((v) => v !== null && v !== undefined && v !== '')
      .slice(0, 30);

    let numHits = 0;
    let dateHits = 0;
    let boolHits = 0;

    for (const v of samples) {
      if (typeof v === 'boolean') {
        boolHits++;
      } else if (typeof v === 'number' && Number.isFinite(v)) {
        numHits++;
      } else if (v instanceof Date) {
        dateHits++;
      } else if (typeof v === 'string') {
        const trimmed = v.trim();
        if (/^-?[\d.,]+%?$/.test(trimmed.replace(/^R\$\s*/i, ''))) {
          numHits++;
        } else if (
          /^\d{4}-\d{2}-\d{2}/.test(trimmed) ||
          /^\d{2}\/\d{2}\/\d{4}$/.test(trimmed)
        ) {
          dateHits++;
        }
      }
    }

    let type: ColumnDataType = 'string';
    const total = Math.max(1, samples.length);
    if (boolHits / total >= 0.8) type = 'boolean';
    else if (numHits / total >= 0.75) type = 'number';
    else if (dateHits / total >= 0.75) type = 'date';

    return {
      name,
      type,
      sampleValues: samples.slice(0, 5),
    };
  });
}

export function toIsoDateString(val: unknown): string | null {
  if (val === null || val === undefined || val === '') return null;
  if (val instanceof Date && !Number.isNaN(val.getTime())) {
    return val.toISOString().slice(0, 10);
  }
  const s = String(val).trim();
  // YYYY-MM-DD
  const iso = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (iso) return `${iso[1]}-${iso[2]}-${iso[3]}`;
  // DD/MM/YYYY
  const br = s.match(/^(\d{2})\/(\d{2})\/(\d{4})$/);
  if (br) return `${br[3]}-${br[2]}-${br[1]}`;
  // Excel serial date (roughly between 1980 and 2100)
  if (typeof val === 'number' && val > 29000 && val < 75000) {
    const ms = (val - 25569) * 86400 * 1000;
    const d = new Date(ms);
    if (!Number.isNaN(d.getTime())) return d.toISOString().slice(0, 10);
  }
  const parsed = Date.parse(s);
  if (!Number.isNaN(parsed)) {
    return new Date(parsed).toISOString().slice(0, 10);
  }
  return null;
}

export function applyFiltersToSheets(
  sheets: WorkbookSheet[],
  activeFilters: ActiveFilter[],
  crossFilter: CrossFilter | null,
  excludeWidgetId?: string,
): WorkbookSheet[] {
  return sheets.map((sheet) => {
    const relevantFilters = activeFilters.filter(
      (f) => f.sheetName === sheet.name && f.widgetId !== excludeWidgetId,
    );
    const hasCross =
      crossFilter &&
      crossFilter.sheetName === sheet.name &&
      crossFilter.sourceWidgetId !== excludeWidgetId;

    if (relevantFilters.length === 0 && !hasCross) return sheet;

    const filteredRows = sheet.rows.filter((row) => {
      for (const f of relevantFilters) {
        const val = row[f.field];
        if (f.values && f.values.length > 0) {
          if (!f.values.includes(String(val ?? ''))) return false;
        }
        if (f.range) {
          const num = toNumeric(val);
          if (num < f.range[0] || num > f.range[1]) return false;
        }
        if (f.dateRange) {
          const [startDate, endDate] = f.dateRange;
          const rowIso = toIsoDateString(val);
          if (!rowIso) return false;
          if (startDate && rowIso < startDate) return false;
          if (endDate && rowIso > endDate) return false;
        }
      }
      if (hasCross && crossFilter) {
        if (String(row[crossFilter.field] ?? '') !== crossFilter.value) return false;
      }
      return true;
    });

    return {
      ...sheet,
      rows: filteredRows,
    };
  });
}

export function aggregateValues(values: unknown[], agg: AggregationType): number {
  if (agg === 'count') {
    return values.filter((v) => v !== null && v !== undefined && v !== '').length;
  }
  if (agg === 'countDistinct') {
    return new Set(
      values.filter((v) => v !== null && v !== undefined && v !== '').map((v) => String(v)),
    ).size;
  }

  const nums = values
    .filter((v) => v !== null && v !== undefined && v !== '')
    .map(toNumeric)
    .filter((n) => Number.isFinite(n));

  if (nums.length === 0) return 0;

  switch (agg) {
    case 'sum':
      return nums.reduce((s, v) => s + v, 0);
    case 'avg':
      return nums.reduce((s, v) => s + v, 0) / nums.length;
    case 'min':
      return Math.min(...nums);
    case 'max':
      return Math.max(...nums);
    case 'median':
      return computeDescriptiveStats(nums).median;
    default:
      return 0;
  }
}

export interface GroupedRow {
  label: string;
  value: number;
  secondaryValue?: number;
  count: number;
}

export function groupAndAggregate(
  rows: Record<string, unknown>[],
  categoryField: string,
  valueField: string,
  aggregation: AggregationType,
  secondaryValueField?: string,
  secondaryAggregation: AggregationType = 'avg',
  sortBy: 'none' | 'value-desc' | 'value-asc' | 'label-asc' = 'none',
  topN?: number,
): GroupedRow[] {
  const groups = new Map<string, Record<string, unknown>[]>();
  for (const row of rows) {
    const key = String(row[categoryField] ?? '(Vazio)');
    const arr = groups.get(key);
    if (arr) arr.push(row);
    else groups.set(key, [row]);
  }

  let result: GroupedRow[] = [];
  for (const [label, groupRows] of groups.entries()) {
    const value = aggregateValues(
      groupRows.map((r) => r[valueField]),
      aggregation,
    );
    const secondaryValue = secondaryValueField
      ? aggregateValues(
          groupRows.map((r) => r[secondaryValueField]),
          secondaryAggregation,
        )
      : undefined;
    result.push({ label, value, secondaryValue, count: groupRows.length });
  }

  if (sortBy === 'value-desc') result.sort((a, b) => b.value - a.value);
  else if (sortBy === 'value-asc') result.sort((a, b) => a.value - b.value);
  else if (sortBy === 'label-asc') result.sort((a, b) => a.label.localeCompare(b.label, 'pt-BR'));

  if (topN && topN > 0 && result.length > topN) {
    result = result.slice(0, topN);
  }
  return result;
}

export interface MatrixPivotData {
  rowHeaders: string[];
  colHeaders: string[];
  cells: Record<string, Record<string, number>>;
  rowTotals: Record<string, number>;
  colTotals: Record<string, number>;
  grandTotal: number;
  minCell: number;
  maxCell: number;
}

export function buildMatrixPivot(
  rows: Record<string, unknown>[],
  rowField: string,
  colField: string | undefined,
  valueField: string,
  aggregation: AggregationType,
): MatrixPivotData {
  const rowSet = new Set<string>();
  const colSet = new Set<string>();
  const bucket = new Map<string, unknown[]>();

  for (const r of rows) {
    const rk = String(r[rowField] ?? '(Vazio)');
    const ck = colField ? String(r[colField] ?? '(Vazio)') : 'Total';
    rowSet.add(rk);
    colSet.add(ck);
    const k = `${rk}|||${ck}`;
    const arr = bucket.get(k);
    if (arr) arr.push(r[valueField]);
    else bucket.set(k, [r[valueField]]);
  }

  const rowHeaders = Array.from(rowSet);
  const colHeaders = Array.from(colSet);
  const cells: Record<string, Record<string, number>> = {};
  const rowTotals: Record<string, number> = {};
  const colTotals: Record<string, number> = {};
  let minCell = Infinity;
  let maxCell = -Infinity;

  for (const rk of rowHeaders) {
    cells[rk] = {};
    const allRowVals: unknown[] = [];
    for (const ck of colHeaders) {
      const vals = bucket.get(`${rk}|||${ck}`) ?? [];
      const aggVal = vals.length ? aggregateValues(vals, aggregation) : 0;
      cells[rk][ck] = aggVal;
      if (vals.length) {
        if (aggVal < minCell) minCell = aggVal;
        if (aggVal > maxCell) maxCell = aggVal;
      }
      allRowVals.push(...vals);
    }
    rowTotals[rk] = aggregateValues(allRowVals, aggregation);
  }

  for (const ck of colHeaders) {
    const allColVals: unknown[] = [];
    for (const rk of rowHeaders) {
      const vals = bucket.get(`${rk}|||${ck}`) ?? [];
      allColVals.push(...vals);
    }
    colTotals[ck] = aggregateValues(allColVals, aggregation);
  }

  const grandTotal = aggregateValues(
    rows.map((r) => r[valueField]),
    aggregation,
  );

  return {
    rowHeaders,
    colHeaders,
    cells,
    rowTotals,
    colTotals,
    grandTotal,
    minCell: Number.isFinite(minCell) ? minCell : 0,
    maxCell: Number.isFinite(maxCell) ? maxCell : 0,
  };
}

export function formatValue(
  value: number | string | boolean | null | undefined,
  format: NumberFormatType = 'auto',
): string {
  if (value === null || value === undefined) return '—';
  if (typeof value === 'boolean') return value ? 'Sim' : 'Não';
  if (typeof value === 'string') return value;
  if (!Number.isFinite(value)) return '—';

  switch (format) {
    case 'currency-brl':
      return value.toLocaleString('pt-BR', {
        style: 'currency',
        currency: 'BRL',
        maximumFractionDigits: Math.abs(value) >= 1000 ? 0 : 2,
      });
    case 'currency-usd':
      return value.toLocaleString('en-US', {
        style: 'currency',
        currency: 'USD',
        maximumFractionDigits: Math.abs(value) >= 1000 ? 0 : 2,
      });
    case 'percent':
      return (value * (Math.abs(value) <= 2 ? 100 : 1)).toLocaleString('pt-BR', {
        maximumFractionDigits: 1,
      }) + '%';
    case 'compact': {
      const abs = Math.abs(value);
      if (abs >= 1_000_000_000) return `${(value / 1_000_000_000).toLocaleString('pt-BR', { maximumFractionDigits: 2 })}B`;
      if (abs >= 1_000_000) return `${(value / 1_000_000).toLocaleString('pt-BR', { maximumFractionDigits: 2 })}M`;
      if (abs >= 1_000) return `${(value / 1_000).toLocaleString('pt-BR', { maximumFractionDigits: 1 })}K`;
      return value.toLocaleString('pt-BR', { maximumFractionDigits: 1 });
    }
    case 'integer':
      return Math.round(value).toLocaleString('pt-BR');
    case 'decimal2':
      return value.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
    case 'auto':
    default:
      if (Math.abs(value) >= 1000) {
        return value.toLocaleString('pt-BR', { maximumFractionDigits: 1 });
      }
      return value.toLocaleString('pt-BR', { maximumFractionDigits: 2 });
  }
}
