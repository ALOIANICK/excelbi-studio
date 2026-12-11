import {
  ActiveFilter,
  AggregationType,
  ColumnDataType,
  CrossFilter,
  CrossFilterClick,
  MatrixValueSpec,
  NumberFormatType,
  SheetColumn,
  WorkbookSheet,
} from '../types/dashboard';
import { computeDescriptiveStats } from './analyticsEngine';

export const AGGREGATION_LABELS: Record<AggregationType, string> = {
  sum: 'Soma',
  avg: 'Média',
  count: 'Contagem',
  countDistinct: 'Distintos',
  min: 'Mínimo',
  max: 'Máximo',
  median: 'Mediana',
};

export function normalizeSearchText(val: unknown): string {
  return String(val ?? '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase()
    .trim();
}

export function toNumeric(val: unknown): number {
  if (typeof val === 'number') return Number.isFinite(val) ? val : 0;
  if (val === null || val === undefined || val === '') return 0;
  const raw = String(val)
    .trim()
    .replace(/^R\$\s*/i, '')
    .replace(/^US\$\s*/i, '')
    .replace(/\s+/g, '');
  const isPercent = raw.endsWith('%');
  const s = isPercent ? raw.slice(0, -1) : raw;
  let n = NaN;
  if (/^-?\d{1,3}(\.\d{3})+(,\d+)?$/.test(s)) {
    n = Number(s.replace(/\./g, '').replace(',', '.'));
  } else if (/^-?\d+,\d+$/.test(s)) {
    n = Number(s.replace(',', '.'));
  } else {
    n = Number(s);
  }
  if (!Number.isFinite(n)) return 0;
  return isPercent ? n / 100 : n;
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

export function toggleCrossFilter(
  current: CrossFilter[],
  click: CrossFilterClick,
  additive: boolean,
): CrossFilter[] {
  if (!additive) {
    if (
      current.length === 1 &&
      current[0].sourceWidgetId === click.sourceWidgetId &&
      current[0].sheetName === click.sheetName &&
      current[0].field === click.field &&
      current[0].values.length === 1 &&
      current[0].values[0] === click.value
    ) {
      return [];
    }
    return [
      {
        sourceWidgetId: click.sourceWidgetId,
        sheetName: click.sheetName,
        field: click.field,
        values: [click.value],
      },
    ];
  }

  // Modo Shift / Ctrl + Clique: combina seleções na mesma coluna (OU) e entre visuais diferentes (E)
  const idx = current.findIndex(
    (cf) =>
      cf.sourceWidgetId === click.sourceWidgetId &&
      cf.sheetName === click.sheetName &&
      cf.field === click.field,
  );
  if (idx === -1) {
    return [
      ...current,
      {
        sourceWidgetId: click.sourceWidgetId,
        sheetName: click.sheetName,
        field: click.field,
        values: [click.value],
      },
    ];
  }

  const existing = current[idx];
  const nextVals = existing.values.includes(click.value)
    ? existing.values.filter((v) => v !== click.value)
    : [...existing.values, click.value];

  if (nextVals.length === 0) {
    return current.filter((_, i) => i !== idx);
  }
  return current.map((cf, i) => (i === idx ? { ...cf, values: nextVals } : cf));
}

export function getCrossFilterSelectedValues(
  crossFilters: CrossFilter[],
  sheetName: string | undefined,
  field: string | undefined,
): Set<string> {
  const out = new Set<string>();
  if (!sheetName || !field) return out;
  for (const cf of crossFilters) {
    if (cf.sheetName === sheetName && cf.field === field) {
      for (const v of cf.values) out.add(v);
    }
  }
  return out;
}

export function applyFiltersToSheets(
  sheets: WorkbookSheet[],
  activeFilters: ActiveFilter[],
  crossFilters: CrossFilter[] | CrossFilter | null,
  excludeWidgetId?: string,
): WorkbookSheet[] {
  const crossList: CrossFilter[] = !crossFilters
    ? []
    : Array.isArray(crossFilters)
      ? crossFilters
      : [crossFilters];

  return sheets.map((sheet) => {
    const relevantFilters = activeFilters.filter(
      (f) => f.sheetName === sheet.name && f.widgetId !== excludeWidgetId,
    );
    const relevantCross = crossList.filter(
      (cf) =>
        cf.sheetName === sheet.name &&
        cf.sourceWidgetId !== excludeWidgetId &&
        cf.values.length > 0,
    );

    if (relevantFilters.length === 0 && relevantCross.length === 0) return sheet;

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
        if (f.searchQuery && f.searchQuery.trim()) {
          const needle = normalizeSearchText(f.searchQuery);
          const fieldsToSearch =
            f.searchFields && f.searchFields.length > 0 ? f.searchFields : [f.field];
          const matched = fieldsToSearch.some((sf) =>
            normalizeSearchText(row[sf]).includes(needle),
          );
          if (!matched) return false;
        }
      }
      for (const cf of relevantCross) {
        if (!cf.values.includes(String(row[cf.field] ?? ''))) return false;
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

export function compareGroupRowsByField(
  rowsA: Record<string, unknown>[],
  rowsB: Record<string, unknown>[],
  sortField: string,
): number {
  const valsA = rowsA.map((r) => r[sortField]).filter((v) => v !== null && v !== undefined && v !== '');
  const valsB = rowsB.map((r) => r[sortField]).filter((v) => v !== null && v !== undefined && v !== '');
  if (valsA.length === 0 && valsB.length === 0) return 0;
  if (valsA.length === 0) return 1;
  if (valsB.length === 0) return -1;

  // 1. Datas (ISO ou DD/MM/YYYY ou serial Excel) -> ordena pela data mais antiga do grupo
  const datesA = valsA.map(toIsoDateString).filter((d): d is string => Boolean(d)).sort();
  const datesB = valsB.map(toIsoDateString).filter((d): d is string => Boolean(d)).sort();
  if (datesA.length > 0 && datesB.length > 0 && datesA.length >= valsA.length * 0.6 && datesB.length >= valsB.length * 0.6) {
    return datesA[0].localeCompare(datesB[0]);
  }

  // 2. Números (inclui % e R$) -> média do grupo (ex: Mes_Num 1 vs 2 funciona mesmo com contagens diferentes!)
  const isNumLike = (v: unknown): boolean => {
    if (typeof v === 'number') return Number.isFinite(v);
    if (typeof v !== 'string') return false;
    const cleaned = v.trim().replace(/^R\$\s*/i, '').replace(/^US\$\s*/i, '').replace(/%$/, '').replace(/\s+/g, '');
    if (!cleaned) return false;
    if (/^-?\d{1,3}(\.\d{3})+(,\d+)?$/.test(cleaned)) return true;
    if (/^-?\d+,\d+$/.test(cleaned)) return true;
    return Number.isFinite(Number(cleaned));
  };

  if (valsA.every(isNumLike) && valsB.every(isNumLike)) {
    const avgA = valsA.reduce<number>((s, v) => s + toNumeric(v), 0) / valsA.length;
    const avgB = valsB.reduce<number>((s, v) => s + toNumeric(v), 0) / valsB.length;
    return avgA - avgB;
  }

  // 3. Texto com ordenação natural PT-BR
  return String(valsA[0]).localeCompare(String(valsB[0]), 'pt-BR', { numeric: true });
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
  sortByField?: string,
  reverseOrder = false,
): GroupedRow[] {
  const groups = new Map<string, Record<string, unknown>[]>();
  for (const row of rows) {
    const key = String(row[categoryField] ?? '(Vazio)');
    const arr = groups.get(key);
    if (arr) arr.push(row);
    else groups.set(key, [row]);
  }

  let result: (GroupedRow & { _rows: Record<string, unknown>[] })[] = [];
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
    result.push({ label, value, secondaryValue, count: groupRows.length, _rows: groupRows });
  }

  if (sortByField) {
    result.sort((a, b) => compareGroupRowsByField(a._rows, b._rows, sortByField));
  } else if (sortBy === 'value-desc') {
    result.sort((a, b) => b.value - a.value);
  } else if (sortBy === 'value-asc') {
    result.sort((a, b) => a.value - b.value);
  } else if (sortBy === 'label-asc') {
    result.sort((a, b) => a.label.localeCompare(b.label, 'pt-BR', { numeric: true }));
  }

  if (topN && topN > 0 && result.length > topN) {
    result = result.slice(0, topN);
  }
  if (reverseOrder) {
    result.reverse();
  }
  return result.map(({ _rows: _unused, ...rest }) => rest);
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

export interface MatrixTreeNode {
  id: string;
  label: string;
  field: string;
  depth: number;
  rowCount: number;
  /** values[colKey][specIdx] */
  values: Record<string, number[]>;
  /** rowTotals[specIdx] */
  rowTotals: number[];
  children: MatrixTreeNode[];
}

export interface HierarchicalMatrixData {
  rowFields: string[];
  colHeaders: string[];
  hasColPivot: boolean;
  valueSpecs: MatrixValueSpec[];
  nodes: MatrixTreeNode[];
  /** colTotals[colKey][specIdx] */
  colTotals: Record<string, number[]>;
  /** grandTotals[specIdx] */
  grandTotals: number[];
  minBySpec: number[];
  maxBySpec: number[];
}

export function buildHierarchicalMatrix(
  rows: Record<string, unknown>[],
  rowFields: string[],
  colField: string | undefined,
  valueSpecs: MatrixValueSpec[],
  sortBy: 'none' | 'value-desc' | 'value-asc' | 'label-asc' = 'none',
  sortByField?: string,
  reverseOrder = false,
): HierarchicalMatrixData {
  const cleanRowFields = rowFields.filter(Boolean);
  const specs: MatrixValueSpec[] =
    valueSpecs.length > 0
      ? valueSpecs
      : [{ field: '', aggregation: 'sum', numberFormat: 'auto' }];

  const hasColPivot = Boolean(colField);
  const colHeaders = hasColPivot
    ? Array.from(new Set(rows.map((r) => String(r[colField!] ?? '(Vazio)'))))
    : ['__TOTAL__'];

  const minBySpec = specs.map(() => Infinity);
  const maxBySpec = specs.map(() => -Infinity);

  const computeSpecsForRows = (subRows: Record<string, unknown>[]): number[] =>
    specs.map((sp) =>
      subRows.length === 0
        ? 0
        : aggregateValues(
            subRows.map((r) => r[sp.field]),
            sp.aggregation,
          ),
    );

  const buildLevel = (
    subRows: Record<string, unknown>[],
    depth: number,
    parentPath: string,
  ): MatrixTreeNode[] => {
    const field = cleanRowFields[depth];
    if (!field) return [];

    const groups = new Map<string, Record<string, unknown>[]>();
    for (const r of subRows) {
      const key = String(r[field] ?? '(Vazio)');
      const arr = groups.get(key);
      if (arr) arr.push(r);
      else groups.set(key, [r]);
    }

    const nodes: MatrixTreeNode[] = [];
    for (const [label, groupRows] of groups.entries()) {
      const id = parentPath ? `${parentPath}|||${label}` : label;
      const values: Record<string, number[]> = {};

      for (const ch of colHeaders) {
        const colRows = hasColPivot
          ? groupRows.filter((r) => String(r[colField!] ?? '(Vazio)') === ch)
          : groupRows;
        const aggList = computeSpecsForRows(colRows);
        values[ch] = aggList;
        if (colRows.length > 0) {
          aggList.forEach((v, idx) => {
            if (v < minBySpec[idx]) minBySpec[idx] = v;
            if (v > maxBySpec[idx]) maxBySpec[idx] = v;
          });
        }
      }

      const rowTotals = computeSpecsForRows(groupRows);
      const children =
        depth + 1 < cleanRowFields.length ? buildLevel(groupRows, depth + 1, id) : [];

      nodes.push({
        id,
        label,
        field,
        depth,
        rowCount: groupRows.length,
        values,
        rowTotals,
        children,
      });
    }

    if (sortByField) {
      nodes.sort((a, b) =>
        compareGroupRowsByField(groups.get(a.label) ?? [], groups.get(b.label) ?? [], sortByField),
      );
    } else if (sortBy === 'value-desc') {
      nodes.sort((a, b) => (b.rowTotals[0] ?? 0) - (a.rowTotals[0] ?? 0));
    } else if (sortBy === 'value-asc') {
      nodes.sort((a, b) => (a.rowTotals[0] ?? 0) - (b.rowTotals[0] ?? 0));
    } else if (sortBy === 'label-asc') {
      nodes.sort((a, b) => a.label.localeCompare(b.label, 'pt-BR', { numeric: true }));
    }
    if (reverseOrder) {
      nodes.reverse();
    }

    return nodes;
  };

  const nodes = cleanRowFields.length > 0 ? buildLevel(rows, 0, '') : [];

  const colTotals: Record<string, number[]> = {};
  for (const ch of colHeaders) {
    const colRows = hasColPivot
      ? rows.filter((r) => String(r[colField!] ?? '(Vazio)') === ch)
      : rows;
    colTotals[ch] = computeSpecsForRows(colRows);
  }

  const grandTotals = computeSpecsForRows(rows);

  return {
    rowFields: cleanRowFields,
    colHeaders,
    hasColPivot,
    valueSpecs: specs,
    nodes,
    colTotals,
    grandTotals,
    minBySpec: minBySpec.map((v) => (Number.isFinite(v) ? v : 0)),
    maxBySpec: maxBySpec.map((v) => (Number.isFinite(v) ? v : 0)),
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
      // No Excel e no Power BI, 935% é armazenado como 9.35 -> sempre multiplicar por 100!
      return (
        (value * 100).toLocaleString('pt-BR', {
          maximumFractionDigits: 1,
        }) + '%'
      );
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
