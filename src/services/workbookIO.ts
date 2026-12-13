import * as XLSX from 'xlsx';
import { DashboardProject, WorkbookSheet } from '../types/dashboard';
import {
  buildMatrixPivot,
  formatValue,
  groupAndAggregate,
  inferSheetColumns,
} from '../engine/dataProcessor';
import { evaluateExcelFormula } from '../engine/formulaEngine';
import { computeRegression } from '../engine/analyticsEngine';
import { EncryptedEnvelope, encryptJsonPayload } from './cryptoService';

export async function parseExcelFileToSheets(file: File): Promise<WorkbookSheet[]> {
  const buffer = await file.arrayBuffer();
  const wb = XLSX.read(buffer, { type: 'array', cellDates: true });

  const sheets: WorkbookSheet[] = [];
  for (const name of wb.SheetNames) {
    if (name.startsWith('_ExcelBI_')) continue;
    const ws = wb.Sheets[name];
    const jsonRows = XLSX.utils.sheet_to_json<Record<string, unknown>>(ws, {
      defval: '',
      raw: true,
    });

    // Normalize Date objects to ISO YYYY-MM-DD strings
    const normalizedRows = jsonRows.map((row) => {
      const out: Record<string, unknown> = {};
      for (const [k, v] of Object.entries(row)) {
        if (v instanceof Date && !Number.isNaN(v.getTime())) {
          out[k] = v.toISOString().slice(0, 10);
        } else {
          out[k] = v;
        }
      }
      return out;
    });

    sheets.push({
      id: `sheet-${name}-${Math.random().toString(36).slice(2, 7)}`,
      name,
      columns: inferSheetColumns(normalizedRows),
      rows: normalizedRows,
      integrated: normalizedRows.length > 0,
      lastSyncedAt: new Date().toISOString(),
    });
  }

  return sheets;
}

export interface ExcelExportOptions {
  mode: 'with-bases' | 'dash-only';
  password?: string;
  fileName?: string;
}

function buildSummaryAoA(project: DashboardProject): (string | number)[][] {
  const integratedSheets = project.sheets.filter((s) => s.integrated);
  const aoa: (string | number)[][] = [
    [`${project.name} — Dashboard Executivo (ExcelBI Studio)`],
    [
      `Gerado em: ${new Date().toLocaleString('pt-BR')}`,
      '',
      `Modo: ${project.pages.length} página(s)`,
      '',
      project.security.enabled ? '🔒 Protegido por Senha AES-256' : 'Acesso Livre',
    ],
    [],
  ];

  for (const page of project.pages) {
    aoa.push([`=== PÁGINA: ${page.name.toUpperCase()} ===`]);
    aoa.push([]);

    // 1. KPIs da página
    const kpis = page.widgets.filter((w) => w.type === 'kpi');
    if (kpis.length > 0) {
      aoa.push(['Indicador (KPI)', 'Valor Atual', 'Fórmula / Métrica']);
      for (const kpi of kpis) {
        let val: number | string | boolean | null = null;
        if (kpi.useExcelFormula && kpi.excelFormula) {
          val = evaluateExcelFormula(kpi.excelFormula, integratedSheets, kpi.sheetName).value;
        } else {
          const sheet = integratedSheets.find((s) => s.name === kpi.sheetName) ?? integratedSheets[0];
          if (sheet && kpi.valueField) {
            const grouped = groupAndAggregate(
              sheet.rows.map((r) => ({ __all: 'Total', ...r })),
              '__all',
              kpi.valueField,
              kpi.aggregation,
            );
            val = grouped[0]?.value ?? 0;
          }
        }
        aoa.push([
          kpi.title,
          formatValue(val, kpi.numberFormat),
          kpi.useExcelFormula && kpi.excelFormula
            ? kpi.excelFormula
            : `${kpi.aggregation.toUpperCase()}(${kpi.sheetName ?? ''}[${kpi.valueField ?? ''}])`,
        ]);
      }
      aoa.push([]);
    }

    // 2. Gráficos + Regressões + Matrizes da página
    for (const w of page.widgets) {
      const sheet = integratedSheets.find((s) => s.name === w.sheetName) ?? integratedSheets[0];
      if (!sheet) continue;

      if (w.type === 'matrix' && w.matrixRowField && w.valueField) {
        const pivot = buildMatrixPivot(
          sheet.rows,
          w.matrixRowField,
          w.matrixColField,
          w.valueField,
          w.aggregation,
        );
        aoa.push([`[MATRIZ] ${w.title}`]);
        aoa.push([w.matrixRowField, ...pivot.colHeaders, 'Total Linha']);
        for (const rh of pivot.rowHeaders) {
          aoa.push([
            rh,
            ...pivot.colHeaders.map((ch) => Number((pivot.cells[rh][ch] ?? 0).toFixed(2))),
            Number((pivot.rowTotals[rh] ?? 0).toFixed(2)),
          ]);
        }
        aoa.push([
          'Total Geral',
          ...pivot.colHeaders.map((ch) => Number((pivot.colTotals[ch] ?? 0).toFixed(2))),
          Number(pivot.grandTotal.toFixed(2)),
        ]);
        aoa.push([]);
      } else if (
        ['bar', 'horizontalBar', 'line', 'area', 'combo', 'pie', 'donut', 'funnel', 'treemap'].includes(
          w.type,
        ) &&
        w.categoryField &&
        w.valueField
      ) {
        const grouped = groupAndAggregate(
          sheet.rows,
          w.categoryField,
          w.valueField,
          w.aggregation,
          w.secondaryValueField,
          w.secondaryAggregation,
          w.sortBy,
          w.topN,
        );
        aoa.push([`[GRÁFICO] ${w.title}`]);
        const headers = [w.categoryField, w.valueField];
        if (w.secondaryValueField) headers.push(w.secondaryValueField);
        aoa.push(headers);
        for (const row of grouped) {
          const line: (string | number)[] = [row.label, Number(row.value.toFixed(2))];
          if (w.secondaryValueField) line.push(Number((row.secondaryValue ?? 0).toFixed(2)));
          aoa.push(line);
        }

        if (w.analytics.regressionType !== 'none' && grouped.length >= 2) {
          const reg = computeRegression(
            grouped.map((g, idx) => ({ x: idx + 1, y: g.value, label: g.label })),
            w.analytics.regressionType,
            w.analytics.forecastPeriods,
          );
          if (reg) {
            aoa.push([
              `Análise Estatística (${reg.label})`,
              reg.equation,
              `R² = ${(reg.r2 * 100).toFixed(2)}%`,
            ]);
          }
        }
        aoa.push([]);
      }
    }
  }

  return aoa;
}

export async function exportProjectToExcelFile(
  project: DashboardProject,
  options: ExcelExportOptions,
): Promise<void> {
  const wb = XLSX.utils.book_new();

  const shouldEncrypt =
    project.security.enabled &&
    Boolean(options.password) &&
    ((options.mode === 'with-bases' && project.security.applyToWithBases) ||
      (options.mode === 'dash-only' && project.security.applyToDashOnly));

  // Aba principal do Dashboard
  if (shouldEncrypt) {
    // Quando protegido por senha no modo Só o Dash, não expõe números em texto claro na aba resumo
    const lockAoa = [
      ['🔒 DASHBOARD PROTEGIDO POR SENHA — ExcelBI Studio'],
      [''],
      [`Projeto: ${project.name}`],
      [`Modo de Exportação: ${options.mode === 'dash-only' ? 'Somente Dashboard (Sem Bases Originais)' : 'Dashboard + Bases Integráveis'}`],
      [''],
      ['Para visualizar este Dashboard com segurança:'],
      ['1. Abra a aba "ExcelBI Studio" na faixa de opções do Excel (ou abra o arquivo .html interativo gerado).'],
      ['2. Insira a senha na tela de bloqueio para descriptografar os visuais (AES-256-GCM).'],
      project.security.hint ? [`Dica da senha: ${project.security.hint}`] : [''],
    ];
    const wsLock = XLSX.utils.aoa_to_sheet(lockAoa);
    wsLock['!cols'] = [{ wch: 76 }];
    XLSX.utils.book_append_sheet(wb, wsLock, 'Dashboard_Acesso');
  } else {
    const summaryAoA = buildSummaryAoA(project);
    const wsDash = XLSX.utils.aoa_to_sheet(summaryAoA);
    wsDash['!cols'] = [{ wch: 32 }, { wch: 22 }, { wch: 28 }, { wch: 18 }, { wch: 18 }];
    XLSX.utils.book_append_sheet(wb, wsDash, 'Dashboard');
  }

  // Se modo WITH-BASES, anexa as abas originais ao lado do Dashboard!
  if (options.mode === 'with-bases') {
    for (const sheet of project.sheets) {
      if (!sheet.integrated) continue;
      const wsBase = XLSX.utils.json_to_sheet(sheet.rows);
      const safeName = sheet.name.slice(0, 31);
      XLSX.utils.book_append_sheet(wb, wsBase, safeName);
      // Se senha ativa para versão com bases + ocultar bases, marca a aba como VeryHidden no .xlsx!
      if (project.security.enabled && project.security.hideBaseSheetsInExcel) {
        wb.Workbook = wb.Workbook || {};
        wb.Workbook.Sheets = wb.Workbook.Sheets || [];
        const idx = wb.SheetNames.indexOf(safeName);
        wb.Workbook.Sheets[idx] = { Hidden: 2 }; // 2 = xlSheetVeryHidden
      }
    }
  }

  // Metadados do Dashboard embutidos (criptografados ou abertos) em aba VeryHidden
  const payloadProject: DashboardProject =
    options.mode === 'dash-only'
      ? {
          ...project,
          // No modo Só o Dash, preserva somente as colunas efetivamente referenciadas nos visuais
          sheets: stripUnusedColumnsForDashOnly(project),
        }
      : project;

  let configPayload: {
    version: string;
    mode: 'with-bases' | 'dash-only';
    encrypted: boolean;
    envelope?: EncryptedEnvelope;
    project?: DashboardProject;
  };

  if (shouldEncrypt && options.password) {
    const envelope = await encryptJsonPayload(payloadProject, options.password);
    configPayload = {
      version: '1.0',
      mode: options.mode,
      encrypted: true,
      envelope,
    };
  } else {
    configPayload = {
      version: '1.0',
      mode: options.mode,
      encrypted: false,
      project: payloadProject,
    };
  }

  const rawJson = JSON.stringify(configPayload);
  const chunks: string[][] = [];
  for (let i = 0; i < rawJson.length; i += 28000) {
    chunks.push([rawJson.slice(i, i + 28000)]);
  }
  const wsMeta = XLSX.utils.aoa_to_sheet(chunks);
  XLSX.utils.book_append_sheet(wb, wsMeta, '_ExcelBI_State');
  wb.Workbook = wb.Workbook || {};
  wb.Workbook.Sheets = wb.Workbook.Sheets || [];
  const metaIdx = wb.SheetNames.indexOf('_ExcelBI_State');
  wb.Workbook.Sheets[metaIdx] = { Hidden: 2 }; // VeryHidden

  const suffix = options.mode === 'dash-only' ? '_So_Dashboard' : '_Com_Bases';
  const safeBaseName = (options.fileName || project.name || 'Dashboard').replace(/[^\wÀ-ÿ-]+/g, '_');
  XLSX.writeFile(wb, `${safeBaseName}${suffix}.xlsx`);
}

export function stripUnusedColumnsForDashOnly(project: DashboardProject): WorkbookSheet[] {
  const usedColsBySheet = new Map<string, Set<string>>();
  const ensureSet = (sheetName?: string) => {
    if (!sheetName) return null;
    if (!usedColsBySheet.has(sheetName)) usedColsBySheet.set(sheetName, new Set());
    return usedColsBySheet.get(sheetName)!;
  };

  for (const page of project.pages) {
    for (const w of page.widgets) {
      const set = ensureSet(w.sheetName);
      if (set) {
        [
          w.categoryField,
          w.valueField,
          w.secondaryValueField,
          w.seriesField,
          w.sortByField,
          w.matrixRowField,
          w.matrixSubRowField,
          ...(w.matrixRowFields ?? []),
          w.matrixColField,
          ...(w.matrixValues?.map((v) => v.field) ?? []),
          w.slicerField,
          w.kpiSparklineField,
          w.tableDataBarColumn,
          w.tableSortColumn,
          ...(w.tableColumns ?? []),
        ]
          .filter(Boolean)
          .forEach((f) => set.add(f!));
      }
      if (w.kpiTargetField) {
        ensureSet(w.kpiTargetSheet || w.sheetName)?.add(w.kpiTargetField);
      }
      if (w.analytics?.targetField) {
        ensureSet(w.analytics.targetSheet || w.sheetName)?.add(w.analytics.targetField);
      }
      // Also parse Sheet[Column] and 'Sheet Name'[Column] references inside Excel formulas and dynamic text widgets
      const formulas = [w.excelFormula, w.comparisonFormula, w.textContent].filter(
        Boolean,
      ) as string[];
      const normCol = (s: string) => s.replace(/\s+/g, ' ').trim().toLowerCase();
      for (const f of formulas) {
        const matches = f.matchAll(/'([^']+)'\[([^\]]+)\]|([A-Za-zÀ-ÿ0-9_]+)\[([^\]]+)\]/g);
        for (const m of matches) {
          const sName = m[1] || m[3];
          const cName = m[2] || m[4];
          const exactSheet = project.sheets.find(
            (s) => s.name.toLowerCase() === sName.toLowerCase(),
          );
          if (exactSheet) {
            const matchedCol = exactSheet.columns.find((c) => normCol(c.name) === normCol(cName));
            ensureSet(exactSheet.name)?.add(matchedCol ? matchedCol.name : cName);
          } else {
            // Nome de Tabela Estruturada do Excel -> localiza a aba que contém essa coluna
            for (const sh of project.sheets) {
              const matchedCol = sh.columns.find((c) => normCol(c.name) === normCol(cName));
              if (matchedCol) {
                ensureSet(sh.name)?.add(matchedCol.name);
              }
            }
          }
        }
      }
    }
  }

  return project.sheets
    .filter((s) => s.integrated && usedColsBySheet.has(s.name))
    .map((sheet) => {
      const keep = usedColsBySheet.get(sheet.name)!;
      const filteredCols = sheet.columns.filter((c) => keep.has(c.name));
      const filteredRows = sheet.rows.map((r) => {
        const obj: Record<string, unknown> = {};
        for (const col of filteredCols) obj[col.name] = r[col.name];
        return obj;
      });
      return {
        ...sheet,
        columns: filteredCols,
        rows: filteredRows,
      };
    });
}
