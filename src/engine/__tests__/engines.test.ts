import { describe, expect, it } from 'vitest';
import { evaluateExcelFormula } from '../formulaEngine';
import {
  computeMovingAverage,
  computeParetoCumulative,
  computeRegression,
  detectOutliers,
} from '../analyticsEngine';
import { applyFiltersToSheets, buildMatrixPivot, inferSheetColumns, toIsoDateString } from '../dataProcessor';
import {
  createPasswordVerifier,
  decryptJsonPayload,
  encryptJsonPayload,
  verifyPassword,
} from '../../services/cryptoService';
import { createInitialProject } from '../../data/sampleWorkbook';
import { stripUnusedColumnsForDashOnly } from '../../services/workbookIO';
import { buildPivotPatch } from '../widgetConverter';
import { DEFAULT_ANALYTICS, DEFAULT_WIDGET_STYLE, DashboardWidget, WorkbookSheet } from '../../types/dashboard';

const mockRows = [
  { Regiao: 'Sudeste', Categoria: 'Cloud', Receita: 1000, Lucro: 400, Mkt: 100 },
  { Regiao: 'Sudeste', Categoria: 'ERP', Receita: 2000, Lucro: 900, Mkt: 200 },
  { Regiao: 'Sul', Categoria: 'Cloud', Receita: 1500, Lucro: 600, Mkt: 150 },
  { Regiao: 'Nordeste', Categoria: 'Cloud', Receita: 500, Lucro: 100, Mkt: 50 },
];

const mockSheets: WorkbookSheet[] = [
  {
    id: 's1',
    name: 'Vendas',
    columns: inferSheetColumns(mockRows),
    rows: mockRows,
    integrated: true,
  },
];

describe('Excel Formula Engine (PT-BR & EN)', () => {
  it('evaluates SOMA, SUM, MEDIA, CONT.DISTINTOS', () => {
    expect(evaluateExcelFormula('=SOMA(Vendas[Receita])', mockSheets).value).toBe(5000);
    expect(evaluateExcelFormula('=SUM(Vendas[Lucro])', mockSheets).value).toBe(2000);
    expect(evaluateExcelFormula('=MÉDIA(Vendas[Receita])', mockSheets).value).toBe(1250);
    expect(evaluateExcelFormula('=CONT.DISTINTOS(Vendas[Regiao])', mockSheets).value).toBe(3);
  });

  it('evaluates SOMASES / SUMIFS and SE / IF', () => {
    expect(
      evaluateExcelFormula(
        '=SOMASES(Vendas[Receita]; Vendas[Regiao]; "Sudeste"; Vendas[Categoria]; "Cloud")',
        mockSheets,
      ).value,
    ).toBe(1000);
    expect(
      evaluateExcelFormula('=SE(SOMA(Vendas[Receita]) > 4000; "Meta Batida"; "Abaixo")', mockSheets)
        .value,
    ).toBe('Meta Batida');
  });

  it('evaluates division, ratios, SEERRO, and RQUAD', () => {
    expect(
      evaluateExcelFormula('=SOMA(Vendas[Lucro]) / SOMA(Vendas[Receita])', mockSheets).value,
    ).toBeCloseTo(0.4, 5);
    expect(evaluateExcelFormula('=SEERRO(10/0; 0)', mockSheets).value).toBe(0);
    expect(
      evaluateExcelFormula('=RQUAD(Vendas[Receita]; Vendas[Mkt])', mockSheets).value,
    ).toBeCloseTo(1, 5);
  });

  it('evaluates Excel cell range notation (A2:C4)', () => {
    // Column C is Receita (index 2)
    expect(evaluateExcelFormula('=SOMA(Vendas!C2:C4)', mockSheets).value).toBe(4500);
  });
});

describe('Statistical & Regression Analytics Engine', () => {
  it('fits exact linear regression with forecast', () => {
    const pts = [
      { x: 1, y: 12 },
      { x: 2, y: 22 },
      { x: 3, y: 32 },
      { x: 4, y: 42 },
    ];
    const reg = computeRegression(pts, 'linear', 2);
    expect(reg).not.toBeNull();
    expect(reg!.r2).toBeCloseTo(1, 5);
    expect(reg!.predict(5)).toBeCloseTo(52, 4);
    expect(reg!.forecastPoints).toHaveLength(2);
    expect(reg!.forecastPoints[0].y).toBeCloseTo(52, 4);
  });

  it('fits polynomial degree 2 and auto best-fit accurately', () => {
    const pts = [1, 2, 3, 4, 5, 6].map((x) => ({ x, y: 3 * x * x + 2 * x + 5 }));
    const poly = computeRegression(pts, 'polynomial2');
    expect(poly).not.toBeNull();
    expect(poly!.r2).toBeCloseTo(1, 5);
    expect(poly!.predict(7)).toBeCloseTo(3 * 49 + 14 + 5, 3);

    const auto = computeRegression(pts, 'auto');
    expect(auto).not.toBeNull();
    expect(auto!.r2).toBeGreaterThan(0.999);
  });

  it('fits exponential, logarithmic, and power regressions', () => {
    const expPts = [1, 2, 3, 4, 5].map((x) => ({ x, y: 10 * Math.exp(0.5 * x) }));
    const expReg = computeRegression(expPts, 'exponential');
    expect(expReg!.r2).toBeCloseTo(1, 4);

    const logPts = [1, 2, 3, 4, 5].map((x) => ({ x, y: 15 * Math.log(x) + 8 }));
    const logReg = computeRegression(logPts, 'logarithmic');
    expect(logReg!.r2).toBeCloseTo(1, 4);

    const powPts = [1, 2, 3, 4, 5].map((x) => ({ x, y: 4 * x ** 1.5 }));
    const powReg = computeRegression(powPts, 'power');
    expect(powReg!.r2).toBeCloseTo(1, 4);
  });

  it('computes moving average, outliers, and pareto cumulative', () => {
    expect(computeMovingAverage([10, 20, 30, 40], 2)).toEqual([null, 15, 25, 35]);
    const outliers = detectOutliers([10, 11, 10, 12, 11, 10, 99]);
    expect(outliers[outliers.length - 1]).toBe(true);
    expect(computeParetoCumulative([50, 30, 20])).toEqual([50, 80, 100]);
  });
});

describe('Matrix Pivot & Dash-Only Stripper', () => {
  it('builds pivot matrix totals accurately', () => {
    const pivot = buildMatrixPivot(mockRows, 'Regiao', 'Categoria', 'Receita', 'sum');
    expect(pivot.grandTotal).toBe(5000);
    expect(pivot.rowTotals['Sudeste']).toBe(3000);
    expect(pivot.colTotals['Cloud']).toBe(3000);
  });

  it('strips unintegrated sheets in Dash-Only mode', () => {
    const proj = createInitialProject();
    const stripped = stripUnusedColumnsForDashOnly(proj);
    // Produtos is not integrated in initial project
    expect(stripped.some((s) => s.name === 'Produtos')).toBe(false);
    expect(stripped.some((s) => s.name === 'Vendas')).toBe(true);
  });

  it('filters sheets accurately by dateRange (ISO & DD/MM/YYYY)', () => {
    expect(toIsoDateString('15/03/2026')).toBe('2026-03-15');
    const datedRows = [
      { Data: '2026-01-10', Valor: 100 },
      { Data: '2026-04-20', Valor: 200 },
      { Data: '2026-08-15', Valor: 300 },
    ];
    const datedSheets: WorkbookSheet[] = [
      { id: 'd1', name: 'Vendas', columns: inferSheetColumns(datedRows), rows: datedRows, integrated: true },
    ];
    const filtered = applyFiltersToSheets(
      datedSheets,
      [{ widgetId: 'f1', sheetName: 'Vendas', field: 'Data', dateRange: ['2026-02-01', '2026-06-30'], global: true }],
      null,
    );
    expect(filtered[0].rows).toHaveLength(1);
    expect(filtered[0].rows[0].Valor).toBe(200);
  });

  it('pivots widgets between Pie, Matrix, Table, and KPI preserving fields', () => {
    const pieWidget: DashboardWidget = {
      id: 'w-test',
      type: 'pie',
      title: 'Receita por Região',
      x: 0,
      y: 0,
      w: 400,
      h: 320,
      zIndex: 1,
      sheetName: 'Vendas',
      categoryField: 'Regiao',
      valueField: 'Receita',
      aggregation: 'sum',
      numberFormat: 'currency-brl',
      analytics: { ...DEFAULT_ANALYTICS },
      style: { ...DEFAULT_WIDGET_STYLE },
    };

    const toMatrix = { ...pieWidget, ...buildPivotPatch(pieWidget, 'matrix', mockSheets) };
    expect(toMatrix.type).toBe('matrix');
    expect(toMatrix.matrixRowField).toBe('Regiao');
    expect(toMatrix.valueField).toBe('Receita');

    const toTable = { ...toMatrix, ...buildPivotPatch(toMatrix, 'table', mockSheets) };
    expect(toTable.type).toBe('table');
    expect(toTable.tableColumns?.[0]).toBe('Regiao');
    expect(toTable.tableDataBarColumn).toBe('Receita');
  });
});

describe('AES-256-GCM Crypto & Password Verification', () => {
  it('verifies passwords and encrypts/decrypts JSON payloads securely', async () => {
    const { salt, verifier } = await createPasswordVerifier('Diretoria2026!');
    expect(await verifyPassword('Diretoria2026!', salt, verifier)).toBe(true);
    expect(await verifyPassword('SenhaErrada', salt, verifier)).toBe(false);

    const secretPayload = { receita: 3450000, confidencial: true };
    const env = await encryptJsonPayload(secretPayload, 'Diretoria2026!');
    expect(env.alg).toBe('AES-256-GCM');
    expect(env.ciphertext).not.toContain('3450000');

    const decrypted = await decryptJsonPayload<typeof secretPayload>(env, 'Diretoria2026!');
    expect(decrypted).toEqual(secretPayload);

    await expect(decryptJsonPayload(env, 'SenhaErrada')).rejects.toThrow();
  });
});
