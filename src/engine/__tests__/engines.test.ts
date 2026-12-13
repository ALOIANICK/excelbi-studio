import { describe, expect, it } from 'vitest';
import { evaluateExcelFormula } from '../formulaEngine';
import {
  computeMovingAverage,
  computeParetoCumulative,
  computeRegression,
  detectOutliers,
} from '../analyticsEngine';
import {
  aggregateValues,
  applyFiltersToSheets,
  buildHierarchicalMatrix,
  buildMatrixPivot,
  formatValue,
  groupAndAggregate,
  inferSheetColumns,
  toIsoDateString,
  toggleCrossFilter,
  toNumeric,
} from '../dataProcessor';
import {
  createPasswordVerifier,
  decryptJsonPayload,
  encryptJsonPayload,
  verifyPassword,
} from '../../services/cryptoService';
import { createInitialProject } from '../../data/sampleWorkbook';
import { stripUnusedColumnsForDashOnly } from '../../services/workbookIO';
import {
  applyLayoutTemplateToProject,
  buildLayoutTemplate,
  copyWidgetsToClipboard,
  parseLayoutTemplate,
  preparePastedWidgets,
} from '../../services/layoutClipboard';
import { generateStandaloneHtml } from '../../services/htmlExporter';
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

describe('Layout Clipboard (Copy & Paste between Workbooks)', () => {
  it('copies layout cleanly and remaps sheets/columns onto a different workbook while keeping destination data & security', () => {
    const sourceProj = createInitialProject();
    const tpl = buildLayoutTemplate(sourceProj);
    const parsed = parseLayoutTemplate(JSON.stringify(tpl));
    expect(parsed).not.toBeNull();
    expect(parsed!.pages.length).toBe(sourceProj.pages.length);

    // Destination workbook has different sheet name ("BaseVendas"), slightly different column casing, and its own password
    const destRows = [
      { data: '2026-01-15', mes: '2026-01', regiao: 'Sul', categoria: 'Cloud BI', receita: 9999, lucro: 3333, pedidos: 10 },
    ];
    const destProject = {
      ...createInitialProject(),
      id: 'dest-id',
      name: 'Outro Arquivo.xlsx',
      pages: [
        {
          id: 'empty-page',
          name: 'Início',
          icon: 'LayoutDashboard',
          widgets: [],
        },
      ],
      activePageId: 'empty-page',
      sheets: [
        {
          id: 'dest-s1',
          name: 'BaseVendas',
          columns: inferSheetColumns(destRows),
          rows: destRows,
          integrated: true,
        },
      ],
      security: {
        enabled: true,
        applyToWithBases: true,
        applyToDashOnly: true,
        lockTitle: 'Senha do Destino',
        lockSubtitle: 'Mantida!',
        hideBaseSheetsInExcel: true,
        passwordSalt: 'abc',
        passwordVerifier: 'xyz',
      },
    };

    const pasted = applyLayoutTemplateToProject(destProject, parsed!);
    const totalWidgets = pasted.pages.reduce((acc, p) => acc + p.widgets.length, 0);
    expect(totalWidgets).toBeGreaterThan(5);
    // Destination sheets & security are preserved intact
    expect(pasted.sheets).toHaveLength(1);
    expect(pasted.sheets[0].name).toBe('BaseVendas');
    expect(pasted.sheets[0].rows[0].receita).toBe(9999);
    expect(pasted.security.enabled).toBe(true);
    expect(pasted.security.lockTitle).toBe('Senha do Destino');
    // Widgets were remapped to destination sheet and case-matched column names
    const kpi = pasted.pages[0].widgets.find((w) => w.type === 'kpi');
    expect(kpi?.sheetName).toBe('BaseVendas');
    expect(kpi?.excelFormula).toContain('BaseVendas[');
  });

  it('copies & pastes individual visuals or full page layouts via Ctrl+C / Ctrl+V preserving coordinates across pages', () => {
    const proj = createInitialProject();
    const page1 = proj.pages[0];
    const origWidget = page1.widgets[0];

    const clip = copyWidgetsToClipboard([origWidget], page1.id, 'widget');

    // Paste on a DIFFERENT page -> exact same x, y, w, h, brand-new unique id
    const pastedOther = preparePastedWidgets(clip, 'page-2', [], proj.sheets, 0);
    expect(pastedOther).toHaveLength(1);
    expect(pastedOther[0].id).not.toBe(origWidget.id);
    expect(pastedOther[0].x).toBe(origWidget.x);
    expect(pastedOther[0].y).toBe(origWidget.y);

    // Paste on the SAME page -> offset by +24px so it doesn't stack invisibly
    const pastedSame = preparePastedWidgets(clip, page1.id, page1.widgets, proj.sheets, 1);
    expect(pastedSame[0].x).toBe(origWidget.x + 24);
    expect(pastedSame[0].y).toBe(origWidget.y + 24);

    // Full-page Ctrl+C / Ctrl+V copies all widgets cleanly
    const pageClip = copyWidgetsToClipboard(page1.widgets, page1.id, 'page');
    const pastedPage = preparePastedWidgets(pageClip, 'page-empty', [], proj.sheets, 0);
    expect(pastedPage).toHaveLength(page1.widgets.length);
    expect(new Set(pastedPage.map((w) => w.id)).size).toBe(page1.widgets.length);
  });
});

describe('Standalone HTML Exporter Parity & Syntax Validation', () => {
  const extractRuntimeScript = (html: string): string => {
    const scripts = [...html.matchAll(/<script>([\s\S]*?)<\/script>/g)];
    expect(scripts.length).toBeGreaterThan(0);
    return scripts[scripts.length - 1][1];
  };

  it('generates syntactically valid JS for unencrypted Dash-Only standalone HTML', async () => {
    const proj = createInitialProject();
    const html = await generateStandaloneHtml(proj, { includeRawSheets: false });
    expect(html.toLowerCase()).toContain('<!doctype html>');
    expect(html).toContain('"encrypted":false');
    const scriptBody = extractRuntimeScript(html);
    // Compile the embedded JS to catch any template-escaping or syntax error!
    expect(() => new Function(scriptBody)).not.toThrow();
  });

  it('generates syntactically valid JS and encrypts payload when password is enabled', async () => {
    const proj = createInitialProject();
    proj.security.enabled = true;
    proj.security.applyToDashOnly = true;
    proj.security.applyToWithBases = true;
    const html = await generateStandaloneHtml(proj, {
      includeRawSheets: true,
      password: 'TesteHTML2026!',
    });
    expect(html).toContain('"encrypted":true');
    expect(html).not.toContain('Cloud BI');
    const scriptBody = extractRuntimeScript(html);
    expect(() => new Function(scriptBody)).not.toThrow();
  });
});

describe('Percent Formatting, MAX/MIN Formulas, Hierarchical Matrix, Search & Axis Sorting', () => {
  it('parses and formats percentages > 200% accurately (935% stays 935%, never 9,35%)', () => {
    expect(toNumeric('935%')).toBeCloseTo(9.35, 6);
    expect(toNumeric('935,5%')).toBeCloseTo(9.355, 6);
    expect(formatValue(9.35, 'percent')).toBe('935%');
    expect(formatValue(9.355, 'percent')).toBe('935,5%');
    expect(formatValue(0.45, 'percent')).toBe('45%');

    const maxPct = aggregateValues(['120%', '935%', '45,5%'], 'max');
    expect(maxPct).toBeCloseTo(9.35, 6);
    expect(formatValue(maxPct, 'percent')).toBe('935%');
  });

  it('evaluates MÁXIMO, MÍNIMO, MÁXIMOSES, MÍNIMOSES, MAIOR, MENOR on % strings and sheet names with spaces', () => {
    const pctRows = [
      { Regiao: 'Sudeste', Crescimento: '935%', Margem: 0.42 },
      { Regiao: 'Sul', Crescimento: '125,5%', Margem: 0.35 },
      { Regiao: 'Sudeste', Crescimento: '45%', Margem: 0.51 },
    ];
    const spaceSheets: WorkbookSheet[] = [
      {
        id: 'sp1',
        name: 'Base Vendas',
        columns: inferSheetColumns(pctRows),
        rows: pctRows,
        integrated: true,
      },
    ];

    expect(evaluateExcelFormula("=MÁXIMO('Base Vendas'[Crescimento])", spaceSheets).value).toBeCloseTo(9.35, 5);
    expect(evaluateExcelFormula('=MÁXIMO(Base Vendas[Crescimento])', spaceSheets).value).toBeCloseTo(9.35, 5);
    expect(evaluateExcelFormula('=MÍNIMO(Base Vendas[Crescimento])', spaceSheets).value).toBeCloseTo(0.45, 5);
    expect(evaluateExcelFormula('=MÁX(Base Vendas[Margem])', spaceSheets).value).toBeCloseTo(0.51, 5);
    expect(evaluateExcelFormula('=MÍN(Base Vendas[Margem])', spaceSheets).value).toBeCloseTo(0.35, 5);
    expect(
      evaluateExcelFormula('=MÁXIMOSES(Base Vendas[Crescimento]; Base Vendas[Regiao]; "Sul")', spaceSheets).value,
    ).toBeCloseTo(1.255, 5);
    expect(evaluateExcelFormula('=MAIOR(Base Vendas[Crescimento]; 2)', spaceSheets).value).toBeCloseTo(1.255, 5);
  });

  it('evaluates Excel SUBTOTAL(9; ...) with Excel Table names and multiline column headers', () => {
    const bonusRows = [
      { 'Proposed Salary\nMar/2027': 11000, 'Salary for Salary Review': 10000 },
      { 'Proposed Salary\nMar/2027': 22000, 'Salary for Salary Review': 20000 },
    ];
    const bonusSheets: WorkbookSheet[] = [
      {
        id: 'b1',
        name: 'Bonus_2027',
        columns: inferSheetColumns(bonusRows),
        rows: bonusRows,
        integrated: true,
      },
    ];
    const formula =
      '=(SUBTOTAL(9;Tabela_Bonus_Principal_1[Proposed Salary\nMar/2027])/SUBTOTAL(9;Tabela_Bonus_Principal_1[Salary for Salary Review]))-1';
    const res = evaluateExcelFormula(formula, bonusSheets, 'Bonus_2027');
    expect(res.error).toBeUndefined();
    expect(res.value).toBeCloseTo(0.1, 6); // 33000/30000 - 1 = 10%
    expect(formatValue(res.value, 'percent')).toBe('10%');

    // Also works when pasted with space instead of newline
    const formulaSpace =
      '=(SUBTOTAL(9;Tabela_Bonus_Principal_1[Proposed Salary Mar/2027])/SUBTOTAL(9;Tabela_Bonus_Principal_1[Salary for Salary Review]))-1';
    expect(evaluateExcelFormula(formulaSpace, bonusSheets, 'Bonus_2027').value).toBeCloseTo(0.1, 6);
  });

  it('builds 3-level hierarchical matrix with multiple per-field aggregations', () => {
    const hierRows = [
      { Pais: 'Brasil', Estado: 'SP', Categoria: 'Cloud', Receita: 1000, Taxa: 9.35 },
      { Pais: 'Brasil', Estado: 'SP', Categoria: 'ERP', Receita: 500, Taxa: 1.2 },
      { Pais: 'Brasil', Estado: 'RJ', Categoria: 'Cloud', Receita: 800, Taxa: 2.5 },
      { Pais: 'Chile', Estado: 'RM', Categoria: 'Cloud', Receita: 600, Taxa: 0.8 },
    ];
    const m = buildHierarchicalMatrix(
      hierRows,
      ['Pais', 'Estado', 'Categoria'],
      undefined,
      [
        { field: 'Receita', aggregation: 'sum', numberFormat: 'currency-brl' },
        { field: 'Taxa', aggregation: 'max', numberFormat: 'percent' },
        { field: 'Categoria', aggregation: 'count', numberFormat: 'integer' },
      ],
      'value-desc',
    );
    expect(m.nodes).toHaveLength(2);
    expect(m.nodes[0].label).toBe('Brasil');
    expect(m.nodes[0].rowTotals[0]).toBe(2300); // sum Receita
    expect(m.nodes[0].rowTotals[1]).toBeCloseTo(9.35, 5); // max Taxa (935%)
    expect(m.nodes[0].rowTotals[2]).toBe(3); // count
    expect(m.nodes[0].children).toHaveLength(2); // SP, RJ
    expect(m.nodes[0].children[0].label).toBe('SP');
    expect(m.nodes[0].children[0].children).toHaveLength(2); // Cloud, ERP
  });

  it('filters sheets with accent-insensitive searchQuery across searchFields', () => {
    const cityRows = [
      { Cidade: 'São Paulo', Pais: 'Brasil', Valor: 100 },
      { Cidade: 'Curitiba', Pais: 'Brasil', Valor: 200 },
      { Cidade: 'Santiago', Pais: 'Chile', Valor: 300 },
    ];
    const citySheets: WorkbookSheet[] = [
      { id: 'c1', name: 'Geo', columns: inferSheetColumns(cityRows), rows: cityRows, integrated: true },
    ];
    const filtered = applyFiltersToSheets(
      citySheets,
      [{ widgetId: 'w-search', sheetName: 'Geo', field: 'Cidade', searchQuery: 'sao', global: true }],
      null,
    );
    expect(filtered[0].rows).toHaveLength(1);
    expect(filtered[0].rows[0].Cidade).toBe('São Paulo');
  });

  it('sorts X-axis by another column (sortByField) and supports reverseOrder', () => {
    const monthRows = [
      { MesNome: 'Março', Ordem: 3, Receita: 300 },
      { MesNome: 'Janeiro', Ordem: 1, Receita: 500 },
      { MesNome: 'Fevereiro', Ordem: 2, Receita: 100 },
    ];
    const sorted = groupAndAggregate(
      monthRows,
      'MesNome',
      'Receita',
      'sum',
      undefined,
      'avg',
      'none',
      undefined,
      'Ordem',
      false,
    );
    expect(sorted.map((r) => r.label)).toEqual(['Janeiro', 'Fevereiro', 'Março']);

    const reversed = groupAndAggregate(
      monthRows,
      'MesNome',
      'Receita',
      'sum',
      undefined,
      'avg',
      'none',
      undefined,
      'Ordem',
      true,
    );
    expect(reversed.map((r) => r.label)).toEqual(['Março', 'Fevereiro', 'Janeiro']);
  });

  it('supports Shift+Click multi-select cross-filtering within one visual (OR) and across visuals (AND)', () => {
    // 1. Click Sudeste on chart w1
    let cfs = toggleCrossFilter(
      [],
      { sourceWidgetId: 'w1', sheetName: 'Vendas', field: 'Regiao', value: 'Sudeste' },
      false,
    );
    expect(cfs).toHaveLength(1);
    expect(cfs[0].values).toEqual(['Sudeste']);

    // 2. Shift+Click Sul on same chart w1 -> Regiao IN ['Sudeste', 'Sul']
    cfs = toggleCrossFilter(
      cfs,
      { sourceWidgetId: 'w1', sheetName: 'Vendas', field: 'Regiao', value: 'Sul' },
      true,
    );
    expect(cfs).toHaveLength(1);
    expect(cfs[0].values).toEqual(['Sudeste', 'Sul']);

    // 3. Shift+Click Cloud on another chart w2 -> Regiao IN ['Sudeste','Sul'] AND Categoria IN ['Cloud']
    cfs = toggleCrossFilter(
      cfs,
      { sourceWidgetId: 'w2', sheetName: 'Vendas', field: 'Categoria', value: 'Cloud' },
      true,
    );
    expect(cfs).toHaveLength(2);

    const filteredForKpi = applyFiltersToSheets(mockSheets, [], cfs, 'kpi-1');
    // Sudeste+Cloud (1000) + Sul+Cloud (1500) = 2 rows
    expect(filteredForKpi[0].rows).toHaveLength(2);
    expect(
      filteredForKpi[0].rows.reduce((s, r) => s + Number(r.Receita), 0),
    ).toBe(2500);

    // 4. For chart w1 (excludeWidgetId='w1'), w1's own Regiao filter is skipped, but w2's Categoria='Cloud' applies!
    const filteredForW1 = applyFiltersToSheets(mockSheets, [], cfs, 'w1');
    expect(filteredForW1[0].rows).toHaveLength(3); // Sudeste, Sul, Nordeste (all Cloud)

    // 5. Shift+Click Sudeste again toggles it off, leaving Sul + Cloud
    cfs = toggleCrossFilter(
      cfs,
      { sourceWidgetId: 'w1', sheetName: 'Vendas', field: 'Regiao', value: 'Sudeste' },
      true,
    );
    expect(cfs[0].values).toEqual(['Sul']);
    const afterDeselect = applyFiltersToSheets(mockSheets, [], cfs, 'kpi-1');
    expect(afterDeselect[0].rows).toHaveLength(1);
    expect(afterDeselect[0].rows[0].Receita).toBe(1500);
  });
});
