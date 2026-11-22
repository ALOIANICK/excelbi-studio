import { DashboardProject, WorkbookSheet } from '../types/dashboard';
import { inferSheetColumns } from '../engine/dataProcessor';
import { EncryptedEnvelope } from './cryptoService';

const STATE_SHEET_NAME = '_ExcelBI_State';
const CHUNK_SIZE = 28000;

declare global {
  interface Window {
    Office?: typeof Office;
    Excel?: typeof Excel;
  }
}

export function isExcelHost(): boolean {
  try {
    return Boolean(
      typeof window !== 'undefined' &&
        window.Office &&
        window.Office.context &&
        window.Office.context.host === window.Office.HostType.Excel &&
        window.Excel &&
        typeof window.Excel.run === 'function',
    );
  } catch {
    return false;
  }
}

export async function initOfficeReady(): Promise<boolean> {
  if (typeof window === 'undefined' || !window.Office) return false;
  return new Promise((resolve) => {
    const timer = setTimeout(() => resolve(false), 1800);
    try {
      window.Office!.onReady((info) => {
        clearTimeout(timer);
        resolve(info.host === window.Office!.HostType.Excel);
      });
    } catch {
      clearTimeout(timer);
      resolve(false);
    }
  });
}

export async function readAllExcelSheets(): Promise<WorkbookSheet[]> {
  if (!isExcelHost()) {
    throw new Error('Microsoft Excel não detectado. Use a importação de arquivo .xlsx ou os dados de exemplo.');
  }

  return window.Excel!.run(async (context) => {
    const worksheets = context.workbook.worksheets;
    worksheets.load('items/name,items/id,items/visibility');
    await context.sync();

    const visibleSheets = worksheets.items.filter(
      (ws) => ws.name !== STATE_SHEET_NAME && !ws.name.startsWith('_ExcelBI_'),
    );

    const ranges = visibleSheets.map((ws) => {
      const used = ws.getUsedRangeOrNullObject(true);
      used.load('values,rowCount,columnCount,isNullObject');
      return { ws, used };
    });

    await context.sync();

    const result: WorkbookSheet[] = [];
    for (const { ws, used } of ranges) {
      if (used.isNullObject || !used.values || used.values.length < 2) {
        result.push({
          id: ws.id || `sheet-${ws.name}`,
          name: ws.name,
          columns: [],
          rows: [],
          integrated: false,
          lastSyncedAt: new Date().toISOString(),
        });
        continue;
      }

      const rawHeader = used.values[0];
      const headers = rawHeader.map((h, idx) => {
        const s = String(h ?? '').trim();
        return s || `Coluna_${idx + 1}`;
      });

      const rows: Record<string, unknown>[] = [];
      for (let r = 1; r < used.values.length; r++) {
        const line = used.values[r];
        const hasAny = line.some((cell) => cell !== '' && cell !== null && cell !== undefined);
        if (!hasAny) continue;
        const obj: Record<string, unknown> = {};
        for (let c = 0; c < headers.length; c++) {
          obj[headers[c]] = line[c] ?? '';
        }
        rows.push(obj);
      }

      result.push({
        id: ws.id || `sheet-${ws.name}`,
        name: ws.name,
        columns: inferSheetColumns(rows),
        rows,
        integrated: rows.length > 0,
        lastSyncedAt: new Date().toISOString(),
      });
    }

    return result;
  });
}

export async function saveProjectToExcelWorkbook(
  project: DashboardProject,
  encryptedState?: EncryptedEnvelope,
): Promise<void> {
  if (!isExcelHost()) return;

  const serialized = JSON.stringify(
    encryptedState
      ? { encrypted: true, envelope: encryptedState, security: project.security }
      : { encrypted: false, project: { ...project, sheets: project.sheets.map((s) => ({ ...s, rows: [] })) } },
  );

  await window.Excel!.run(async (context) => {
    const sheets = context.workbook.worksheets;
    let stateSheet = sheets.getItemOrNullObject(STATE_SHEET_NAME);
    stateSheet.load('isNullObject');
    await context.sync();

    if (stateSheet.isNullObject) {
      stateSheet = sheets.add(STATE_SHEET_NAME);
    }

    stateSheet.visibility = window.Excel!.SheetVisibility.veryHidden;
    stateSheet.getUsedRangeOrNullObject().clear();

    const chunks: string[][] = [];
    for (let i = 0; i < serialized.length; i += CHUNK_SIZE) {
      chunks.push([serialized.slice(i, i + CHUNK_SIZE)]);
    }
    if (chunks.length > 0) {
      stateSheet.getRangeByIndexes(0, 0, chunks.length, 1).values = chunks;
    }

    // Se o usuário ativou ocultar abas da base com senha no Excel
    if (project.security.enabled && project.security.hideBaseSheetsInExcel) {
      sheets.load('items/name');
      await context.sync();
      for (const ws of sheets.items) {
        if (ws.name === STATE_SHEET_NAME || ws.name === 'Dashboard') continue;
        const isBase = project.sheets.some((s) => s.name === ws.name && s.integrated);
        if (isBase) {
          ws.visibility = window.Excel!.SheetVisibility.veryHidden;
        }
      }
    }

    await context.sync();
  });
}

export async function toggleBaseSheetsVisibilityInExcel(
  sheetNames: string[],
  hidden: boolean,
): Promise<void> {
  if (!isExcelHost()) return;

  await window.Excel!.run(async (context) => {
    const sheets = context.workbook.worksheets;
    sheets.load('items/name');
    await context.sync();

    for (const ws of sheets.items) {
      if (sheetNames.includes(ws.name)) {
        ws.visibility = hidden
          ? window.Excel!.SheetVisibility.veryHidden
          : window.Excel!.SheetVisibility.visible;
      }
    }
    await context.sync();
  });
}

export interface LoadedWorkbookState {
  found: boolean;
  encrypted?: boolean;
  envelope?: EncryptedEnvelope;
  security?: DashboardProject['security'];
  project?: DashboardProject;
}

export async function loadProjectFromExcelWorkbook(): Promise<LoadedWorkbookState> {
  if (!isExcelHost()) return { found: false };

  return window.Excel!.run(async (context) => {
    const sheets = context.workbook.worksheets;
    const stateSheet = sheets.getItemOrNullObject(STATE_SHEET_NAME);
    stateSheet.load('isNullObject');
    await context.sync();

    if (stateSheet.isNullObject) {
      return { found: false };
    }

    const used = stateSheet.getUsedRangeOrNullObject(true);
    used.load('values,isNullObject');
    await context.sync();

    if (used.isNullObject || !used.values || used.values.length === 0) {
      return { found: false };
    }

    const joined = used.values.map((row) => String(row[0] ?? '')).join('');
    if (!joined.trim()) return { found: false };

    try {
      const parsed = JSON.parse(joined) as {
        encrypted?: boolean;
        envelope?: EncryptedEnvelope;
        security?: DashboardProject['security'];
        project?: DashboardProject;
      };
      if (parsed.encrypted && parsed.envelope) {
        return {
          found: true,
          encrypted: true,
          envelope: parsed.envelope,
          security: parsed.security,
        };
      }
      if (parsed.project) {
        return {
          found: true,
          encrypted: false,
          project: parsed.project,
        };
      }
    } catch {
      return { found: false };
    }

    return { found: false };
  });
}

export function openFullscreenDialog(): void {
  if (!window.Office?.context?.ui?.displayDialogAsync) return;
  const url = new URL('index.html?view=studio&fullscreen=1', window.location.href).toString();
  window.Office.context.ui.displayDialogAsync(url, {
    height: 100,
    width: 100,
    displayInIframe: false,
  });
}
