import { DashboardProject, SecurityConfig, WorkbookSheet } from '../types/dashboard';
import { inferSheetColumns } from '../engine/dataProcessor';
import { EncryptedEnvelope } from './cryptoService';

const STATE_SHEET_NAME = '_ExcelBI_State';
const WORKBOOK_SETTING_KEY = 'ExcelBI_State_v1';
const CHUNK_SIZE = 28000;

declare global {
  interface Window {
    Office?: typeof Office;
    Excel?: typeof Excel;
  }
}

export interface LoadedWorkbookState {
  found: boolean;
  encrypted?: boolean;
  envelope?: EncryptedEnvelope;
  security?: SecurityConfig;
  project?: DashboardProject;
  fileKey?: string;
}

export type DialogBridgeMessage =
  | { type: 'DIALOG_READY' }
  | { type: 'REQUEST_SYNC' }
  | {
      type: 'SAVE_WORKBOOK';
      project: DashboardProject;
      encrypted?: EncryptedEnvelope;
      applyHiddenSheets?: boolean;
      fileKey?: string;
    }
  | { type: 'TOGGLE_SHEETS'; sheetNames: string[]; hidden: boolean };

export type ParentToDialogMessage =
  | {
      type: 'EXCEL_SYNC_DATA';
      sheets: WorkbookSheet[];
      savedState: LoadedWorkbookState;
      fileKey: string;
    }
  | { type: 'EXCEL_SHEETS_ONLY'; sheets: WorkbookSheet[] }
  | { type: 'EXCEL_ERROR'; message: string }
  | { type: 'SAVE_RESULT'; ok: boolean; message?: string };

let internalStateWriteUntil = 0;

function markInternalStateWrite(): void {
  internalStateWriteUntil = Date.now() + 900;
}

const FILE_CACHE_PREFIX = 'excelbi-workbook-state-v2::';

/**
 * Gera uma chave única POR ARQUIVO Excel (nunca mistura um arquivo com outro!).
 * Usa o caminho/URL do documento no Excel; se o arquivo ainda não foi salvo em disco,
 * usa assinatura das abas + colunas daquela pasta de trabalho.
 */
export function computeWorkbookFileKey(sheets: WorkbookSheet[]): string {
  try {
    const docUrl = window.Office?.context?.document?.url;
    if (docUrl && docUrl.trim()) {
      return `url:${docUrl.trim().toLowerCase()}`;
    }
  } catch {
    // ignore
  }
  const sheetSig = sheets
    .map((s) => `${s.name}:${s.columns.map((c) => c.name).join(',')}`)
    .sort()
    .join('|');
  return sheetSig ? `unsaved:${sheetSig}` : 'unsaved:empty';
}

export function saveLocalWorkbookCache(fileKey: string, serialized: string): void {
  if (!fileKey || fileKey === 'unsaved:empty') return;
  try {
    localStorage.setItem(FILE_CACHE_PREFIX + fileKey, serialized);
  } catch {
    // ignore quota errors
  }
}

export function loadLocalWorkbookCache(fileKey: string): string | null {
  if (!fileKey || fileKey === 'unsaved:empty') return null;
  try {
    return localStorage.getItem(FILE_CACHE_PREFIX + fileKey);
  } catch {
    return null;
  }
}

export function clearLocalWorkbookCache(fileKey: string): void {
  if (!fileKey) return;
  try {
    localStorage.removeItem(FILE_CACHE_PREFIX + fileKey);
  } catch {
    // ignore
  }
}

function saveToOfficeDocumentSettings(serialized: string): Promise<boolean> {
  return new Promise((resolve) => {
    try {
      const settings = window.Office?.context?.document?.settings;
      if (!settings) {
        resolve(false);
        return;
      }
      settings.set(WORKBOOK_SETTING_KEY, serialized);
      settings.saveAsync((res) => {
        resolve(res.status === window.Office!.AsyncResultStatus.Succeeded);
      });
    } catch {
      resolve(false);
    }
  });
}

function loadFromOfficeDocumentSettings(): string | null {
  try {
    const settings = window.Office?.context?.document?.settings;
    if (!settings) return null;
    const val = settings.get(WORKBOOK_SETTING_KEY);
    return typeof val === 'string' && val.trim() ? val : null;
  } catch {
    return null;
  }
}

export function isDialogBridgeMode(): boolean {
  if (typeof window === 'undefined') return false;
  const params = new URLSearchParams(window.location.search);
  return params.get('bridge') === 'dialog';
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

export function isLikelyOfficeEnvironment(): boolean {
  if (typeof window === 'undefined') return false;
  if (isDialogBridgeMode()) return true;
  const params = new URLSearchParams(window.location.search);
  if (params.get('view') || params.get('fullscreen') || params.get('_host_Info')) return true;
  try {
    if (window.Office?.context?.host === window.Office?.HostType?.Excel) return true;
  } catch {
    // ignore
  }
  return false;
}

export async function initOfficeReady(): Promise<{
  isExcelDirect: boolean;
  isDialogBridge: boolean;
}> {
  if (typeof window === 'undefined') {
    return { isExcelDirect: false, isDialogBridge: false };
  }

  const dialogMode = isDialogBridgeMode();

  // Aguarda office.js carregar (script defer pode levar alguns ms em rede corporativa)
  const waitStart = Date.now();
  while (!window.Office && Date.now() - waitStart < 4500) {
    await new Promise((r) => setTimeout(r, 80));
  }

  if (!window.Office) {
    return { isExcelDirect: false, isDialogBridge: dialogMode };
  }

  return new Promise((resolve) => {
    const timer = setTimeout(
      () => resolve({ isExcelDirect: isExcelHost(), isDialogBridge: dialogMode }),
      5000,
    );
    try {
      window.Office!.onReady((info) => {
        clearTimeout(timer);
        const direct =
          info.host === window.Office!.HostType.Excel &&
          Boolean(window.Excel && typeof window.Excel.run === 'function');
        resolve({ isExcelDirect: direct, isDialogBridge: dialogMode });
      });
    } catch {
      clearTimeout(timer);
      resolve({ isExcelDirect: isExcelHost(), isDialogBridge: dialogMode });
    }
  });
}

export async function readAllExcelSheets(): Promise<WorkbookSheet[]> {
  if (!isExcelHost()) {
    throw new Error(
      'Microsoft Excel não detectado neste contexto. Use a importação de arquivo .xlsx ou abra pelo menu do Excel.',
    );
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
  options?: { applyHiddenSheets?: boolean; fileKey?: string },
): Promise<void> {
  const applyHiddenSheets = options?.applyHiddenSheets ?? false;
  const lightProject: DashboardProject = {
    ...project,
    sheets: project.sheets.map((s) => ({ ...s, rows: [] })),
  };

  const serialized = JSON.stringify(
    encryptedState
      ? { encrypted: true, envelope: encryptedState, security: project.security }
      : {
          encrypted: false,
          project: lightProject,
        },
  );

  // Camada 0 (Instantânea & síncrona, isolada por arquivo): garante 0ms de perda ao fechar a janela!
  const effectiveKey = options?.fileKey || computeWorkbookFileKey(project.sheets);
  saveLocalWorkbookCache(effectiveKey, serialized);

  if (!isExcelHost()) {
    if (isDialogBridgeMode()) {
      sendMessageToExcelParent({
        type: 'SAVE_WORKBOOK',
        project: lightProject,
        encrypted: encryptedState,
        applyHiddenSheets,
        fileKey: effectiveKey,
      });
      return;
    }
    return;
  }

  markInternalStateWrite();

  let savedInExcel = false;
  let lastErr: unknown = null;

  // Camada 1 (Mais compatível em TODOS os Excel): Office.context.document.settings (grava direto no .xlsx!)
  try {
    const ok = await saveToOfficeDocumentSettings(serialized);
    if (ok) savedInExcel = true;
  } catch (err) {
    lastErr = err;
  }

  // Camada 2 (Excel.run isolado): context.workbook.settings (grava direto no .xlsx!)
  if (!savedInExcel) {
    try {
      await window.Excel!.run(async (context) => {
        if (context.workbook.settings) {
          context.workbook.settings.add(WORKBOOK_SETTING_KEY, serialized);
          await context.sync();
          savedInExcel = true;
        }
      });
    } catch (err) {
      lastErr = err;
    }
  }

  // Camada 3 (Excel.run isolado): aba VeryHidden _ExcelBI_State (fallback para payloads enormes)
  if (!savedInExcel) {
    try {
      await window.Excel!.run(async (context) => {
        const sheets = context.workbook.worksheets;
        let stateSheet = sheets.getItemOrNullObject(STATE_SHEET_NAME);
        stateSheet.load('isNullObject');
        await context.sync();

        if (stateSheet.isNullObject) {
          stateSheet = sheets.add(STATE_SHEET_NAME);
          await context.sync();
        }

        try {
          stateSheet.visibility = window.Excel!.SheetVisibility.veryHidden;
        } catch {
          stateSheet.visibility = window.Excel!.SheetVisibility.hidden;
        }

        const used = stateSheet.getUsedRangeOrNullObject(true);
        used.load('isNullObject');
        await context.sync();
        if (!used.isNullObject) {
          used.clear();
        }

        const chunks: string[][] = [];
        for (let i = 0; i < serialized.length; i += CHUNK_SIZE) {
          chunks.push([serialized.slice(i, i + CHUNK_SIZE)]);
        }
        if (chunks.length > 0) {
          stateSheet.getRangeByIndexes(0, 0, chunks.length, 1).values = chunks;
        }
        await context.sync();
        savedInExcel = true;
      });
    } catch (err) {
      lastErr = err;
    }
  }

  // Ocultar abas de base somente quando solicitado explicitamente (nunca no auto-save)
  if (applyHiddenSheets && project.security.enabled && project.security.hideBaseSheetsInExcel) {
    try {
      await window.Excel!.run(async (context) => {
        const sheets = context.workbook.worksheets;
        sheets.load('items/name');
        await context.sync();
        for (const ws of sheets.items) {
          if (ws.name === STATE_SHEET_NAME || ws.name === 'Dashboard') continue;
          const isBase = project.sheets.some((s) => s.name === ws.name && s.integrated);
          if (isBase) {
            ws.visibility = window.Excel!.SheetVisibility.veryHidden;
          }
        }
        await context.sync();
      });
    } catch {
      // ignore if workbook only has 1 visible sheet
    }
  }

  markInternalStateWrite();

  if (!savedInExcel && lastErr) {
    // Ainda ficou salvo no cache local daquele arquivo específico, mas avisa o erro de gravação no .xlsx
    console.warn('ExcelBI: falha ao persistir no .xlsx, mantido no cache por arquivo:', lastErr);
  }
}

/**
 * Escuta alterações em tempo real nas células e abas do Excel (ignorando a aba interna _ExcelBI_State).
 */
export async function subscribeExcelDataChanges(
  onDataChanged: () => void,
): Promise<() => void> {
  if (!isExcelHost()) return () => {};

  let debounceTimer: ReturnType<typeof setTimeout> | null = null;
  let stateSheetId: string | null = null;
  let disposed = false;

  const scheduleNotify = () => {
    if (disposed || Date.now() < internalStateWriteUntil) return;
    if (debounceTimer) clearTimeout(debounceTimer);
    debounceTimer = setTimeout(() => {
      if (!disposed && Date.now() >= internalStateWriteUntil) {
        onDataChanged();
      }
    }, 550);
  };

  const handlers: OfficeExtension.EventHandlerResult<unknown>[] = [];

  try {
    await window.Excel!.run(async (context) => {
      const worksheets = context.workbook.worksheets;
      const stateSheet = worksheets.getItemOrNullObject(STATE_SHEET_NAME);
      stateSheet.load('id,isNullObject');
      await context.sync();

      if (!stateSheet.isNullObject) {
        stateSheetId = stateSheet.id;
      }

      const hChanged = worksheets.onChanged.add(async (event) => {
        if (disposed || Date.now() < internalStateWriteUntil) return;
        if (stateSheetId && event.worksheetId === stateSheetId) return;
        scheduleNotify();
      });
      handlers.push(hChanged as OfficeExtension.EventHandlerResult<unknown>);

      if (worksheets.onAdded) {
        handlers.push(
          worksheets.onAdded.add(async () => scheduleNotify()) as OfficeExtension.EventHandlerResult<unknown>,
        );
      }
      if (worksheets.onDeleted) {
        handlers.push(
          worksheets.onDeleted.add(async () => scheduleNotify()) as OfficeExtension.EventHandlerResult<unknown>,
        );
      }
      if (worksheets.onNameChanged) {
        handlers.push(
          worksheets.onNameChanged.add(async () => scheduleNotify()) as OfficeExtension.EventHandlerResult<unknown>,
        );
      }

      await context.sync();
    });
  } catch {
    // Versões antigas do Excel sem WorksheetCollection.onChanged continuam atualizando via foco da janela
  }

  return () => {
    disposed = true;
    if (debounceTimer) clearTimeout(debounceTimer);
    if (handlers.length === 0 || !isExcelHost()) return;
    window.Excel!.run(async (context) => {
      for (const h of handlers) {
        try {
          h.remove();
        } catch {
          // ignore
        }
      }
      await context.sync();
    }).catch(() => {});
  };
}

export async function toggleBaseSheetsVisibilityInExcel(
  sheetNames: string[],
  hidden: boolean,
): Promise<void> {
  if (!isExcelHost()) {
    if (isDialogBridgeMode()) {
      sendMessageToExcelParent({ type: 'TOGGLE_SHEETS', sheetNames, hidden });
    }
    return;
  }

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

export async function loadProjectFromExcelWorkbook(
  fileKey?: string,
): Promise<LoadedWorkbookState> {
  const parseSerializedState = (joined: string): LoadedWorkbookState => {
    if (!joined.trim()) return { found: false };
    try {
      const parsed = JSON.parse(joined) as {
        encrypted?: boolean;
        envelope?: EncryptedEnvelope;
        security?: SecurityConfig;
        project?: DashboardProject;
      };
      if (parsed.encrypted && parsed.envelope) {
        return {
          found: true,
          encrypted: true,
          envelope: parsed.envelope,
          security: parsed.security,
          fileKey,
        };
      }
      if (parsed.project) {
        return {
          found: true,
          encrypted: false,
          project: parsed.project,
          fileKey,
        };
      }
    } catch {
      return { found: false };
    }
    return { found: false };
  };

  let workbookResult: LoadedWorkbookState = { found: false, fileKey };

  if (isExcelHost()) {
    // 1. Tenta Office.context.document.settings (nativo e mais universal no Excel)
    const fromDocSettings = loadFromOfficeDocumentSettings();
    if (fromDocSettings) {
      const parsed = parseSerializedState(fromDocSettings);
      if (parsed.found) workbookResult = parsed;
    }

    // 2. Tenta context.workbook.settings em Excel.run isolado
    if (!workbookResult.found) {
      try {
        const fromWbSettings = await window.Excel!.run(async (context) => {
          if (!context.workbook.settings) return null;
          const setting = context.workbook.settings.getItemOrNullObject(WORKBOOK_SETTING_KEY);
          setting.load('value,isNullObject');
          await context.sync();
          if (!setting.isNullObject && typeof setting.value === 'string' && setting.value.trim()) {
            return setting.value;
          }
          return null;
        });
        if (fromWbSettings) {
          const parsed = parseSerializedState(fromWbSettings);
          if (parsed.found) workbookResult = parsed;
        }
      } catch {
        // continua para o próximo fallback
      }
    }

    // 3. Tenta aba VeryHidden _ExcelBI_State em Excel.run isolado
    if (!workbookResult.found) {
      try {
        const fromSheet = await window.Excel!.run(async (context) => {
          const sheets = context.workbook.worksheets;
          const stateSheet = sheets.getItemOrNullObject(STATE_SHEET_NAME);
          stateSheet.load('isNullObject');
          await context.sync();
          if (stateSheet.isNullObject) return null;
          const used = stateSheet.getUsedRangeOrNullObject(true);
          used.load('values,isNullObject');
          await context.sync();
          if (used.isNullObject || !used.values || used.values.length === 0) return null;
          return used.values.map((row) => String(row[0] ?? '')).join('');
        });
        if (fromSheet) {
          const parsed = parseSerializedState(fromSheet);
          if (parsed.found) workbookResult = parsed;
        }
      } catch {
        // continua para cache por arquivo
      }
    }
  }

  // 4. Compara com o cache instantâneo DESTE arquivo (por fileKey único) e escolhe sempre o mais recente!
  if (fileKey) {
    const cached = loadLocalWorkbookCache(fileKey);
    if (cached) {
      const cachedParsed = parseSerializedState(cached);
      if (cachedParsed.found) {
        if (!workbookResult.found) return cachedParsed;
        // Se ambos têm projeto não criptografado, pega o de updatedAt mais recente
        if (cachedParsed.project?.updatedAt && workbookResult.project?.updatedAt) {
          const tCache = Date.parse(cachedParsed.project.updatedAt) || 0;
          const tWb = Date.parse(workbookResult.project.updatedAt) || 0;
          if (tCache > tWb) return cachedParsed;
        }
      }
    }
  }

  return workbookResult;
}

/**
 * Envia mensagem do Dialog filho para o Excel pai (Taskpane ou Commands).
 */
export function sendMessageToExcelParent(msg: DialogBridgeMessage): void {
  try {
    window.Office?.context?.ui?.messageParent(JSON.stringify(msg));
  } catch {
    // ignore outside dialog
  }
}

/**
 * Registra listener dentro do Dialog filho para receber abas/estado do Excel pai.
 */
export function subscribeDialogParentMessages(
  onMessage: (msg: ParentToDialogMessage) => void,
): void {
  try {
    window.Office?.context?.ui?.addHandlerAsync(
      window.Office.EventType.DialogParentMessageReceived,
      (arg: { message: string }) => {
        try {
          const parsed = JSON.parse(arg.message) as ParentToDialogMessage;
          onMessage(parsed);
        } catch {
          // ignore malformed messages
        }
      },
    );
  } catch {
    // ignore if DialogApi 1.2 unavailable
  }
}

/**
 * Abre o Studio em janela expandida do Excel (100% × 100%) com ponte bidirecional de dados reais da planilha!
 */
export function openFullscreenDialog(onCompleted?: () => void): void {
  if (!window.Office?.context?.ui?.displayDialogAsync) {
    onCompleted?.();
    return;
  }

  const url = new URL(
    'index.html?view=studio&fullscreen=1&bridge=dialog',
    window.location.href,
  ).toString();

  window.Office.context.ui.displayDialogAsync(
    url,
    {
      height: 100,
      width: 100,
      displayInIframe: false,
    },
    (asyncResult) => {
      if (asyncResult.status !== window.Office!.AsyncResultStatus.Succeeded) {
        onCompleted?.();
        return;
      }

      const dialog = asyncResult.value;
      let stopExcelWatcher: (() => void) | null = null;

      const sendToChild = (payload: ParentToDialogMessage) => {
        try {
          dialog.messageChild(JSON.stringify(payload));
        } catch {
          // ignore if dialog closed
        }
      };

      const pushFullExcelSync = async () => {
        try {
          const sheets = await readAllExcelSheets();
          const fileKey = computeWorkbookFileKey(sheets);
          const savedState = await loadProjectFromExcelWorkbook(fileKey).catch(
            (): LoadedWorkbookState => ({ found: false, fileKey }),
          );
          sendToChild({ type: 'EXCEL_SYNC_DATA', sheets, savedState, fileKey });
        } catch (err) {
          sendToChild({
            type: 'EXCEL_ERROR',
            message: err instanceof Error ? err.message : 'Erro ao ler abas do Excel.',
          });
        }
      };

      // Atualiza o Dialog automaticamente sempre que qualquer célula for editada no Excel!
      subscribeExcelDataChanges(async () => {
        try {
          const sheets = await readAllExcelSheets();
          sendToChild({ type: 'EXCEL_SHEETS_ONLY', sheets });
        } catch {
          // ignore transient edit errors
        }
      })
        .then((unsub) => {
          stopExcelWatcher = unsub;
        })
        .catch(() => {});

      dialog.addEventHandler(
        window.Office!.EventType.DialogMessageReceived,
        async (arg: { message: string } | { error: number }) => {
          if (!('message' in arg)) return;
          try {
            const msg = JSON.parse(arg.message) as DialogBridgeMessage;
            if (msg.type === 'DIALOG_READY') {
              await pushFullExcelSync();
            } else if (msg.type === 'REQUEST_SYNC') {
              const sheets = await readAllExcelSheets();
              sendToChild({ type: 'EXCEL_SHEETS_ONLY', sheets });
            } else if (msg.type === 'SAVE_WORKBOOK') {
              await saveProjectToExcelWorkbook(msg.project, msg.encrypted, {
                applyHiddenSheets: msg.applyHiddenSheets ?? false,
                fileKey: msg.fileKey,
              });
              sendToChild({ type: 'SAVE_RESULT', ok: true });
            } else if (msg.type === 'TOGGLE_SHEETS') {
              await toggleBaseSheetsVisibilityInExcel(msg.sheetNames, msg.hidden);
            }
          } catch (err) {
            sendToChild({
              type: 'SAVE_RESULT',
              ok: false,
              message: err instanceof Error ? err.message : 'Erro na comunicação com o Excel.',
            });
          }
        },
      );

      dialog.addEventHandler(window.Office!.EventType.DialogEventReceived, () => {
        stopExcelWatcher?.();
        onCompleted?.();
      });
    },
  );
}
