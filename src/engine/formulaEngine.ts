import { WorkbookSheet } from '../types/dashboard';
import { computeDescriptiveStats } from './analyticsEngine';

export interface FormulaEvalResult {
  value: number | string | boolean | null;
  error?: string;
}

type EvalValue = number | string | boolean | null | unknown[];

function toNumber(v: unknown): number {
  if (typeof v === 'number') return Number.isFinite(v) ? v : 0;
  if (typeof v === 'boolean') return v ? 1 : 0;
  if (v === null || v === undefined || v === '') return 0;
  const raw = String(v)
    .trim()
    .replace(/^R\$\s*/i, '')
    .replace(/^US\$\s*/i, '')
    .replace(/\s+/g, '');
  const isPercent = raw.endsWith('%');
  const str = isPercent ? raw.slice(0, -1) : raw;
  let n = NaN;
  // Handle PT-BR numeric formatting like 1.234,56 or 935,5%
  if (/^-?\d{1,3}(\.\d{3})+(,\d+)?$/.test(str)) {
    n = Number(str.replace(/\./g, '').replace(',', '.'));
  } else if (/^-?\d+,\d+$/.test(str)) {
    n = Number(str.replace(',', '.'));
  } else {
    n = Number(str);
  }
  if (!Number.isFinite(n)) return 0;
  return isPercent ? n / 100 : n;
}

function isNumericValue(v: unknown): boolean {
  if (typeof v === 'number') return Number.isFinite(v);
  if (typeof v !== 'string') return false;
  const raw = v
    .trim()
    .replace(/^R\$\s*/i, '')
    .replace(/^US\$\s*/i, '')
    .replace(/\s+/g, '');
  if (!raw) return false;
  const str = raw.endsWith('%') ? raw.slice(0, -1) : raw;
  if (!str) return false;
  if (/^-?\d{1,3}(\.\d{3})+(,\d+)?$/.test(str)) return true;
  if (/^-?\d+,\d+$/.test(str)) return true;
  return Number.isFinite(Number(str));
}

function flattenNumbers(args: EvalValue[]): number[] {
  const out: number[] = [];
  for (const a of args) {
    if (Array.isArray(a)) {
      for (const item of a) {
        if (item !== null && item !== undefined && item !== '' && isNumericValue(item)) {
          out.push(toNumber(item));
        }
      }
    } else if (a !== null && a !== undefined && a !== '') {
      out.push(toNumber(a));
    }
  }
  return out;
}

function matchesCriteria(cellValue: unknown, criteria: unknown): boolean {
  if (criteria === null || criteria === undefined) return cellValue === criteria;
  const critStr = String(criteria).trim();
  const opMatch = critStr.match(/^(>=|<=|<>|!=|>|<|=)(.*)$/);
  if (opMatch) {
    const op = opMatch[1];
    const rhsRaw = opMatch[2].trim();
    const rhsNum = Number(rhsRaw.replace(',', '.'));
    const lhsNum = toNumber(cellValue);
    const useNum = rhsRaw !== '' && Number.isFinite(rhsNum) && isNumericValue(cellValue);

    if (op === '>') return useNum ? lhsNum > rhsNum : String(cellValue) > rhsRaw;
    if (op === '>=') return useNum ? lhsNum >= rhsNum : String(cellValue) >= rhsRaw;
    if (op === '<') return useNum ? lhsNum < rhsNum : String(cellValue) < rhsRaw;
    if (op === '<=') return useNum ? lhsNum <= rhsNum : String(cellValue) <= rhsRaw;
    if (op === '<>' || op === '!=') {
      return useNum
        ? lhsNum !== rhsNum
        : String(cellValue ?? '').toLowerCase() !== rhsRaw.toLowerCase();
    }
    if (op === '=') {
      return useNum
        ? lhsNum === rhsNum
        : String(cellValue ?? '').toLowerCase() === rhsRaw.toLowerCase();
    }
  }

  // Wildcard support (* and ?)
  if (critStr.includes('*') || critStr.includes('?')) {
    const escaped = critStr
      .replace(/[.+^${}()|[\]\\]/g, '\\$&')
      .replace(/\*/g, '.*')
      .replace(/\?/g, '.');
    return new RegExp(`^${escaped}$`, 'i').test(String(cellValue ?? ''));
  }

  if (typeof criteria === 'number' && isNumericValue(cellValue)) {
    return toNumber(cellValue) === criteria;
  }
  return String(cellValue ?? '').trim().toLowerCase() === critStr.toLowerCase();
}

function colLetterToIndex(letters: string): number {
  let idx = 0;
  const up = letters.toUpperCase();
  for (let i = 0; i < up.length; i++) {
    idx = idx * 26 + (up.charCodeAt(i) - 64);
  }
  return idx - 1;
}

interface Token {
  type: 'number' | 'string' | 'ident' | 'ref' | 'op' | 'lparen' | 'rparen' | 'sep';
  value: string;
}

function tokenize(expr: string, sheetNames: string[] = []): Token[] {
  const tokens: Token[] = [];
  let i = 0;
  const len = expr.length;
  // Sort longest sheet names first so "Base Vendas 2026[Col]" matches before "Base[Col]"
  const sortedSheets = [...sheetNames]
    .filter((n) => /[^A-Za-zÀ-ÿ0-9_.]/.test(n))
    .sort((a, b) => b.length - a.length);

  while (i < len) {
    const ch = expr[i];
    if (/\s/.test(ch)) {
      i++;
      continue;
    }

    // Unquoted sheet name with spaces/hyphens directly before [Column] or !Range
    let matchedSpecialSheet = false;
    for (const sn of sortedSheets) {
      if (expr.slice(i, i + sn.length).toLowerCase() === sn.toLowerCase()) {
        const after = expr[i + sn.length];
        if (after === '[') {
          let ref = `'${sn}'[`;
          i += sn.length + 1;
          while (i < len && expr[i] !== ']') ref += expr[i++];
          if (i < len) ref += expr[i++];
          tokens.push({ type: 'ref', value: ref });
          matchedSpecialSheet = true;
          break;
        } else if (after === '!') {
          let ref = `'${sn}'!`;
          i += sn.length + 1;
          while (i < len && /[A-Za-zÀ-ÿ0-9_$:]/.test(expr[i])) ref += expr[i++];
          tokens.push({ type: 'ref', value: ref });
          matchedSpecialSheet = true;
          break;
        }
      }
    }
    if (matchedSpecialSheet) continue;

    // Strings "..."
    if (ch === '"') {
      let str = '';
      i++;
      while (i < len && expr[i] !== '"') {
        if (expr[i] === '\\' && i + 1 < len) {
          str += expr[i + 1];
          i += 2;
        } else {
          str += expr[i++];
        }
      }
      i++; // closing quote
      tokens.push({ type: 'string', value: str });
      continue;
    }

    // Quoted sheet reference: 'Minha Aba'[Coluna] or 'Minha Aba'!Coluna or 'Minha Aba'!A1:A10
    if (ch === "'") {
      let raw = "'";
      i++;
      while (i < len && expr[i] !== "'") raw += expr[i++];
      if (i < len) raw += expr[i++]; // closing '
      if (expr[i] === '[') {
        while (i < len && expr[i] !== ']') raw += expr[i++];
        if (i < len) raw += expr[i++];
      } else if (expr[i] === '!') {
        raw += expr[i++];
        while (i < len && /[\wÀ-ÿ$:]/.test(expr[i])) raw += expr[i++];
      }
      tokens.push({ type: 'ref', value: raw });
      continue;
    }

    // Numbers
    if (/\d/.test(ch) || (ch === '.' && /\d/.test(expr[i + 1] ?? ''))) {
      let num = '';
      while (i < len && /[\d.]/.test(expr[i])) num += expr[i++];
      tokens.push({ type: 'number', value: num });
      continue;
    }

    // Multi-char operators
    const two = expr.slice(i, i + 2);
    if (['>=', '<=', '<>', '!='].includes(two)) {
      tokens.push({ type: 'op', value: two });
      i += 2;
      continue;
    }
    if ('+-*/^&=<>,;()'.includes(ch)) {
      if (ch === '(') tokens.push({ type: 'lparen', value: ch });
      else if (ch === ')') tokens.push({ type: 'rparen', value: ch });
      else if (ch === ';' || ch === ',') tokens.push({ type: 'sep', value: ch });
      else tokens.push({ type: 'op', value: ch });
      i++;
      continue;
    }

    // Standalone [Column]
    if (ch === '[') {
      let ref = '[';
      i++;
      while (i < len && expr[i] !== ']') ref += expr[i++];
      if (i < len) ref += expr[i++];
      tokens.push({ type: 'ref', value: ref });
      continue;
    }

    // Identifiers, Sheet[Col], Sheet!Col, Sheet!A1:B10
    if (/[A-Za-zÀ-ÿ_]/.test(ch)) {
      let id = '';
      while (i < len && /[A-Za-zÀ-ÿ0-9_.]/.test(expr[i])) id += expr[i++];
      if (expr[i] === '[') {
        let ref = id + '[';
        i++;
        while (i < len && expr[i] !== ']') ref += expr[i++];
        if (i < len) ref += expr[i++];
        tokens.push({ type: 'ref', value: ref });
      } else if (expr[i] === '!') {
        let ref = id + '!';
        i++;
        while (i < len && /[A-Za-zÀ-ÿ0-9_$:]/.test(expr[i])) ref += expr[i++];
        tokens.push({ type: 'ref', value: ref });
      } else {
        tokens.push({ type: 'ident', value: id });
      }
      continue;
    }

    i++;
  }
  return tokens;
}

function normalizeFnName(name: string): string {
  return name
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toUpperCase();
}

export function evaluateExcelFormula(
  formulaInput: string,
  sheets: WorkbookSheet[],
  defaultSheetName?: string,
): FormulaEvalResult {
  const trimmed = formulaInput.trim();
  if (!trimmed) return { value: null };

  const expr = trimmed.startsWith('=') ? trimmed.slice(1).trim() : trimmed;
  if (!expr) return { value: null };

  const sheetMap = new Map<string, WorkbookSheet>();
  for (const s of sheets) {
    sheetMap.set(s.name.toLowerCase(), s);
  }
  const fallbackSheet =
    (defaultSheetName && sheetMap.get(defaultSheetName.toLowerCase())) ||
    sheets.find((s) => s.integrated) ||
    sheets[0];

  const resolveRef = (rawRef: string): EvalValue => {
    // Pattern 1: [Column] -> uses fallbackSheet
    if (rawRef.startsWith('[') && rawRef.endsWith(']')) {
      const colName = rawRef.slice(1, -1).trim();
      if (!fallbackSheet) return [];
      return getColumnValues(fallbackSheet, colName);
    }

    // Pattern 2: Sheet[Column], 'Sheet Name'[Column], or Excel TableName[Column]
    const bracketMatch = rawRef.match(/^'?([^'!\[]+)'?\[([^\]]+)\]$/);
    if (bracketMatch) {
      const sheetOrTable = bracketMatch[1].trim();
      const colName = bracketMatch[2].trim();
      const sheet = sheetMap.get(sheetOrTable.toLowerCase());
      if (sheet) {
        return getColumnValues(sheet, colName);
      }
      // Fallback para nome de Tabela Estruturada do Excel (ex: Tabela_Bonus_Principal_1[Coluna]):
      // procura na aba padrão primeiro, depois em todas as abas integradas que possuam essa coluna!
      const candidates = [
        ...(fallbackSheet ? [fallbackSheet] : []),
        ...sheets.filter((s) => s !== fallbackSheet && s.integrated),
        ...sheets.filter((s) => s !== fallbackSheet && !s.integrated),
      ];
      for (const cand of candidates) {
        if (findColumnName(cand, colName)) {
          return getColumnValues(cand, colName);
        }
      }
      throw new Error(`Aba ou tabela "${sheetOrTable}" (coluna "${colName.replace(/\s+/g, ' ')}") não encontrada`);
    }

    // Pattern 3: Sheet!A1:B10 or Sheet!B2 or Sheet!ColumnName
    const bangMatch = rawRef.match(/^'?([^'!]+)'?!(.+)$/);
    if (bangMatch) {
      const sheetName = bangMatch[1].trim();
      const target = bangMatch[2].trim();
      const sheet = sheetMap.get(sheetName.toLowerCase());
      if (!sheet) throw new Error(`Aba "${sheetName}" não encontrada`);

      // Range A2:A50
      const rangeMatch = target.match(/^\$?([A-Za-z]+)\$?(\d+):\$?([A-Za-z]+)\$?(\d+)$/);
      if (rangeMatch) {
        const c1 = colLetterToIndex(rangeMatch[1]);
        const r1 = parseInt(rangeMatch[2], 10);
        const c2 = colLetterToIndex(rangeMatch[3]);
        const r2 = parseInt(rangeMatch[4], 10);
        const vals: unknown[] = [];
        for (let r = Math.min(r1, r2); r <= Math.max(r1, r2); r++) {
          const rowObj = sheet.rows[r - 2]; // Row 1 is header, Row 2 is rows[0]
          if (!rowObj) continue;
          for (let c = Math.min(c1, c2); c <= Math.max(c1, c2); c++) {
            const colMeta = sheet.columns[c];
            if (colMeta) vals.push(rowObj[colMeta.name]);
          }
        }
        return vals;
      }

      // Single cell B2
      const cellMatch = target.match(/^\$?([A-Za-z]+)\$?(\d+)$/);
      if (cellMatch) {
        const c = colLetterToIndex(cellMatch[1]);
        const r = parseInt(cellMatch[2], 10);
        const colMeta = sheet.columns[c];
        if (!colMeta) return null;
        if (r === 1) return colMeta.name;
        const rowObj = sheet.rows[r - 2];
        return rowObj ? (rowObj[colMeta.name] as EvalValue) : null;
      }

      // Column name: Vendas!Receita
      return getColumnValues(sheet, target);
    }

    return null;
  };

  function normalizeColKey(s: string): string {
    return s.replace(/\s+/g, ' ').trim().toLowerCase();
  }

  function findColumnName(sheet: WorkbookSheet, colQuery: string): string | null {
    const exact = sheet.columns.find((c) => c.name.toLowerCase() === colQuery.toLowerCase());
    if (exact) return exact.name;
    const normQuery = normalizeColKey(colQuery);
    const fuzzy = sheet.columns.find((c) => normalizeColKey(c.name) === normQuery);
    return fuzzy ? fuzzy.name : null;
  }

  function getColumnValues(sheet: WorkbookSheet, colQuery: string): unknown[] {
    const matched = findColumnName(sheet, colQuery);
    const colName = matched ?? colQuery;
    return sheet.rows.map((r) => r[colName]);
  }

  const tokens = tokenize(
    expr,
    sheets.map((s) => s.name),
  );
  let pos = 0;

  const peek = () => tokens[pos];
  const consume = () => tokens[pos++];

  function parseComparison(): EvalValue {
    let left = parseConcat();
    while (peek()?.type === 'op' && ['=', '<>', '!=', '<', '<=', '>', '>='].includes(peek()!.value)) {
      const op = consume().value;
      const right = parseConcat();
      const lNum = toNumber(left);
      const rNum = toNumber(right);
      const bothNum =
        (typeof left === 'number' || isNumericValue(left)) &&
        (typeof right === 'number' || isNumericValue(right));

      if (op === '=') {
        left = bothNum
          ? lNum === rNum
          : String(left ?? '').toLowerCase() === String(right ?? '').toLowerCase();
      } else if (op === '<>' || op === '!=') {
        left = bothNum
          ? lNum !== rNum
          : String(left ?? '').toLowerCase() !== String(right ?? '').toLowerCase();
      } else if (op === '>') left = lNum > rNum;
      else if (op === '>=') left = lNum >= rNum;
      else if (op === '<') left = lNum < rNum;
      else if (op === '<=') left = lNum <= rNum;
    }
    return left;
  }

  function parseConcat(): EvalValue {
    let left = parseAddSub();
    while (peek()?.type === 'op' && peek()!.value === '&') {
      consume();
      const right = parseAddSub();
      left = `${left ?? ''}${right ?? ''}`;
    }
    return left;
  }

  function parseAddSub(): EvalValue {
    let left = parseMulDiv();
    while (peek()?.type === 'op' && (peek()!.value === '+' || peek()!.value === '-')) {
      const op = consume().value;
      const right = parseMulDiv();
      left = op === '+' ? toNumber(left) + toNumber(right) : toNumber(left) - toNumber(right);
    }
    return left;
  }

  function parseMulDiv(): EvalValue {
    let left = parsePower();
    while (peek()?.type === 'op' && (peek()!.value === '*' || peek()!.value === '/')) {
      const op = consume().value;
      const right = parsePower();
      if (op === '*') left = toNumber(left) * toNumber(right);
      else {
        const denom = toNumber(right);
        if (denom === 0) throw new Error('#DIV/0!');
        left = toNumber(left) / denom;
      }
    }
    return left;
  }

  function parsePower(): EvalValue {
    let left = parseUnary();
    while (peek()?.type === 'op' && peek()!.value === '^') {
      consume();
      const right = parseUnary();
      left = toNumber(left) ** toNumber(right);
    }
    return left;
  }

  function parseUnary(): EvalValue {
    if (peek()?.type === 'op' && peek()!.value === '-') {
      consume();
      return -toNumber(parseUnary());
    }
    if (peek()?.type === 'op' && peek()!.value === '+') {
      consume();
      return toNumber(parseUnary());
    }
    return parsePrimary();
  }

  function callFunction(rawName: string, args: EvalValue[]): EvalValue {
    const fn = normalizeFnName(rawName);

    switch (fn) {
      case 'SOMA':
      case 'SUM':
        return flattenNumbers(args).reduce((s, v) => s + v, 0);

      case 'PRODUTO':
      case 'PRODUCT': {
        const nums = flattenNumbers(args);
        return nums.length ? nums.reduce((p, v) => p * v, 1) : 0;
      }

      case 'SUBTOTAL': {
        const rawCode = Math.round(toNumber(args[0]));
        const code = rawCode >= 100 ? rawCode - 100 : rawCode;
        const rest = args.slice(1);
        switch (code) {
          case 1:
            return callFunction('MEDIA', rest);
          case 2:
            return callFunction('CONT.NUM', rest);
          case 3:
            return callFunction('CONT.VALORES', rest);
          case 4:
            return callFunction('MAXIMO', rest);
          case 5:
            return callFunction('MINIMO', rest);
          case 6:
            return callFunction('PRODUTO', rest);
          case 7:
          case 8:
            return callFunction('DESVPAD', rest);
          case 9:
            return callFunction('SOMA', rest);
          case 10:
          case 11:
            return callFunction('VAR', rest);
          default:
            return callFunction('SOMA', rest);
        }
      }

      case 'MEDIA':
      case 'AVERAGE': {
        const nums = flattenNumbers(args);
        return nums.length ? nums.reduce((s, v) => s + v, 0) / nums.length : 0;
      }

      case 'CONT.NUM':
      case 'COUNT':
        return flattenNumbers(args).length;

      case 'CONT.VALORES':
      case 'COUNTA': {
        let count = 0;
        for (const a of args) {
          if (Array.isArray(a)) {
            count += a.filter((x) => x !== null && x !== undefined && x !== '').length;
          } else if (a !== null && a !== undefined && a !== '') {
            count++;
          }
        }
        return count;
      }

      case 'CONT.DISTINTOS':
      case 'COUNTUNIQUE': {
        const set = new Set<string>();
        for (const a of args) {
          const arr = Array.isArray(a) ? a : [a];
          for (const item of arr) {
            if (item !== null && item !== undefined && item !== '') {
              set.add(String(item));
            }
          }
        }
        return set.size;
      }

      case 'MAXIMO':
      case 'MAXIMOA':
      case 'MAX': {
        const nums = flattenNumbers(args);
        return nums.length ? Math.max(...nums) : 0;
      }

      case 'MINIMO':
      case 'MINIMOA':
      case 'MIN': {
        const nums = flattenNumbers(args);
        return nums.length ? Math.min(...nums) : 0;
      }

      case 'MAXIMOSES':
      case 'MAXSES':
      case 'MAXIFS': {
        const valRange = Array.isArray(args[0]) ? args[0] : [args[0]];
        const matched: number[] = [];
        for (let i = 0; i < valRange.length; i++) {
          let ok = true;
          for (let p = 1; p + 1 < args.length; p += 2) {
            const cRange = Array.isArray(args[p]) ? (args[p] as unknown[]) : [args[p]];
            if (!matchesCriteria(cRange[i], args[p + 1])) {
              ok = false;
              break;
            }
          }
          if (ok && isNumericValue(valRange[i])) matched.push(toNumber(valRange[i]));
        }
        return matched.length ? Math.max(...matched) : 0;
      }

      case 'MINIMOSES':
      case 'MINSES':
      case 'MINIFS': {
        const valRange = Array.isArray(args[0]) ? args[0] : [args[0]];
        const matched: number[] = [];
        for (let i = 0; i < valRange.length; i++) {
          let ok = true;
          for (let p = 1; p + 1 < args.length; p += 2) {
            const cRange = Array.isArray(args[p]) ? (args[p] as unknown[]) : [args[p]];
            if (!matchesCriteria(cRange[i], args[p + 1])) {
              ok = false;
              break;
            }
          }
          if (ok && isNumericValue(valRange[i])) matched.push(toNumber(valRange[i]));
        }
        return matched.length ? Math.min(...matched) : 0;
      }

      case 'MAIOR':
      case 'LARGE': {
        const nums = flattenNumbers([args[0]]).sort((a, b) => b - a);
        const k = Math.max(1, Math.round(toNumber(args[1] ?? 1)));
        return nums[k - 1] ?? 0;
      }

      case 'MENOR':
      case 'SMALL': {
        const nums = flattenNumbers([args[0]]).sort((a, b) => a - b);
        const k = Math.max(1, Math.round(toNumber(args[1] ?? 1)));
        return nums[k - 1] ?? 0;
      }

      case 'MED':
      case 'MEDIAN':
        return computeDescriptiveStats(flattenNumbers(args)).median;

      case 'DESVPAD':
      case 'DESVPAD.A':
      case 'STDEV':
      case 'STDEV.S':
        return computeDescriptiveStats(flattenNumbers(args)).stdDev;

      case 'VAR':
      case 'VAR.A':
      case 'VAR.S': {
        const sd = computeDescriptiveStats(flattenNumbers(args)).stdDev;
        return sd * sd;
      }

      case 'SOMASE':
      case 'SUMIF': {
        const range = Array.isArray(args[0]) ? args[0] : [args[0]];
        const criteria = args[1];
        const sumRange = args[2] ? (Array.isArray(args[2]) ? args[2] : [args[2]]) : range;
        let sum = 0;
        for (let i = 0; i < range.length; i++) {
          if (matchesCriteria(range[i], criteria)) sum += toNumber(sumRange[i]);
        }
        return sum;
      }

      case 'SOMASES':
      case 'SUMIFS': {
        const sumRange = Array.isArray(args[0]) ? args[0] : [args[0]];
        let sum = 0;
        for (let i = 0; i < sumRange.length; i++) {
          let ok = true;
          for (let p = 1; p + 1 < args.length; p += 2) {
            const cRange = Array.isArray(args[p]) ? (args[p] as unknown[]) : [args[p]];
            const crit = args[p + 1];
            if (!matchesCriteria(cRange[i], crit)) {
              ok = false;
              break;
            }
          }
          if (ok) sum += toNumber(sumRange[i]);
        }
        return sum;
      }

      case 'CONT.SE':
      case 'COUNTIF': {
        const range = Array.isArray(args[0]) ? args[0] : [args[0]];
        const criteria = args[1];
        return range.filter((v) => matchesCriteria(v, criteria)).length;
      }

      case 'CONT.SES':
      case 'COUNTIFS': {
        const firstRange = Array.isArray(args[0]) ? args[0] : [args[0]];
        let count = 0;
        for (let i = 0; i < firstRange.length; i++) {
          let ok = true;
          for (let p = 0; p + 1 < args.length; p += 2) {
            const cRange = Array.isArray(args[p]) ? (args[p] as unknown[]) : [args[p]];
            if (!matchesCriteria(cRange[i], args[p + 1])) {
              ok = false;
              break;
            }
          }
          if (ok) count++;
        }
        return count;
      }

      case 'MEDIASE':
      case 'AVERAGEIF': {
        const range = Array.isArray(args[0]) ? args[0] : [args[0]];
        const criteria = args[1];
        const avgRange = args[2] ? (Array.isArray(args[2]) ? args[2] : [args[2]]) : range;
        let sum = 0;
        let cnt = 0;
        for (let i = 0; i < range.length; i++) {
          if (matchesCriteria(range[i], criteria)) {
            sum += toNumber(avgRange[i]);
            cnt++;
          }
        }
        return cnt ? sum / cnt : 0;
      }

      case 'MEDIASES':
      case 'AVERAGEIFS': {
        const avgRange = Array.isArray(args[0]) ? args[0] : [args[0]];
        let sum = 0;
        let cnt = 0;
        for (let i = 0; i < avgRange.length; i++) {
          let ok = true;
          for (let p = 1; p + 1 < args.length; p += 2) {
            const cRange = Array.isArray(args[p]) ? (args[p] as unknown[]) : [args[p]];
            if (!matchesCriteria(cRange[i], args[p + 1])) {
              ok = false;
              break;
            }
          }
          if (ok) {
            sum += toNumber(avgRange[i]);
            cnt++;
          }
        }
        return cnt ? sum / cnt : 0;
      }

      case 'SE':
      case 'IF':
        return Boolean(args[0]) ? (args[1] ?? true) : (args[2] ?? false);

      case 'E':
      case 'AND':
        return args.every((a) => Boolean(a));

      case 'OU':
      case 'OR':
        return args.some((a) => Boolean(a));

      case 'NAO':
      case 'NOT':
        return !Boolean(args[0]);

      case 'ARRED':
      case 'ROUND': {
        const num = toNumber(args[0]);
        const digits = Math.round(toNumber(args[1] ?? 0));
        const factor = 10 ** digits;
        return Math.round(num * factor) / factor;
      }

      case 'ABS':
        return Math.abs(toNumber(args[0]));

      case 'RAIZ':
      case 'SQRT':
        return Math.sqrt(Math.max(0, toNumber(args[0])));

      case 'POTENCIA':
      case 'POWER':
        return toNumber(args[0]) ** toNumber(args[1]);

      case 'INT':
        return Math.floor(toNumber(args[0]));

      case 'MOD':
        return toNumber(args[0]) % toNumber(args[1]);

      case 'CONCAT':
      case 'CONCATENAR':
      case 'CONCATENATE':
        return args.map((a) => (Array.isArray(a) ? a.join('') : String(a ?? ''))).join('');

      case 'MAIUSCULA':
      case 'UPPER':
        return String(args[0] ?? '').toUpperCase();

      case 'MINUSCULA':
      case 'LOWER':
        return String(args[0] ?? '').toLowerCase();

      case 'NUM.CARACT':
      case 'LEN':
        return String(args[0] ?? '').length;

      case 'CORREL':
      case 'RQUAD':
      case 'RSQ':
      case 'INCLINACAO':
      case 'SLOPE':
      case 'INTERCEPCAO':
      case 'INTERCEPT': {
        const ys = Array.isArray(args[0]) ? args[0].map(toNumber) : [toNumber(args[0])];
        const xs = Array.isArray(args[1]) ? args[1].map(toNumber) : [toNumber(args[1])];
        const n = Math.min(xs.length, ys.length);
        if (n < 2) return 0;
        let sx = 0,
          sy = 0,
          sxy = 0,
          sxx = 0,
          syy = 0;
        for (let i = 0; i < n; i++) {
          sx += xs[i];
          sy += ys[i];
          sxy += xs[i] * ys[i];
          sxx += xs[i] * xs[i];
          syy += ys[i] * ys[i];
        }
        const denomX = n * sxx - sx * sx;
        const slope = denomX !== 0 ? (n * sxy - sx * sy) / denomX : 0;
        if (fn === 'INCLINACAO' || fn === 'SLOPE') return slope;
        if (fn === 'INTERCEPCAO' || fn === 'INTERCEPT') return (sy - slope * sx) / n;
        const denomR = Math.sqrt(Math.max(0, denomX * (n * syy - sy * sy)));
        const r = denomR !== 0 ? (n * sxy - sx * sy) / denomR : 0;
        return fn === 'CORREL' ? r : r * r;
      }

      default:
        throw new Error(`Função desconhecida: ${rawName}`);
    }
  }

  function parsePrimary(): EvalValue {
    const tok = peek();
    if (!tok) return null;

    if (tok.type === 'number') {
      consume();
      return parseFloat(tok.value);
    }

    if (tok.type === 'string') {
      consume();
      return tok.value;
    }

    if (tok.type === 'ref') {
      consume();
      return resolveRef(tok.value);
    }

    if (tok.type === 'lparen') {
      consume();
      const val = parseComparison();
      if (peek()?.type === 'rparen') consume();
      return val;
    }

    if (tok.type === 'ident') {
      const id = consume().value;
      const upper = normalizeFnName(id);

      // Function call
      if (peek()?.type === 'lparen') {
        consume(); // '('
        // Special handling for SEERRO / IFERROR to catch errors lazily
        if (upper === 'SEERRO' || upper === 'IFERROR') {
          let firstVal: EvalValue = null;
          let hadErr = false;
          try {
            firstVal = parseComparison();
          } catch {
            hadErr = true;
            // Skip to separator
            let depth = 0;
            while (peek()) {
              if (peek()!.type === 'lparen') depth++;
              else if (peek()!.type === 'rparen') {
                if (depth === 0) break;
                depth--;
              } else if (peek()!.type === 'sep' && depth === 0) break;
              consume();
            }
          }
          if (peek()?.type === 'sep') {
            consume();
            const fallbackVal = parseComparison();
            if (peek()?.type === 'rparen') consume();
            return hadErr ? fallbackVal : firstVal;
          }
          if (peek()?.type === 'rparen') consume();
          return firstVal;
        }

        const args: EvalValue[] = [];
        if (peek()?.type !== 'rparen') {
          args.push(parseComparison());
          while (peek()?.type === 'sep') {
            consume();
            args.push(parseComparison());
          }
        }
        if (peek()?.type === 'rparen') consume();
        return callFunction(id, args);
      }

      if (upper === 'VERDADEIRO' || upper === 'TRUE') return true;
      if (upper === 'FALSO' || upper === 'FALSE') return false;

      // Fallback: bare column name in default sheet
      if (fallbackSheet) {
        const col = fallbackSheet.columns.find((c) => c.name.toLowerCase() === id.toLowerCase());
        if (col) return fallbackSheet.rows.map((r) => r[col.name]);
      }
      throw new Error(`Identificador não reconhecido: ${id}`);
    }

    return null;
  }

  try {
    const raw = parseComparison();
    if (Array.isArray(raw)) {
      return { value: raw.length ? (raw[0] as number | string | boolean) : null };
    }
    return { value: raw };
  } catch (err) {
    return {
      value: null,
      error: err instanceof Error ? err.message : 'Erro de sintaxe na fórmula',
    };
  }
}

export const EXCEL_FORMULA_EXAMPLES = [
  { label: 'Soma total', formula: '=SOMA(Vendas[Receita])' },
  { label: 'Soma condicional', formula: '=SOMASES(Vendas[Receita]; Vendas[Regiao]; "Sudeste")' },
  { label: 'Margem %', formula: '=SOMA(Vendas[Lucro]) / SOMA(Vendas[Receita])' },
  { label: 'Ticket médio', formula: '=MÉDIA(Vendas[Receita])' },
  { label: 'Valor Máximo', formula: '=MÁXIMO(Vendas[Receita])' },
  { label: 'Valor Mínimo', formula: '=MÍNIMO(Vendas[Receita])' },
  { label: 'Contagem distinta', formula: '=CONT.DISTINTOS(Vendas[Cliente])' },
  { label: 'Correlação R²', formula: '=RQUAD(Vendas[Receita]; Vendas[Investimento_Mkt])' },
  { label: 'Status Meta (SE)', formula: '=SE(SOMA(Vendas[Receita]) > 500000; "Meta Batida"; "Atenção")' },
];
