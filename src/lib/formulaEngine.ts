import { CellStyle, SheetTabData } from '../types/office';

export function colIndexToLetter(col: number): string {
  let result = '';
  let n = col + 1;
  while (n > 0) {
    const rem = (n - 1) % 26;
    result = String.fromCharCode(65 + rem) + result;
    n = Math.floor((n - 1) / 26);
  }
  return result;
}

export function colLetterToIndex(letter: string): number {
  let col = 0;
  const clean = letter.toUpperCase().replace(/\$/g, '');
  for (let i = 0; i < clean.length; i++) {
    col = col * 26 + (clean.charCodeAt(i) - 64);
  }
  return col - 1;
}

export function parseCellRef(ref: string): { row: number; col: number } | null {
  const m = /^\$?([A-Za-z]+)\$?(\d+)$/.exec(ref.trim());
  if (!m) return null;
  return { col: colLetterToIndex(m[1]), row: parseInt(m[2], 10) - 1 };
}

export function makeCellKey(row: number, col: number): string {
  return `${colIndexToLetter(col)}${row + 1}`;
}

export function expandRange(rangeStr: string): { row: number; col: number }[] {
  const parts = rangeStr.split(':');
  if (parts.length !== 2) {
    const single = parseCellRef(rangeStr);
    return single ? [single] : [];
  }
  const start = parseCellRef(parts[0]);
  const end = parseCellRef(parts[1]);
  if (!start || !end) return [];
  const r1 = Math.min(start.row, end.row);
  const r2 = Math.max(start.row, end.row);
  const c1 = Math.min(start.col, end.col);
  const c2 = Math.max(start.col, end.col);
  const out: { row: number; col: number }[] = [];
  for (let r = r1; r <= r2; r++) {
    for (let c = c1; c <= c2; c++) {
      out.push({ row: r, col: c });
    }
  }
  return out;
}

export function expandRangeMatrix(rangeStr: string): { row: number; col: number }[][] {
  const parts = rangeStr.split(':');
  if (parts.length !== 2) {
    const s = parseCellRef(rangeStr);
    return s ? [[s]] : [];
  }
  const start = parseCellRef(parts[0]);
  const end = parseCellRef(parts[1]);
  if (!start || !end) return [];
  const r1 = Math.min(start.row, end.row);
  const r2 = Math.max(start.row, end.row);
  const c1 = Math.min(start.col, end.col);
  const c2 = Math.max(start.col, end.col);
  const matrix: { row: number; col: number }[][] = [];
  for (let r = r1; r <= r2; r++) {
    const rowArr: { row: number; col: number }[] = [];
    for (let c = c1; c <= c2; c++) {
      rowArr.push({ row: r, col: c });
    }
    matrix.push(rowArr);
  }
  return matrix;
}

type Val = string | number | boolean;

function toNum(v: Val): number {
  if (typeof v === 'number') return Number.isFinite(v) ? v : 0;
  if (typeof v === 'boolean') return v ? 1 : 0;
  const cleaned = String(v).replace(/[$,%\s,]/g, '');
  if (cleaned === '') return 0;
  const n = Number(cleaned);
  return Number.isFinite(n) ? n : 0;
}

function isNumericVal(v: Val): boolean {
  if (typeof v === 'number') return Number.isFinite(v);
  if (typeof v === 'string') {
    const cleaned = v.trim().replace(/[$,%\s,]/g, '');
    return cleaned !== '' && !Number.isNaN(Number(cleaned));
  }
  return false;
}

function toBool(v: Val): boolean {
  if (typeof v === 'boolean') return v;
  if (typeof v === 'number') return v !== 0;
  const s = String(v).trim().toUpperCase();
  return s === 'TRUE' || (s !== '' && s !== 'FALSE' && s !== '0');
}

function splitTopLevelArgs(argStr: string): string[] {
  const args: string[] = [];
  let depth = 0;
  let inQuote = false;
  let current = '';
  for (let i = 0; i < argStr.length; i++) {
    const ch = argStr[i];
    if (ch === '"') {
      inQuote = !inQuote;
      current += ch;
    } else if (!inQuote && ch === '(') {
      depth++;
      current += ch;
    } else if (!inQuote && ch === ')') {
      depth--;
      current += ch;
    } else if (!inQuote && depth === 0 && ch === ',') {
      args.push(current.trim());
      current = '';
    } else {
      current += ch;
    }
  }
  if (current.trim() !== '' || args.length > 0) {
    args.push(current.trim());
  }
  return args;
}

function matchCriteria(cellVal: Val, criteria: Val): boolean {
  const cStr = String(criteria).trim();
  const match = /^(>=|<=|<>|>|<|=)(.*)$/.exec(cStr);
  if (match) {
    const op = match[1];
    const rhs = match[2].trim();
    const lhsNum = toNum(cellVal);
    const rhsNum = toNum(rhs);
    const bothNum = isNumericVal(cellVal) && isNumericVal(rhs);
    if (op === '>') return bothNum ? lhsNum > rhsNum : String(cellVal) > rhs;
    if (op === '<') return bothNum ? lhsNum < rhsNum : String(cellVal) < rhs;
    if (op === '>=') return bothNum ? lhsNum >= rhsNum : String(cellVal) >= rhs;
    if (op === '<=') return bothNum ? lhsNum <= rhsNum : String(cellVal) <= rhs;
    if (op === '<>') return String(cellVal).toLowerCase() !== rhs.toLowerCase();
    return String(cellVal).toLowerCase() === rhs.toLowerCase();
  }
  return String(cellVal).toLowerCase() === cStr.toLowerCase();
}

export function evaluateSheetCell(
  cellKey: string,
  activeSheet: SheetTabData,
  allSheets: SheetTabData[],
  visited: Set<string> = new Set()
): Val {
  const visitId = `${activeSheet.id}!${cellKey.toUpperCase()}`;
  if (visited.has(visitId)) return '#CYCLE!';
  const raw = activeSheet.cells[cellKey.toUpperCase()] ?? '';
  if (typeof raw !== 'string') return raw;
  const trimmed = raw.trim();
  if (!trimmed.startsWith('=')) {
    if (trimmed === '') return '';
    if (trimmed.toUpperCase() === 'TRUE') return true;
    if (trimmed.toUpperCase() === 'FALSE') return false;
    if (/^-?\d+(\.\d+)?$/.test(trimmed)) return Number(trimmed);
    return raw;
  }

  visited.add(visitId);
  const expr = trimmed.slice(1).trim();

  const resolveSheetAndRef = (token: string): { sheet: SheetTabData; ref: string } => {
    const bangIdx = token.indexOf('!');
    if (bangIdx !== -1) {
      const sName = token.slice(0, bangIdx).replace(/^'|'$/g, '').trim();
      const targetRef = token.slice(bangIdx + 1).trim();
      const found = allSheets.find((s) => s.name.toLowerCase() === sName.toLowerCase());
      return { sheet: found || activeSheet, ref: targetRef };
    }
    return { sheet: activeSheet, ref: token.trim() };
  };

  const getRefValue = (token: string): Val => {
    const { sheet, ref } = resolveSheetAndRef(token);
    const parsed = parseCellRef(ref);
    if (!parsed) return '#REF!';
    const key = makeCellKey(parsed.row, parsed.col);
    return evaluateSheetCell(key, sheet, allSheets, new Set(visited));
  };

  const getRangeValues = (arg: string): Val[] => {
    const trimmedArg = arg.trim();
    const { sheet, ref } = resolveSheetAndRef(trimmedArg);
    if (ref.includes(':')) {
      return expandRange(ref).map((p) =>
        evaluateSheetCell(makeCellKey(p.row, p.col), sheet, allSheets, new Set(visited))
      );
    }
    if (/^\$?[A-Za-z]+\$?\d+$/.test(ref)) {
      return [getRefValue(trimmedArg)];
    }
    return [evalExpr(trimmedArg)];
  };

  const getRangeMatrix = (arg: string): Val[][] => {
    const { sheet, ref } = resolveSheetAndRef(arg.trim());
    return expandRangeMatrix(ref).map((row) =>
      row.map((p) => evaluateSheetCell(makeCellKey(p.row, p.col), sheet, allSheets, new Set(visited)))
    );
  };

  const evalFunction = (fnName: string, rawArgs: string): Val => {
    const name = fnName.toUpperCase();
    const args = splitTopLevelArgs(rawArgs);

    switch (name) {
      case 'SUM': {
        const vals = args.flatMap(getRangeValues);
        return vals.reduce<number>((acc, v) => acc + (isNumericVal(v) ? toNum(v) : 0), 0);
      }
      case 'AVERAGE':
      case 'AVG': {
        const nums = args.flatMap(getRangeValues).filter(isNumericVal).map(toNum);
        return nums.length ? nums.reduce((a, b) => a + b, 0) / nums.length : '#DIV/0!';
      }
      case 'COUNT': {
        return args.flatMap(getRangeValues).filter(isNumericVal).length;
      }
      case 'COUNTA': {
        return args.flatMap(getRangeValues).filter((v) => String(v).trim() !== '').length;
      }
      case 'MAX': {
        const nums = args.flatMap(getRangeValues).filter(isNumericVal).map(toNum);
        return nums.length ? Math.max(...nums) : 0;
      }
      case 'MIN': {
        const nums = args.flatMap(getRangeValues).filter(isNumericVal).map(toNum);
        return nums.length ? Math.min(...nums) : 0;
      }
      case 'ROUND': {
        const n = toNum(evalExpr(args[0] || '0'));
        const digits = Math.max(0, Math.min(10, Math.round(toNum(evalExpr(args[1] || '0')))));
        const factor = Math.pow(10, digits);
        return Math.round(n * factor) / factor;
      }
      case 'ABS':
        return Math.abs(toNum(evalExpr(args[0] || '0')));
      case 'SQRT': {
        const n = toNum(evalExpr(args[0] || '0'));
        return n < 0 ? '#NUM!' : Math.sqrt(n);
      }
      case 'IF': {
        const cond = toBool(evalExpr(args[0] || 'FALSE'));
        return cond ? evalExpr(args[1] ?? 'TRUE') : evalExpr(args[2] ?? 'FALSE');
      }
      case 'IFERROR': {
        const val = evalExpr(args[0] || '');
        if (typeof val === 'string' && val.startsWith('#') && val.endsWith('!')) {
          return evalExpr(args[1] ?? '');
        }
        return val;
      }
      case 'AND':
        return args.every((a) => toBool(evalExpr(a)));
      case 'OR':
        return args.some((a) => toBool(evalExpr(a)));
      case 'NOT':
        return !toBool(evalExpr(args[0] || 'FALSE'));
      case 'VLOOKUP': {
        if (args.length < 3) return '#VALUE!';
        const lookupVal = evalExpr(args[0]);
        const matrix = getRangeMatrix(args[1]);
        const colIdx = Math.floor(toNum(evalExpr(args[2]))) - 1;
        const exact = args[3] ? !toBool(evalExpr(args[3])) : true;
        if (colIdx < 0) return '#REF!';
        for (const row of matrix) {
          if (row.length === 0) continue;
          const key = row[0];
          if (String(key).toLowerCase() === String(lookupVal).toLowerCase()) {
            return row[colIdx] ?? '';
          }
          if (!exact && isNumericVal(key) && isNumericVal(lookupVal) && toNum(key) <= toNum(lookupVal)) {
            continue;
          }
        }
        if (!exact && isNumericVal(lookupVal)) {
          let best: Val[] | null = null;
          for (const row of matrix) {
            if (isNumericVal(row[0]) && toNum(row[0]) <= toNum(lookupVal)) {
              best = row;
            }
          }
          if (best) return best[colIdx] ?? '';
        }
        return '#N/A';
      }
      case 'XLOOKUP': {
        if (args.length < 3) return '#VALUE!';
        const lookupVal = evalExpr(args[0]);
        const lookupArr = getRangeValues(args[1]);
        const returnArr = getRangeValues(args[2]);
        const notFound = args[3] !== undefined ? evalExpr(args[3]) : '#N/A';
        const idx = lookupArr.findIndex(
          (v) => String(v).trim().toLowerCase() === String(lookupVal).trim().toLowerCase()
        );
        return idx >= 0 ? returnArr[idx] ?? '' : notFound;
      }
      case 'SUMIF': {
        if (args.length < 2) return '#VALUE!';
        const rangeVals = getRangeValues(args[0]);
        const crit = evalExpr(args[1]);
        const sumVals = args[2] ? getRangeValues(args[2]) : rangeVals;
        let total = 0;
        rangeVals.forEach((v, i) => {
          if (matchCriteria(v, crit) && isNumericVal(sumVals[i])) {
            total += toNum(sumVals[i]);
          }
        });
        return total;
      }
      case 'COUNTIF': {
        if (args.length < 2) return '#VALUE!';
        const rangeVals = getRangeValues(args[0]);
        const crit = evalExpr(args[1]);
        return rangeVals.filter((v) => matchCriteria(v, crit)).length;
      }
      case 'CONCAT':
      case 'CONCATENATE':
        return args.map((a) => String(evalExpr(a))).join('');
      case 'UPPER':
        return String(evalExpr(args[0] || '')).toUpperCase();
      case 'LOWER':
        return String(evalExpr(args[0] || '')).toLowerCase();
      case 'LEN':
        return String(evalExpr(args[0] || '')).length;
      case 'TODAY':
        return new Date().toISOString().slice(0, 10);
      default:
        return '#NAME?';
    }
  };

  // Safe recursive-descent expression parser (no eval)
  const evalExpr = (input: string): Val => {
    const s = input.trim();
    if (!s) return '';

    // Tokenize
    type Tok =
      | { t: 'num'; v: number }
      | { t: 'str'; v: string }
      | { t: 'op'; v: string }
      | { t: 'id'; v: string }
      | { t: 'fn'; v: string; args: string }
      | { t: 'lp' }
      | { t: 'rp' };

    const tokens: Tok[] = [];
    let i = 0;
    while (i < s.length) {
      const ch = s[i];
      if (/\s/.test(ch)) {
        i++;
        continue;
      }
      if (ch === '"') {
        let j = i + 1;
        let str = '';
        while (j < s.length && s[j] !== '"') {
          str += s[j];
          j++;
        }
        tokens.push({ t: 'str', v: str });
        i = j + 1;
        continue;
      }
      if (ch === '(') {
        tokens.push({ t: 'lp' });
        i++;
        continue;
      }
      if (ch === ')') {
        tokens.push({ t: 'rp' });
        i++;
        continue;
      }
      const twoOp = s.slice(i, i + 2);
      if (['>=', '<=', '<>', '=='].includes(twoOp)) {
        tokens.push({ t: 'op', v: twoOp });
        i += 2;
        continue;
      }
      if (['+', '-', '*', '/', '^', '=', '<', '>', '&'].includes(ch)) {
        tokens.push({ t: 'op', v: ch });
        i++;
        continue;
      }
      if (/\d/.test(ch) || (ch === '.' && /\d/.test(s[i + 1] || ''))) {
        let j = i;
        while (j < s.length && /[\d.]/.test(s[j])) j++;
        let num = Number(s.slice(i, j));
        if (s[j] === '%') {
          num /= 100;
          j++;
        }
        tokens.push({ t: 'num', v: num });
        i = j;
        continue;
      }
      // Identifiers, function calls, cell refs, sheet refs
      let j = i;
      while (j < s.length && /[A-Za-z0-9_$!':.]/.test(s[j])) j++;
      const ident = s.slice(i, j);
      if (!ident) {
        return '#ERROR!';
      }
      let k = j;
      while (k < s.length && /\s/.test(s[k])) k++;
      if (s[k] === '(' && /^[A-Za-z_][A-Za-z0-9_]*$/.test(ident)) {
        let depth = 1;
        let m = k + 1;
        let inQ = false;
        while (m < s.length && depth > 0) {
          if (s[m] === '"') inQ = !inQ;
          else if (!inQ && s[m] === '(') depth++;
          else if (!inQ && s[m] === ')') depth--;
          m++;
        }
        const argsRaw = s.slice(k + 1, m - 1);
        tokens.push({ t: 'fn', v: ident, args: argsRaw });
        i = m;
        continue;
      }
      tokens.push({ t: 'id', v: ident });
      i = j;
    }

    let pos = 0;
    const peek = () => tokens[pos];
    const consume = () => tokens[pos++];
    const peekOp = (): string | null => {
      const tok = tokens[pos];
      return tok && tok.t === 'op' ? tok.v : null;
    };

    const parseComparison = (): Val => {
      let left = parseConcat();
      while (true) {
        const op = peekOp();
        if (!op || !['=', '<', '>', '<=', '>=', '<>', '=='].includes(op)) break;
        consume();
        const right = parseConcat();
        const bothNum = isNumericVal(left) && isNumericVal(right);
        const lNum = toNum(left);
        const rNum = toNum(right);
        if (op === '=' || op === '==') left = bothNum ? lNum === rNum : String(left).toLowerCase() === String(right).toLowerCase();
        else if (op === '<>') left = bothNum ? lNum !== rNum : String(left).toLowerCase() !== String(right).toLowerCase();
        else if (op === '>') left = bothNum ? lNum > rNum : String(left) > String(right);
        else if (op === '<') left = bothNum ? lNum < rNum : String(left) < String(right);
        else if (op === '>=') left = bothNum ? lNum >= rNum : String(left) >= String(right);
        else if (op === '<=') left = bothNum ? lNum <= rNum : String(left) <= String(right);
      }
      return left;
    };

    const parseConcat = (): Val => {
      let left = parseAddSub();
      while (peekOp() === '&') {
        consume();
        const right = parseAddSub();
        left = String(left) + String(right);
      }
      return left;
    };

    const parseAddSub = (): Val => {
      let left = parseMulDiv();
      while (true) {
        const op = peekOp();
        if (op !== '+' && op !== '-') break;
        consume();
        const right = parseMulDiv();
        left = op === '+' ? toNum(left) + toNum(right) : toNum(left) - toNum(right);
      }
      return left;
    };

    const parseMulDiv = (): Val => {
      let left = parsePower();
      while (true) {
        const op = peekOp();
        if (op !== '*' && op !== '/') break;
        consume();
        const right = parsePower();
        if (op === '*') left = toNum(left) * toNum(right);
        else {
          const d = toNum(right);
          left = d === 0 ? '#DIV/0!' : toNum(left) / d;
        }
      }
      return left;
    };

    const parsePower = (): Val => {
      let left = parseUnary();
      while (peekOp() === '^') {
        consume();
        const right = parseUnary();
        left = Math.pow(toNum(left), toNum(right));
      }
      return left;
    };

    const parseUnary = (): Val => {
      const op = peekOp();
      if (op === '-') {
        consume();
        return -toNum(parseUnary());
      }
      if (op === '+') {
        consume();
        return toNum(parseUnary());
      }
      return parsePrimary();
    };

    const parsePrimary = (): Val => {
      const tok = peek();
      if (!tok) return '';
      if (tok.t === 'num') {
        consume();
        return tok.v;
      }
      if (tok.t === 'str') {
        consume();
        return tok.v;
      }
      if (tok.t === 'fn') {
        consume();
        return evalFunction(tok.v, tok.args);
      }
      if (tok.t === 'lp') {
        consume();
        const val = parseComparison();
        if (peek()?.t === 'rp') consume();
        return val;
      }
      if (tok.t === 'id') {
        consume();
        const upper = tok.v.toUpperCase();
        if (upper === 'TRUE') return true;
        if (upper === 'FALSE') return false;
        if (tok.v.includes('!') || /^\$?[A-Za-z]+\$?\d+$/.test(tok.v)) {
          return getRefValue(tok.v);
        }
        return tok.v;
      }
      consume();
      return '#ERROR!';
    };

    return parseComparison();
  };

  try {
    return evalExpr(expr);
  } catch {
    return '#ERROR!';
  }
}

export function formatCellValue(val: Val, style?: CellStyle): string {
  if (val === '' || val === undefined || val === null) return '';
  if (typeof val === 'boolean') return val ? 'TRUE' : 'FALSE';
  if (typeof val === 'string' && val.startsWith('#') && val.endsWith('!')) return val;
  if (style?.format === 'currency' && isNumericVal(val)) {
    return new Intl.NumberFormat('en-US', { style: 'currency', currency: 'USD' }).format(toNum(val));
  }
  if (style?.format === 'percent' && isNumericVal(val)) {
    return `${(toNum(val) * 100).toFixed(1)}%`;
  }
  if (style?.format === 'number' && isNumericVal(val)) {
    return new Intl.NumberFormat('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 }).format(toNum(val));
  }
  if (style?.format === 'date' && typeof val === 'string') {
    const d = new Date(val);
    if (!Number.isNaN(d.getTime())) return d.toLocaleDateString();
  }
  if (typeof val === 'number') {
    return Number.isInteger(val) ? String(val) : String(Number(val.toFixed(4)));
  }
  return String(val);
}
