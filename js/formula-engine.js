/**
 * formula-engine.js — Motor real de cálculo do Excel em Português (Brasil)
 * Suporta colunas A–Z, linhas 1–50, separador ponto e vírgula (;), intervalos (:),
 * números PT-BR (52.367,88), operadores (+, -, *, /, ^, %, &) e funções:
 * SOMA, MÉDIA, MÁXIMO, MÍNIMO, SE, CONT.SE, CONT.NÚM.
 */

export function colIndexToLetter(index) {
  let n = index;
  let out = '';
  while (n >= 0) {
    out = String.fromCharCode((n % 26) + 65) + out;
    n = Math.floor(n / 26) - 1;
  }
  return out;
}

export function colLetterToIndex(letter) {
  const up = String(letter).toUpperCase();
  let idx = 0;
  for (let i = 0; i < up.length; i++) {
    idx = idx * 26 + (up.charCodeAt(i) - 64);
  }
  return idx - 1;
}

export function parseCellRef(ref) {
  const m = /^\$?([A-Z]+)\$?(\d+)$/i.exec(String(ref ?? '').trim());
  if (!m) return null;
  const colLetter = m[1].toUpperCase();
  const row = parseInt(m[2], 10);
  const col = colLetterToIndex(colLetter);
  if (col < 0 || col > 25 || row < 1 || row > 50) return null;
  return { col, row, colLetter, id: `${colLetter}${row}` };
}

export function expandRange(rangeStr) {
  const parts = String(rangeStr).split(':');
  if (parts.length !== 2) return [];
  const a = parseCellRef(parts[0]);
  const b = parseCellRef(parts[1]);
  if (!a || !b) return [];
  const minC = Math.min(a.col, b.col);
  const maxC = Math.max(a.col, b.col);
  const minR = Math.min(a.row, b.row);
  const maxR = Math.max(a.row, b.row);
  const out = [];
  for (let r = minR; r <= maxR; r++) {
    for (let c = minC; c <= maxC; c++) {
      out.push(`${colIndexToLetter(c)}${r}`);
    }
  }
  return out;
}

export function normalizeName(str) {
  return String(str ?? '')
    .trim()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toUpperCase();
}

/** Faz parse de número PT-BR ("52.367,88", "R$ 1.200,50", "15%") ou número JS */
export function parsePtBrNumber(val) {
  if (typeof val === 'number') return Number.isFinite(val) ? val : NaN;
  const s = String(val ?? '').trim();
  if (!s || s.includes('/')) return NaN; // datas como 12/03/2013 ficam como texto
  let cleaned = s.replace(/^R\$\s*/i, '').replace(/\s+/g, '');
  if (cleaned.includes(',') && cleaned.includes('.')) {
    cleaned = cleaned.replace(/\./g, '').replace(',', '.');
  } else if (cleaned.includes(',')) {
    cleaned = cleaned.replace(',', '.');
  } else if (/^-?\d{1,3}(\.\d{3})+$/.test(cleaned)) {
    // Ex.: "52.367" com ponto de milhar
    cleaned = cleaned.replace(/\./g, '');
  }
  if (!/^-?\d+(\.\d+)?%?$/.test(cleaned)) return NaN;
  if (cleaned.endsWith('%')) {
    return parseFloat(cleaned.slice(0, -1)) / 100;
  }
  return parseFloat(cleaned);
}

/** Formata número no padrão brasileiro */
export function formatPtBrNumber(num, { currency = false, decimals = null } = {}) {
  if (typeof num !== 'number' || !Number.isFinite(num)) return String(num ?? '');
  const opts = {
    minimumFractionDigits: currency ? 2 : (decimals !== null ? decimals : (Number.isInteger(num) ? 0 : 2)),
    maximumFractionDigits: currency ? 2 : (decimals !== null ? decimals : 4)
  };
  const formatted = num.toLocaleString('pt-BR', opts);
  return currency ? `R$ ${formatted}` : formatted;
}

/**
 * Avalia o valor exibível de uma célula (calculando fórmulas com proteção circular).
 * Retorna { ok, value, isFormula, error }
 */
export function evaluateCell(cellId, sheet, visited = new Set()) {
  const raw = sheet?.cells?.[cellId];
  if (raw === undefined || raw === null || raw === '') {
    return { ok: true, value: '', isFormula: false };
  }
  const str = String(raw);
  if (!str.trim().startsWith('=')) {
    return { ok: true, value: raw, isFormula: false };
  }
  if (visited.has(cellId)) {
    return { ok: false, value: '#REF!', error: '#REF!', isFormula: true };
  }
  const nextVisited = new Set(visited);
  nextVisited.add(cellId);
  const res = evaluateFormula(str, sheet, nextVisited);
  return { ...res, isFormula: true };
}

/**
 * Avalia uma string de fórmula PT-BR (ex.: "=SOMA(C2:C12)", "=SE(C2>1000;\"Alto\";\"Normal\")")
 */
export function evaluateFormula(rawFormula, sheet, visited = new Set()) {
  const trimmed = String(rawFormula ?? '').trim();
  if (!trimmed.startsWith('=')) {
    return { ok: true, value: trimmed };
  }
  const expr = trimmed.slice(1).trim();
  if (!expr) return { ok: false, value: '#VALOR!', error: '#VALOR!' };

  try {
    const tokens = tokenize(expr);
    let pos = 0;
    const peek = () => tokens[pos];
    const consume = () => tokens[pos++];

    const resolveRef = (refId) => {
      const ev = evaluateCell(refId, sheet, visited);
      if (!ev.ok) throw new Error(ev.error || '#REF!');
      if (ev.value === '') return 0;
      const n = parsePtBrNumber(ev.value);
      return Number.isNaN(n) ? String(ev.value) : n;
    };

    const parseComparison = () => {
      let left = parseConcat();
      while (peek() && peek().type === 'COMP') {
        const op = consume().value;
        const right = parseConcat();
        if (op === '=') left = left == right;
        else if (op === '<>') left = left != right;
        else if (op === '>') left = Number(left) > Number(right);
        else if (op === '<') left = Number(left) < Number(right);
        else if (op === '>=') left = Number(left) >= Number(right);
        else if (op === '<=') left = Number(left) <= Number(right);
      }
      return left;
    };

    const parseConcat = () => {
      let left = parseAddSub();
      while (peek() && peek().type === 'OP' && peek().value === '&') {
        consume();
        const right = parseAddSub();
        left = String(left ?? '') + String(right ?? '');
      }
      return left;
    };

    const parseAddSub = () => {
      let left = parseMulDiv();
      while (peek() && peek().type === 'OP' && (peek().value === '+' || peek().value === '-')) {
        const op = consume().value;
        const right = parseMulDiv();
        left = op === '+' ? Number(left) + Number(right) : Number(left) - Number(right);
      }
      return left;
    };

    const parseMulDiv = () => {
      let left = parsePow();
      while (peek() && peek().type === 'OP' && (peek().value === '*' || peek().value === '/')) {
        const op = consume().value;
        const right = parsePow();
        if (op === '/') {
          if (Number(right) === 0) throw new Error('#DIV/0!');
          left = Number(left) / Number(right);
        } else {
          left = Number(left) * Number(right);
        }
      }
      return left;
    };

    const parsePow = () => {
      let left = parseUnary();
      while (peek() && peek().type === 'OP' && peek().value === '^') {
        consume();
        const right = parseUnary();
        left = Math.pow(Number(left), Number(right));
      }
      return left;
    };

    const parseUnary = () => {
      if (peek() && peek().type === 'OP' && (peek().value === '+' || peek().value === '-')) {
        const op = consume().value;
        const v = parsePostfix();
        return op === '-' ? -Number(v) : Number(v);
      }
      return parsePostfix();
    };

    const parsePostfix = () => {
      let v = parsePrimary();
      while (peek() && peek().type === 'PERCENT') {
        consume();
        v = Number(v) / 100;
      }
      return v;
    };

    const parsePrimary = () => {
      const tok = peek();
      if (!tok) throw new Error('#VALOR!');

      if (tok.type === 'NUMBER' || tok.type === 'STRING') {
        consume();
        return tok.value;
      }

      if (tok.type === 'LPAREN') {
        consume();
        const val = parseComparison();
        if (!peek() || peek().type !== 'RPAREN') throw new Error('#VALOR!');
        consume();
        return val;
      }

      if (tok.type === 'FUNC') {
        const fnName = normalizeName(consume().value);
        if (!peek() || peek().type !== 'LPAREN') throw new Error('#VALOR!');
        consume();
        const args = [];
        if (peek() && peek().type !== 'RPAREN') {
          while (true) {
            if (peek() && peek().type === 'RANGE') {
              const rangeTok = consume();
              const refs = expandRange(rangeTok.value);
              args.push({ isRange: true, values: refs.map(resolveRef) });
            } else {
              args.push({ isRange: false, value: parseComparison() });
            }
            if (peek() && peek().type === 'SEMI') {
              consume();
            } else {
              break;
            }
          }
        }
        if (!peek() || peek().type !== 'RPAREN') throw new Error('#VALOR!');
        consume();
        return runPtBrFunction(fnName, args);
      }

      if (tok.type === 'CELL') {
        consume();
        return resolveRef(tok.value);
      }

      throw new Error('#NOME?');
    };

    const value = parseComparison();
    if (pos < tokens.length) {
      return { ok: false, value: '#VALOR!', error: '#VALOR!' };
    }
    return { ok: true, value };
  } catch (err) {
    const code = err?.message?.startsWith('#') ? err.message : '#VALOR!';
    return { ok: false, value: code, error: code };
  }
}

function tokenize(expr) {
  const tokens = [];
  let i = 0;

  while (i < expr.length) {
    const ch = expr[i];
    if (/\s/.test(ch)) {
      i++;
      continue;
    }

    if (ch === '"') {
      let str = '';
      i++;
      while (i < expr.length && expr[i] !== '"') str += expr[i++];
      if (expr[i] !== '"') throw new Error('#VALOR!');
      i++;
      tokens.push({ type: 'STRING', value: str });
      continue;
    }

    const two = expr.slice(i, i + 2);
    if (two === '>=' || two === '<=' || two === '<>') {
      tokens.push({ type: 'COMP', value: two });
      i += 2;
      continue;
    }
    if (ch === '=' || ch === '>' || ch === '<') {
      tokens.push({ type: 'COMP', value: ch });
      i++;
      continue;
    }
    if (ch === ';') {
      tokens.push({ type: 'SEMI', value: ';' });
      i++;
      continue;
    }
    if (ch === '(') {
      tokens.push({ type: 'LPAREN', value: '(' });
      i++;
      continue;
    }
    if (ch === ')') {
      tokens.push({ type: 'RPAREN', value: ')' });
      i++;
      continue;
    }
    if (ch === '%') {
      tokens.push({ type: 'PERCENT', value: '%' });
      i++;
      continue;
    }
    if ('+-*/^&'.includes(ch)) {
      tokens.push({ type: 'OP', value: ch });
      i++;
      continue;
    }

    if (/\d/.test(ch)) {
      let numStr = '';
      while (i < expr.length && /[\d.,]/.test(expr[i])) {
        numStr += expr[i++];
      }
      const n = parsePtBrNumber(numStr);
      if (Number.isNaN(n)) throw new Error('#VALOR!');
      tokens.push({ type: 'NUMBER', value: n });
      continue;
    }

    if (/[A-Za-zÀ-ÿ$]/.test(ch)) {
      const rest = expr.slice(i);
      const rangeMatch = /^(\$?[A-Z]+\$?\d+\s*:\s*\$?[A-Z]+\$?\d+)/i.exec(rest);
      if (rangeMatch) {
        tokens.push({ type: 'RANGE', value: rangeMatch[1].replace(/\s+/g, '').toUpperCase() });
        i += rangeMatch[1].length;
        continue;
      }
      const fnMatch = /^([A-Za-zÀ-ÿ][A-Za-zÀ-ÿ0-9.]*)\s*(?=\()/i.exec(rest);
      if (fnMatch) {
        tokens.push({ type: 'FUNC', value: fnMatch[1] });
        i += fnMatch[1].length;
        continue;
      }
      const cellMatch = /^(\$?[A-Z]+\$?\d+)/i.exec(rest);
      if (cellMatch) {
        tokens.push({ type: 'CELL', value: cellMatch[1].replace(/\$/g, '').toUpperCase() });
        i += cellMatch[1].length;
        continue;
      }
      throw new Error('#NOME?');
    }

    throw new Error('#VALOR!');
  }

  return tokens;
}

function collectNumbers(args) {
  const nums = [];
  for (const arg of args) {
    const items = arg.isRange ? arg.values : [arg.value];
    for (const v of items) {
      const n = typeof v === 'number' ? v : parsePtBrNumber(v);
      if (!Number.isNaN(n)) nums.push(n);
    }
  }
  return nums;
}

function runPtBrFunction(fnName, args) {
  switch (fnName) {
    case 'SOMA':
      return collectNumbers(args).reduce((a, b) => a + b, 0);
    case 'MEDIA': {
      const nums = collectNumbers(args);
      if (!nums.length) throw new Error('#DIV/0!');
      return nums.reduce((a, b) => a + b, 0) / nums.length;
    }
    case 'MAXIMO': {
      const nums = collectNumbers(args);
      return nums.length ? Math.max(...nums) : 0;
    }
    case 'MINIMO': {
      const nums = collectNumbers(args);
      return nums.length ? Math.min(...nums) : 0;
    }
    case 'CONT.NUM':
      return collectNumbers(args).length;
    case 'SE': {
      if (args.length < 2) throw new Error('#VALOR!');
      const cond = Boolean(args[0].value);
      return cond ? args[1].value : (args[2] ? args[2].value : false);
    }
    case 'CONT.SE': {
      if (args.length < 2 || !args[0].isRange) throw new Error('#VALOR!');
      const crit = String(args[1].value ?? '').trim();
      // Suporta critérios simples (ex.: "Nordeste", ">1000", "<=50")
      const opMatch = /^(>=|<=|<>|>|<|=)\s*(.+)$/.exec(crit);
      return args[0].values.filter((v) => {
        if (opMatch) {
          const [, op, rhsRaw] = opMatch;
          const lhs = parsePtBrNumber(v);
          const rhs = parsePtBrNumber(rhsRaw);
          if (Number.isNaN(lhs) || Number.isNaN(rhs)) return false;
          if (op === '>') return lhs > rhs;
          if (op === '<') return lhs < rhs;
          if (op === '>=') return lhs >= rhs;
          if (op === '<=') return lhs <= rhs;
          if (op === '<>') return lhs !== rhs;
          return lhs === rhs;
        }
        return normalizeName(v) === normalizeName(crit);
      }).length;
    }
    default:
      throw new Error('#NOME?');
  }
}
