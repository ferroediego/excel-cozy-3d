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

export function parseCellRef(ref, maxRow = 10000) {
  const m = /^\$?([A-Z]+)\$?(\d+)$/i.exec(String(ref ?? '').trim());
  if (!m) return null;
  const colLetter = m[1].toUpperCase();
  const row = parseInt(m[2], 10);
  const col = colLetterToIndex(colLetter);
  if (col < 0 || col > 25 || row < 1 || row > maxRow) return null;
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
  let raw = sheet?.cells?.[cellId];
  if (raw === undefined && typeof sheet?._getCellRaw === 'function') {
    raw = sheet._getCellRaw(cellId);
  }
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

/** Resolve uma referência estruturada de tabela (ex.: ResumoCidades, ResumoCidades[Jan], ResumoCidades[Jan]:ResumoCidades[Dez]) em lista de cellIds */
export function resolveTableReference(refStr, sheet) {
  const tables = sheet?.tables;
  if (!Array.isArray(tables) || tables.length === 0) return null;

  const s = String(refStr ?? '').trim();
  // Caso 1: Tabela[ColA]:Tabela[ColB]
  const dualCol = /^([A-Za-zÀ-ÿ_][A-Za-zÀ-ÿ0-9_.]*)\[\s*([^\]]+)\s*\]\s*:\s*([A-Za-zÀ-ÿ_][A-Za-zÀ-ÿ0-9_.]*)\[\s*([^\]]+)\s*\]$/i.exec(s);
  // Caso 2: Tabela[[ColA]:[ColB]]
  const nestedDual = /^([A-Za-zÀ-ÿ_][A-Za-zÀ-ÿ0-9_.]*)\[\s*\[([^\]]+)\]\s*:\s*\[([^\]]+)\]\s*\]$/i.exec(s);
  // Caso 3: Tabela[Col] ou Tabela[#Dados]
  const singleCol = /^([A-Za-zÀ-ÿ_][A-Za-zÀ-ÿ0-9_.]*)\[\s*([^\]]+)\s*\]$/i.exec(s);
  // Caso 4: Tabela inteira (ex.: ResumoCidades)
  const wholeTbl = /^([A-Za-zÀ-ÿ_][A-Za-zÀ-ÿ0-9_.]*)$/i.exec(s);

  const findTable = (name) => {
    const target = normalizeName(name);
    return tables.find((t) => normalizeName(t.name) === target) || null;
  };

  const getBounds = (tbl) => {
    const parts = String(tbl.range || '').split(':');
    if (parts.length !== 2) return null;
    const a = parseCellRef(parts[0]);
    const b = parseCellRef(parts[1]);
    if (!a || !b) return null;
    return {
      minC: Math.min(a.col, b.col),
      maxC: Math.max(a.col, b.col),
      minR: Math.min(a.row, b.row),
      maxR: Math.max(a.row, b.row)
    };
  };

  const findHeaderCol = (bounds, colLabel) => {
    const target = normalizeName(colLabel);
    for (let c = bounds.minC; c <= bounds.maxC; c++) {
      const hdr = sheet.cells?.[`${colIndexToLetter(c)}${bounds.minR}`];
      if (normalizeName(hdr) === target) return c;
    }
    return -1;
  };

  const collectRect = (minC, maxC, minR, maxR) => {
    const out = [];
    for (let r = minR; r <= maxR; r++) {
      for (let c = minC; c <= maxC; c++) {
        out.push(`${colIndexToLetter(c)}${r}`);
      }
    }
    return out;
  };

  if (dualCol) {
    const tbl = findTable(dualCol[1]);
    if (!tbl) return null;
    const b = getBounds(tbl);
    if (!b) return null;
    const c1 = findHeaderCol(b, dualCol[2]);
    const c2 = findHeaderCol(b, dualCol[4]);
    if (c1 < 0 || c2 < 0) return null;
    const dataStart = Math.min(b.maxR, b.minR + 1);
    return collectRect(Math.min(c1, c2), Math.max(c1, c2), dataStart, b.maxR);
  }

  if (nestedDual) {
    const tbl = findTable(nestedDual[1]);
    if (!tbl) return null;
    const b = getBounds(tbl);
    if (!b) return null;
    const c1 = findHeaderCol(b, nestedDual[2]);
    const c2 = findHeaderCol(b, nestedDual[3]);
    if (c1 < 0 || c2 < 0) return null;
    const dataStart = Math.min(b.maxR, b.minR + 1);
    return collectRect(Math.min(c1, c2), Math.max(c1, c2), dataStart, b.maxR);
  }

  if (singleCol) {
    const tbl = findTable(singleCol[1]);
    if (!tbl) return null;
    const b = getBounds(tbl);
    if (!b) return null;
    const spec = normalizeName(singleCol[2]);
    if (spec === '#DADOS' || spec === '#DATA') {
      const dataStart = Math.min(b.maxR, b.minR + 1);
      return collectRect(b.minC, b.maxC, dataStart, b.maxR);
    }
    if (spec === '#TUDO' || spec === '#ALL') {
      return collectRect(b.minC, b.maxC, b.minR, b.maxR);
    }
    const cIdx = findHeaderCol(b, singleCol[2]);
    if (cIdx < 0) return null;
    const dataStart = Math.min(b.maxR, b.minR + 1);
    return collectRect(cIdx, cIdx, dataStart, b.maxR);
  }

  if (wholeTbl) {
    const tbl = findTable(wholeTbl[1]);
    if (!tbl) return null;
    const b = getBounds(tbl);
    if (!b) return null;
    const dataStart = Math.min(b.maxR, b.minR + 1);
    return collectRect(b.minC, b.maxC, dataStart, b.maxR);
  }

  return null;
}

/** Desloca referências relativas de uma fórmula para AutoFill (respeitando cifrão $) */
export function shiftFormula(rawFormula, dCol = 0, dRow = 0) {
  const str = String(rawFormula ?? '');
  if (!str.trim().startsWith('=')) return str;
  // Evita alterar strings entre aspas
  let out = '';
  let i = 0;
  let inQuotes = false;
  while (i < str.length) {
    const ch = str[i];
    if (ch === '"') {
      inQuotes = !inQuotes;
      out += ch;
      i++;
      continue;
    }
    if (!inQuotes && /[A-Za-z$]/.test(ch)) {
      const rest = str.slice(i);
      const m = /^(\$?)([A-Z]{1,2})(\$?)(\d+)(?![A-Za-z0-9_(.\[])/i.exec(rest);
      if (m) {
        const prev = i > 0 ? str[i - 1] : '';
        if (!/[A-Za-z0-9_.]/.test(prev)) {
          const parsed = parseCellRef(`${m[2]}${m[4]}`);
          if (parsed) {
            const nextC = m[1] ? parsed.col : Math.max(0, Math.min(25, parsed.col + dCol));
            const nextR = m[3] ? parsed.row : Math.max(1, Math.min(10000, parsed.row + dRow));
            out += `${m[1]}${colIndexToLetter(nextC)}${m[3]}${nextR}`;
            i += m[0].length;
            continue;
          }
        }
      }
    }
    out += ch;
    i++;
  }
  return out;
}

/**
 * Avalia uma string de fórmula PT-BR (ex.: "=SOMA(C2:C12)", "=SOMA(ResumoCidades)", "=SE(C2>1000;\"Alto\";\"Normal\")")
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

    const resolveRangeRef = (refId) => {
      const ev = evaluateCell(refId, sheet, visited);
      if (!ev.ok) throw new Error(ev.error || '#REF!');
      if (ev.value === '') return '';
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
              args.push({ isRange: true, values: refs.map(resolveRangeRef) });
            } else if (peek() && peek().type === 'TABLE_REF') {
              const tblTok = consume();
              const refs = resolveTableReference(tblTok.value, sheet);
              if (!refs) throw new Error('#NOME?');
              args.push({ isRange: true, values: refs.map(resolveRangeRef) });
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

      if (tok.type === 'TABLE_REF') {
        consume();
        const refs = resolveTableReference(tok.value, sheet);
        if (!refs || !refs.length) throw new Error('#NOME?');
        return resolveRef(refs[0]);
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

    if (/[A-Za-zÀ-ÿ_$]/.test(ch)) {
      const rest = expr.slice(i);
      const rangeMatch = /^(\$?[A-Z]+\$?\d+)\s*:\s*(\$?[A-Z]+\$?\d+)/i.exec(rest);
      if (rangeMatch && parseCellRef(rangeMatch[1]) && parseCellRef(rangeMatch[2])) {
        tokens.push({ type: 'RANGE', value: rangeMatch[0].replace(/\s+/g, '').toUpperCase() });
        i += rangeMatch[0].length;
        continue;
      }
      const fnMatch = /^([A-Za-zÀ-ÿ][A-Za-zÀ-ÿ0-9.]*)\s*(?=\()/i.exec(rest);
      if (fnMatch) {
        tokens.push({ type: 'FUNC', value: fnMatch[1] });
        i += fnMatch[1].length;
        continue;
      }
      const cellMatch = /^(\$?[A-Z]+\$?\d+)(?![A-Za-zÀ-ÿ0-9_.\[])/i.exec(rest);
      if (cellMatch && parseCellRef(cellMatch[1])) {
        tokens.push({ type: 'CELL', value: cellMatch[1].replace(/\$/g, '').toUpperCase() });
        i += cellMatch[1].length;
        continue;
      }
      // Referência estruturada de tabela (ex.: ResumoCidades, ResumoCidades[Jan], ResumoCidades[Jan]:ResumoCidades[Dez], ResumoCidades[[Jan]:[Dez]])
      const tblMatch = /^([A-Za-zÀ-ÿ_][A-Za-zÀ-ÿ0-9_.]*(?:\[\s*(?:\[[^\]]+\]\s*:\s*\[[^\]]+\]|[^\]]+)\s*\](?:\s*:\s*[A-Za-zÀ-ÿ_][A-Za-zÀ-ÿ0-9_.]*\[\s*[^\]]+\s*\])?)?)/.exec(rest);
      if (tblMatch) {
        tokens.push({ type: 'TABLE_REF', value: tblMatch[1] });
        i += tblMatch[1].length;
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
      if (v === '' || v === null || v === undefined) continue;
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
