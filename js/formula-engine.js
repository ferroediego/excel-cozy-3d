/**
 * formula-engine.js — Motor real de cálculo do Excel em Português (Brasil)
 * Suporta colunas A–Z, linhas 1–10000, referências entre abas (Produtos!$A$2:$D$9),
 * referências estruturadas de tabela, separador ponto e vírgula (;), intervalos (:),
 * números PT-BR (52.367,88), operadores (+, -, *, /, ^, %, &), literais VERDADEIRO/FALSO,
 * referência absoluta ($) com alternância F4 e funções:
 * SOMA, MÉDIA, MÁXIMO, MÍNIMO, SE, E, OU, PROCV, SOMASE, MÉDIASE,
 * CONT.SE, CONT.VALORES, CONT.NÚM, MAIOR, MENOR, ARRED, CONCATENAR, HOJE.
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

export function expandRangeWithMeta(rangeStr) {
  const parts = String(rangeStr).split(':');
  if (parts.length !== 2) return { refs: [], rows: 0, cols: 0 };
  const a = parseCellRef(parts[0]);
  const b = parseCellRef(parts[1]);
  if (!a || !b) return { refs: [], rows: 0, cols: 0 };
  const minC = Math.min(a.col, b.col);
  const maxC = Math.max(a.col, b.col);
  const minR = Math.min(a.row, b.row);
  const maxR = Math.max(a.row, b.row);
  const refs = [];
  for (let r = minR; r <= maxR; r++) {
    for (let c = minC; c <= maxC; c++) {
      refs.push(`${colIndexToLetter(c)}${r}`);
    }
  }
  return {
    refs,
    rows: maxR - minR + 1,
    cols: maxC - minC + 1
  };
}

export function expandRange(rangeStr) {
  return expandRangeWithMeta(rangeStr).refs;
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

function findSheetByName(rawSheetName, fallbackSheet, workbook) {
  const wb = workbook || fallbackSheet?._workbook || null;
  const cleaned = String(rawSheetName ?? '').trim().replace(/^'(.*)'$/, '$1');
  const norm = normalizeName(cleaned);
  if (fallbackSheet && normalizeName(fallbackSheet.name) === norm) return fallbackSheet;
  if (!wb || !Array.isArray(wb.sheets)) return null;
  return wb.sheets.find((s) => normalizeName(s.name) === norm) || null;
}

/**
 * Avalia o valor exibível de uma célula (calculando fórmulas com proteção circular).
 * Aceita workbook opcional para suportar referências entre abas (ex.: Produtos!$A$2:$D$9).
 * Retorna { ok, value, isFormula, error }
 */
export function evaluateCell(cellId, sheet, visited = new Set(), workbook = null) {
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
  const visitKey = `${sheet?.id || sheet?.name || 's'}!${cellId}`;
  if (visited.has(visitKey) || visited.has(cellId)) {
    return { ok: false, value: '#REF!', error: '#REF!', isFormula: true };
  }
  const nextVisited = new Set(visited);
  nextVisited.add(visitKey);
  const res = evaluateFormula(str, sheet, nextVisited, workbook || sheet?._workbook || null);
  return { ...res, isFormula: true };
}

function resolveTableReferenceWithMeta(refStr, sheet) {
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
    const refs = [];
    for (let r = minR; r <= maxR; r++) {
      for (let c = minC; c <= maxC; c++) {
        refs.push(`${colIndexToLetter(c)}${r}`);
      }
    }
    return { refs, rows: maxR - minR + 1, cols: maxC - minC + 1 };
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

/** Resolve uma referência estruturada de tabela em lista de cellIds */
export function resolveTableReference(refStr, sheet) {
  const res = resolveTableReferenceWithMeta(refStr, sheet);
  return res ? res.refs : null;
}

/**
 * Alterna a referência de célula no final do buffer (comportamento da tecla F4 do Excel):
 * G1 → $G$1 → G$1 → $G1 → G1
 */
export function toggleLastCellRefAbsolute(formulaStr) {
  const str = String(formulaStr ?? '');
  if (!str.trim().startsWith('=')) return str;
  const m = /(\$?)([A-Z]{1,2})(\$?)(\d+)$/i.exec(str);
  if (!m) return str;
  const startIdx = m.index;
  const prev = startIdx > 0 ? str[startIdx - 1] : '';
  if (/[A-Za-z0-9_.]/.test(prev)) return str;
  const parsed = parseCellRef(`${m[2]}${m[4]}`);
  if (!parsed) return str;

  const colAbs = Boolean(m[1]);
  const rowAbs = Boolean(m[3]);
  let nextColAbs = false;
  let nextRowAbs = false;
  if (!colAbs && !rowAbs) {
    nextColAbs = true;
    nextRowAbs = true;
  } else if (colAbs && rowAbs) {
    nextColAbs = false;
    nextRowAbs = true;
  } else if (!colAbs && rowAbs) {
    nextColAbs = true;
    nextRowAbs = false;
  } else {
    nextColAbs = false;
    nextRowAbs = false;
  }

  const nextToken = `${nextColAbs ? '$' : ''}${m[2].toUpperCase()}${nextRowAbs ? '$' : ''}${m[4]}`;
  return str.slice(0, startIdx) + nextToken;
}

/** Desloca referências relativas de uma fórmula para AutoFill (respeitando cifrão $ e prefixo de aba!) */
export function shiftFormula(rawFormula, dCol = 0, dRow = 0) {
  const str = String(rawFormula ?? '');
  if (!str.trim().startsWith('=')) return str;
  let out = '';
  let i = 0;
  let inQuotes = false;
  let inSheetQuotes = false;
  while (i < str.length) {
    const ch = str[i];
    if (ch === '"' && !inSheetQuotes) {
      inQuotes = !inQuotes;
      out += ch;
      i++;
      continue;
    }
    if (ch === "'" && !inQuotes) {
      inSheetQuotes = !inSheetQuotes;
      out += ch;
      i++;
      continue;
    }
    if (!inQuotes && !inSheetQuotes && /[A-Za-z$]/.test(ch)) {
      const rest = str.slice(i);
      const m = /^(\$?)([A-Z]{1,2})(\$?)(\d+)(?![A-Za-z0-9_(.\[!])/i.exec(rest);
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
 * Avalia uma string de fórmula PT-BR (ex.: "=PROCV(A2;Produtos!$A$2:$D$9;2;FALSO)", "=SOMASE(B2:B13;E2;C2:C13)")
 */
export function evaluateFormula(rawFormula, sheet, visited = new Set(), workbook = null) {
  const trimmed = String(rawFormula ?? '').trim();
  if (!trimmed.startsWith('=')) {
    return { ok: true, value: trimmed };
  }
  const expr = trimmed.slice(1).trim();
  if (!expr) return { ok: false, value: '#VALOR!', error: '#VALOR!' };

  const wb = workbook || sheet?._workbook || null;

  try {
    const tokens = tokenize(expr);
    let pos = 0;
    const peek = () => tokens[pos];
    const consume = () => tokens[pos++];

    const resolveRef = (refId, targetSheet = sheet) => {
      if (!targetSheet) throw new Error('#REF!');
      const ev = evaluateCell(refId, targetSheet, visited, wb);
      if (!ev.ok) throw new Error(ev.error || '#REF!');
      if (ev.value === '') return 0;
      if (typeof ev.value === 'boolean') return ev.value;
      const n = parsePtBrNumber(ev.value);
      return Number.isNaN(n) ? String(ev.value) : n;
    };

    const resolveRangeRef = (refId, targetSheet = sheet) => {
      if (!targetSheet) throw new Error('#REF!');
      const ev = evaluateCell(refId, targetSheet, visited, wb);
      if (!ev.ok) throw new Error(ev.error || '#REF!');
      if (ev.value === '') return '';
      if (typeof ev.value === 'boolean') return ev.value;
      const n = parsePtBrNumber(ev.value);
      return Number.isNaN(n) ? String(ev.value) : n;
    };

    const parseComparison = () => {
      let left = parseConcat();
      while (peek() && peek().type === 'COMP') {
        const op = consume().value;
        const right = parseConcat();
        if (op === '=' || op === '<>') {
          let eq = false;
          if (typeof left === 'boolean' && typeof right === 'boolean') {
            eq = left === right;
          } else {
            const nL = typeof left === 'number' ? left : parsePtBrNumber(left);
            const nR = typeof right === 'number' ? right : parsePtBrNumber(right);
            if (!Number.isNaN(nL) && !Number.isNaN(nR) && left !== '' && right !== '') {
              eq = Math.abs(nL - nR) < 1e-9;
            } else {
              eq = normalizeName(left) === normalizeName(right);
            }
          }
          left = op === '=' ? eq : !eq;
        } else if (op === '>') {
          left = Number(left) > Number(right);
        } else if (op === '<') {
          left = Number(left) < Number(right);
        } else if (op === '>=') {
          left = Number(left) >= Number(right);
        } else if (op === '<=') {
          left = Number(left) <= Number(right);
        }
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
        const nL = Number(left);
        const nR = Number(right);
        if (Number.isNaN(nL) || Number.isNaN(nR)) throw new Error('#VALOR!');
        left = op === '+' ? nL + nR : nL - nR;
      }
      return left;
    };

    const parseMulDiv = () => {
      let left = parsePow();
      while (peek() && peek().type === 'OP' && (peek().value === '*' || peek().value === '/')) {
        const op = consume().value;
        const right = parsePow();
        const nL = Number(left);
        const nR = Number(right);
        if (Number.isNaN(nL) || Number.isNaN(nR)) throw new Error('#VALOR!');
        if (op === '/') {
          if (nR === 0) throw new Error('#DIV/0!');
          left = nL / nR;
        } else {
          left = nL * nR;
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

      if (tok.type === 'NUMBER' || tok.type === 'STRING' || tok.type === 'BOOL') {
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
            if (peek() && peek().type === 'SHEET_RANGE') {
              const srTok = consume();
              const targetSheet = findSheetByName(srTok.sheetName, sheet, wb);
              if (!targetSheet) throw new Error('#REF!');
              const meta = expandRangeWithMeta(srTok.range);
              args.push({
                isRange: true,
                values: meta.refs.map((id) => resolveRangeRef(id, targetSheet)),
                rows: meta.rows,
                cols: meta.cols
              });
            } else if (peek() && peek().type === 'RANGE') {
              const rangeTok = consume();
              const meta = expandRangeWithMeta(rangeTok.value);
              args.push({
                isRange: true,
                values: meta.refs.map((id) => resolveRangeRef(id, sheet)),
                rows: meta.rows,
                cols: meta.cols
              });
            } else if (peek() && peek().type === 'TABLE_REF') {
              const tblTok = consume();
              let targetSheet = sheet;
              let meta = resolveTableReferenceWithMeta(tblTok.value, sheet);
              // Também busca tabela nomeada em outras abas do workbook!
              if (!meta && wb && Array.isArray(wb.sheets)) {
                for (const sh of wb.sheets) {
                  const found = resolveTableReferenceWithMeta(tblTok.value, sh);
                  if (found) {
                    meta = found;
                    targetSheet = sh;
                    break;
                  }
                }
              }
              if (!meta) throw new Error('#NOME?');
              args.push({
                isRange: true,
                values: meta.refs.map((id) => resolveRangeRef(id, targetSheet)),
                rows: meta.rows,
                cols: meta.cols
              });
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

      if (tok.type === 'SHEET_CELL') {
        consume();
        const targetSheet = findSheetByName(tok.sheetName, sheet, wb);
        if (!targetSheet) throw new Error('#REF!');
        return resolveRef(tok.cell, targetSheet);
      }

      if (tok.type === 'CELL') {
        consume();
        return resolveRef(tok.value, sheet);
      }

      if (tok.type === 'TABLE_REF') {
        consume();
        const meta = resolveTableReferenceWithMeta(tok.value, sheet);
        if (!meta || !meta.refs.length) throw new Error('#NOME?');
        return resolveRef(meta.refs[0], sheet);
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

    if (/[A-Za-zÀ-ÿ_$']/.test(ch)) {
      const rest = expr.slice(i);

      // 1. Intervalo em outra aba (ex.: Produtos!$A$2:$D$9 ou 'Minha Aba'!A2:C10)
      const sheetRangeMatch = /^('[^']+'|[A-Za-zÀ-ÿ_][A-Za-zÀ-ÿ0-9_.]*)!(\$?[A-Z]+\$?\d+)\s*:\s*(\$?[A-Z]+\$?\d+)/i.exec(rest);
      if (sheetRangeMatch && parseCellRef(sheetRangeMatch[2]) && parseCellRef(sheetRangeMatch[3])) {
        tokens.push({
          type: 'SHEET_RANGE',
          sheetName: sheetRangeMatch[1],
          range: `${sheetRangeMatch[2]}:${sheetRangeMatch[3]}`.replace(/\s+/g, '').toUpperCase()
        });
        i += sheetRangeMatch[0].length;
        continue;
      }

      // 2. Célula em outra aba (ex.: Produtos!$B$2)
      const sheetCellMatch = /^('[^']+'|[A-Za-zÀ-ÿ_][A-Za-zÀ-ÿ0-9_.]*)!(\$?[A-Z]+\$?\d+)(?![A-Za-zÀ-ÿ0-9_.\[])/i.exec(rest);
      if (sheetCellMatch && parseCellRef(sheetCellMatch[2])) {
        tokens.push({
          type: 'SHEET_CELL',
          sheetName: sheetCellMatch[1],
          cell: sheetCellMatch[2].replace(/\$/g, '').toUpperCase()
        });
        i += sheetCellMatch[0].length;
        continue;
      }

      // 3. Intervalo local (ex.: $A$2:$D$9)
      const rangeMatch = /^(\$?[A-Z]+\$?\d+)\s*:\s*(\$?[A-Z]+\$?\d+)/i.exec(rest);
      if (rangeMatch && parseCellRef(rangeMatch[1]) && parseCellRef(rangeMatch[2])) {
        tokens.push({ type: 'RANGE', value: rangeMatch[0].replace(/\s+/g, '').toUpperCase() });
        i += rangeMatch[0].length;
        continue;
      }

      // 4. Chamada de função (ex.: PROCV(, SOMASE(, CONT.VALORES()
      const fnMatch = /^([A-Za-zÀ-ÿ][A-Za-zÀ-ÿ0-9.]*)\s*(?=\()/i.exec(rest);
      if (fnMatch) {
        tokens.push({ type: 'FUNC', value: fnMatch[1] });
        i += fnMatch[1].length;
        continue;
      }

      // 5. Literais booleanos PT-BR / EN (VERDADEIRO, FALSO, TRUE, FALSE)
      const boolMatch = /^(VERDADEIRO|FALSO|TRUE|FALSE)(?![A-Za-zÀ-ÿ0-9_.\[(])/i.exec(rest);
      if (boolMatch) {
        const up = boolMatch[1].toUpperCase();
        tokens.push({ type: 'BOOL', value: up === 'VERDADEIRO' || up === 'TRUE' });
        i += boolMatch[1].length;
        continue;
      }

      // 6. Célula local (ex.: $G$1, C2)
      const cellMatch = /^(\$?[A-Z]+\$?\d+)(?![A-Za-zÀ-ÿ0-9_.\[])/i.exec(rest);
      if (cellMatch && parseCellRef(cellMatch[1])) {
        tokens.push({ type: 'CELL', value: cellMatch[1].replace(/\$/g, '').toUpperCase() });
        i += cellMatch[1].length;
        continue;
      }

      // 7. Referência estruturada de tabela (ex.: ResumoCidades, ResumoCidades[Jan]:ResumoCidades[Dez])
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
      if (v === '' || v === null || v === undefined || typeof v === 'boolean') continue;
      const n = typeof v === 'number' ? v : parsePtBrNumber(v);
      if (!Number.isNaN(n)) nums.push(n);
    }
  }
  return nums;
}

function matchesCriteria(val, rawCrit) {
  if (typeof rawCrit === 'number') {
    const nVal = typeof val === 'number' ? val : parsePtBrNumber(val);
    return !Number.isNaN(nVal) && Math.abs(nVal - rawCrit) < 1e-6;
  }
  const crit = String(rawCrit ?? '').trim();
  const opMatch = /^(>=|<=|<>|>|<|=)\s*(.*)$/.exec(crit);
  if (opMatch) {
    const [, op, rhsRaw] = opMatch;
    const lhs = typeof val === 'number' ? val : parsePtBrNumber(val);
    const rhs = parsePtBrNumber(rhsRaw);
    if (!Number.isNaN(lhs) && !Number.isNaN(rhs) && val !== '') {
      if (op === '>') return lhs > rhs;
      if (op === '<') return lhs < rhs;
      if (op === '>=') return lhs >= rhs;
      if (op === '<=') return lhs <= rhs;
      if (op === '<>') return Math.abs(lhs - rhs) >= 1e-6;
      return Math.abs(lhs - rhs) < 1e-6;
    }
    if (op === '=') return normalizeName(val) === normalizeName(rhsRaw);
    if (op === '<>') return normalizeName(val) !== normalizeName(rhsRaw);
    return false;
  }

  // Suporte a wildcard * (ex.: "*Tech*")
  if (crit.includes('*')) {
    const pattern = '^' + normalizeName(crit).replace(/[.+?^${}()|[\]\\]/g, '\\$&').replace(/\*/g, '.*') + '$';
    return new RegExp(pattern).test(normalizeName(val));
  }

  // Tenta comparação numérica se ambos forem números
  const nCrit = parsePtBrNumber(crit);
  const nVal = typeof val === 'number' ? val : parsePtBrNumber(val);
  if (!Number.isNaN(nCrit) && !Number.isNaN(nVal) && val !== '') {
    return Math.abs(nVal - nCrit) < 1e-6;
  }
  return normalizeName(val) === normalizeName(crit);
}

function toExcelBool(val) {
  if (typeof val === 'boolean') return val;
  if (typeof val === 'number') return val !== 0;
  const n = normalizeName(val);
  if (n === 'VERDADEIRO' || n === 'TRUE') return true;
  if (n === 'FALSO' || n === 'FALSE' || n === '') return false;
  return Boolean(val);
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

    case 'CONT.VALORES': {
      let count = 0;
      for (const arg of args) {
        const items = arg.isRange ? arg.values : [arg.value];
        for (const v of items) {
          if (v !== '' && v !== null && v !== undefined) count++;
        }
      }
      return count;
    }

    case 'SE': {
      if (args.length < 2) throw new Error('#VALOR!');
      const cond = toExcelBool(args[0].value);
      return cond ? args[1].value : (args[2] ? args[2].value : false);
    }

    case 'E':
    case 'AND': {
      const vals = [];
      for (const arg of args) {
        const items = arg.isRange ? arg.values : [arg.value];
        for (const v of items) {
          if (v === '' || v === null || v === undefined) continue;
          vals.push(toExcelBool(v));
        }
      }
      if (!vals.length) throw new Error('#VALOR!');
      return vals.every(Boolean);
    }

    case 'OU':
    case 'OR': {
      const vals = [];
      for (const arg of args) {
        const items = arg.isRange ? arg.values : [arg.value];
        for (const v of items) {
          if (v === '' || v === null || v === undefined) continue;
          vals.push(toExcelBool(v));
        }
      }
      if (!vals.length) throw new Error('#VALOR!');
      return vals.some(Boolean);
    }

    case 'CONT.SE': {
      if (args.length < 2 || !args[0].isRange) throw new Error('#VALOR!');
      return args[0].values.filter((v) => matchesCriteria(v, args[1].value)).length;
    }

    case 'SOMASE': {
      if (args.length < 2 || !args[0].isRange) throw new Error('#VALOR!');
      const critVals = args[0].values;
      const sumVals = args[2] && args[2].isRange ? args[2].values : critVals;
      let total = 0;
      for (let i = 0; i < critVals.length; i++) {
        if (matchesCriteria(critVals[i], args[1].value)) {
          const raw = sumVals[i];
          if (raw === '' || raw === null || raw === undefined) continue;
          const n = typeof raw === 'number' ? raw : parsePtBrNumber(raw);
          if (!Number.isNaN(n)) total += n;
        }
      }
      return total;
    }

    case 'MEDIASE': {
      if (args.length < 2 || !args[0].isRange) throw new Error('#VALOR!');
      const critVals = args[0].values;
      const avgVals = args[2] && args[2].isRange ? args[2].values : critVals;
      let total = 0;
      let count = 0;
      for (let i = 0; i < critVals.length; i++) {
        if (matchesCriteria(critVals[i], args[1].value)) {
          const raw = avgVals[i];
          if (raw === '' || raw === null || raw === undefined) continue;
          const n = typeof raw === 'number' ? raw : parsePtBrNumber(raw);
          if (!Number.isNaN(n)) {
            total += n;
            count++;
          }
        }
      }
      if (!count) throw new Error('#DIV/0!');
      return total / count;
    }

    case 'PROCV':
    case 'VLOOKUP': {
      if (args.length < 3 || !args[1]?.isRange) throw new Error('#VALOR!');
      const lookupVal = args[0].value;
      const matrix = args[1];
      const colIdx = Math.trunc(Number(args[2].value));
      const approx = args.length >= 4 ? toExcelBool(args[3].value) : true;

      if (Number.isNaN(colIdx) || colIdx < 1) throw new Error('#VALOR!');
      const cols = matrix.cols || 1;
      const rows = matrix.rows || Math.floor(matrix.values.length / cols);
      if (colIdx > cols) throw new Error('#REF!');

      const lookupNum = typeof lookupVal === 'number' ? lookupVal : parsePtBrNumber(lookupVal);
      const lookupIsNum = !Number.isNaN(lookupNum) && lookupVal !== '' && typeof lookupVal !== 'boolean';
      const lookupNorm = normalizeName(lookupVal);

      if (!approx) {
        for (let r = 0; r < rows; r++) {
          const key = matrix.values[r * cols];
          let match = false;
          if (lookupIsNum) {
            const kNum = typeof key === 'number' ? key : parsePtBrNumber(key);
            if (!Number.isNaN(kNum) && key !== '') {
              match = Math.abs(kNum - lookupNum) < 1e-6;
            }
          } else {
            match = normalizeName(key) === lookupNorm;
          }
          if (match) {
            const found = matrix.values[r * cols + (colIdx - 1)];
            return found === undefined ? '' : found;
          }
        }
        throw new Error('#N/D');
      }

      // Correspondência aproximada (VERDADEIRO / 1)
      let bestRow = -1;
      for (let r = 0; r < rows; r++) {
        const key = matrix.values[r * cols];
        if (lookupIsNum) {
          const kNum = typeof key === 'number' ? key : parsePtBrNumber(key);
          if (!Number.isNaN(kNum) && kNum <= lookupNum + 1e-9) {
            bestRow = r;
          }
        } else if (normalizeName(key) <= lookupNorm) {
          bestRow = r;
        }
      }
      if (bestRow < 0) throw new Error('#N/D');
      const found = matrix.values[bestRow * cols + (colIdx - 1)];
      return found === undefined ? '' : found;
    }

    case 'MAIOR': {
      if (args.length < 2) throw new Error('#VALOR!');
      const nums = collectNumbers([args[0]]).sort((a, b) => b - a);
      const k = Math.trunc(Number(args[1].value));
      if (Number.isNaN(k) || k < 1 || k > nums.length) throw new Error('#NÚM!');
      return nums[k - 1];
    }

    case 'MENOR': {
      if (args.length < 2) throw new Error('#VALOR!');
      const nums = collectNumbers([args[0]]).sort((a, b) => a - b);
      const k = Math.trunc(Number(args[1].value));
      if (Number.isNaN(k) || k < 1 || k > nums.length) throw new Error('#NÚM!');
      return nums[k - 1];
    }

    case 'ARRED': {
      if (args.length < 2) throw new Error('#VALOR!');
      const num = typeof args[0].value === 'number' ? args[0].value : parsePtBrNumber(args[0].value);
      const digits = Math.trunc(Number(args[1].value));
      if (Number.isNaN(num) || Number.isNaN(digits)) throw new Error('#VALOR!');
      const factor = Math.pow(10, digits);
      return Math.round(num * factor) / factor;
    }

    case 'CONCATENAR': {
      let out = '';
      for (const arg of args) {
        const items = arg.isRange ? arg.values : [arg.value];
        for (const v of items) {
          if (v !== null && v !== undefined) out += String(v);
        }
      }
      return out;
    }

    case 'HOJE': {
      const now = new Date();
      const dd = String(now.getDate()).padStart(2, '0');
      const mm = String(now.getMonth() + 1).padStart(2, '0');
      const yyyy = now.getFullYear();
      return `${dd}/${mm}/${yyyy}`;
    }

    default:
      throw new Error('#NOME?');
  }
}
