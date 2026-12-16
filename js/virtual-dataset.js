/**
 * virtual-dataset.js — Gerador determinístico e motor de view virtualizada para Fixa8 (A1:F5117)
 *
 * Mantém o localStorage minúsculo (< 2 KB) salvando apenas sortSpec, filtros, tabelas e overrides,
 * enquanto entrega 5.117 linhas reais (5.116 registros + cabeçalho) em < 5ms na RAM.
 */

import {
  colIndexToLetter,
  formatPtBrNumber,
  normalizeName,
  parseCellRef,
  parsePtBrNumber
} from './formula-engine.js';

export const FIXA8_DATASET_ID = 'fixa8_v4';
export const FIXA8_TOTAL_ROWS = 5117; // Linha 1 = cabeçalho, Linhas 2..5117 = 5.116 registros
export const FIXA8_HEADERS = ['Vendedor', 'Data', 'Valor', 'Região', 'UF', 'Cidade'];

const SELLERS = [
  'Benjamim Bicudo',
  'Rosa Valente',
  'Carlos Mendes',
  'Mariana Souza',
  'João Ferreira',
  'Ana Paula Lima',
  'Pedro Rocha',
  'Fernanda Alves',
  'Lucas Martins',
  'Juliana Costa',
  'Rafael Oliveira',
  'Patrícia Gomes'
];

const LOCATIONS = [
  { regiao: 'Sudeste', uf: 'SP', cidade: 'São Paulo' },
  { regiao: 'Sudeste', uf: 'SP', cidade: 'Campinas' },
  { regiao: 'Sudeste', uf: 'RJ', cidade: 'Rio de Janeiro' },
  { regiao: 'Sudeste', uf: 'RJ', cidade: 'Niterói' },
  { regiao: 'Sudeste', uf: 'MG', cidade: 'Belo Horizonte' },
  { regiao: 'Sudeste', uf: 'ES', cidade: 'Vitória' },
  { regiao: 'Sul', uf: 'PR', cidade: 'Curitiba' },
  { regiao: 'Sul', uf: 'RS', cidade: 'Porto Alegre' },
  { regiao: 'Sul', uf: 'SC', cidade: 'Florianópolis' },
  { regiao: 'Nordeste', uf: 'BA', cidade: 'Salvador' },
  { regiao: 'Nordeste', uf: 'PE', cidade: 'Recife' },
  { regiao: 'Nordeste', uf: 'CE', cidade: 'Fortaleza' },
  { regiao: 'Centro-Oeste', uf: 'GO', cidade: 'Goiânia' },
  { regiao: 'Centro-Oeste', uf: 'DF', cidade: 'Brasília' },
  { regiao: 'Norte', uf: 'AM', cidade: 'Manaus' },
  { regiao: 'Norte', uf: 'PA', cidade: 'Belém' }
];

const SUDESTE_LOCS = LOCATIONS.filter((l) => l.regiao === 'Sudeste');

// PRNG determinístico rápido (Mulberry32)
function mulberry32(seed) {
  let a = seed >>> 0;
  return function next() {
    a |= 0;
    a = (a + 0x6d2b79f5) | 0;
    let t = Math.imul(a ^ (a >>> 15), 1 | a);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

let cachedFixa8Records = null;

/** Gera e faz cache em RAM dos 5.116 registros determinísticos de Fixa8 (linhas 2..5117) */
export function getFixa8Records() {
  if (cachedFixa8Records) return cachedFixa8Records;

  const rand = mulberry32(20170815);
  const count = FIXA8_TOTAL_ROWS - 1; // 5116
  const records = new Array(count);

  // Valores garantidos de Benjamim Bicudo no Sudeste acima de 8.500.200,93 (18 registros)
  const highBenjamimValues = [
    12890450.00, 12145780.40, 11732910.25, 11280600.80,
    10955120.00, 10540890.65, 10215340.15, 9980700.90,
    9760420.30, 9540180.55, 9325900.00, 9180410.75,
    9042650.20, 8915300.60, 8790120.45, 8685440.10,
    8592310.88, 8515800.95
  ];
  const highSlots = new Set();
  for (let i = 0; i < highBenjamimValues.length; i++) {
    // Espalha deterministicamente ao longo do intervalo 2..5117
    highSlots.add(12 + i * 277);
  }
  let highCursor = 0;

  for (let i = 0; i < count; i++) {
    let vendedor;
    let loc;
    let valorNum;

    if (highSlots.has(i) && highCursor < highBenjamimValues.length) {
      vendedor = 'Benjamim Bicudo';
      loc = SUDESTE_LOCS[highCursor % SUDESTE_LOCS.length];
      valorNum = highBenjamimValues[highCursor++];
    } else {
      vendedor = SELLERS[Math.floor(rand() * SELLERS.length)];
      loc = LOCATIONS[Math.floor(rand() * LOCATIONS.length)];

      // Distribuição realista: maioria entre 150 mil e 8,45 milhões; alguns outros vendedores > 8,5M
      if (vendedor === 'Benjamim Bicudo' && loc.regiao === 'Sudeste') {
        valorNum = Math.round((180000 + rand() * 8250000) * 100) / 100;
      } else {
        const isMega = rand() < 0.04;
        valorNum = isMega
          ? Math.round((8520000 + rand() * 4400000) * 100) / 100
          : Math.round((120000 + rand() * 8300000) * 100) / 100;
      }
    }

    const day = 1 + Math.floor(rand() * 28);
    const month = 1 + Math.floor(rand() * 12);
    const year = 2015 + Math.floor(rand() * 4);
    const dataStr = `${String(day).padStart(2, '0')}/${String(month).padStart(2, '0')}/${year}`;
    const valorStr = formatPtBrNumber(valorNum, { decimals: 2 });

    records[i] = {
      origIdx: i,
      vendedor,
      vendedorNorm: normalizeName(vendedor),
      dataStr,
      valorNum,
      valorStr,
      regiao: loc.regiao,
      regiaoNorm: normalizeName(loc.regiao),
      uf: loc.uf,
      cidade: loc.cidade,
      cols: [vendedor, dataStr, valorStr, loc.regiao, loc.uf, loc.cidade]
    };
  }

  cachedFixa8Records = records;
  return records;
}

/** Verifica se um número atende a um filtro numérico ({ op, value }) */
export function matchesNumericFilter(numVal, numFilter) {
  if (!numFilter || Number.isNaN(numFilter.value)) return true;
  if (typeof numVal !== 'number' || Number.isNaN(numVal)) return false;
  const target = Number(numFilter.value);
  switch (numFilter.op) {
    case 'gt': return numVal > target;
    case 'gte': return numVal >= target;
    case 'lt': return numVal < target;
    case 'lte': return numVal <= target;
    case 'eq': return Math.abs(numVal - target) < 0.005;
    case 'neq': return Math.abs(numVal - target) >= 0.005;
    default: return true;
  }
}

const PT_COLLATOR = new Intl.Collator('pt-BR', { sensitivity: 'base' });

function compareRecordsBySpec(a, b, sortSpec) {
  for (const level of sortSpec) {
    const col = Number(level.col);
    const dir = level.dir === 'desc' ? -1 : 1;
    let cmp = 0;
    if (col === 2) {
      cmp = a.valorNum - b.valorNum;
    } else if (col === 0) {
      cmp = PT_COLLATOR.compare(a.vendedor, b.vendedor);
    } else if (col === 3) {
      cmp = PT_COLLATOR.compare(a.regiao, b.regiao);
    } else {
      cmp = PT_COLLATOR.compare(String(a.cols[col] || ''), String(b.cols[col] || ''));
    }
    if (cmp !== 0) return cmp * dir;
  }
  return a.origIdx - b.origIdx;
}

const viewCache = new WeakMap();

/**
 * Calcula (com cache rápido) a ordem atual e as linhas visíveis de uma aba virtualizada (Fixa8).
 * Retorna { orderedRecords, visibleDisplayRows } onde displayRow 1 = cabeçalho e 2..5117 = dados.
 */
export function computeVirtualSheetView(sheet) {
  if (!sheet || sheet.datasetId !== FIXA8_DATASET_ID) return null;

  const tbl = (sheet.tables || [])[0] || null;
  const sortKey = JSON.stringify(sheet.sortSpec || []);
  const filterKey = JSON.stringify({
    f: tbl?.filters || {},
    nf: tbl?.numFilters || {},
    ov: sheet.cellOverrides || {}
  });
  const sig = `${sortKey}|${filterKey}`;

  const prev = viewCache.get(sheet);
  if (prev && prev.sig === sig) {
    return prev.view;
  }

  const base = getFixa8Records();
  let orderedRecords;
  if (Array.isArray(sheet.sortSpec) && sheet.sortSpec.length > 0) {
    orderedRecords = base.slice().sort((a, b) => compareRecordsBySpec(a, b, sheet.sortSpec));
  } else {
    orderedRecords = base;
  }

  const textFilters = tbl?.filters || {};
  const numFilters = tbl?.numFilters || {};
  const activeTextCols = Object.keys(textFilters)
    .filter((k) => Array.isArray(textFilters[k]))
    .map((k) => ({
      col: parseInt(k, 10),
      allowed: new Set(textFilters[k].map((v) => normalizeName(v)))
    }));
  const activeNumCols = Object.keys(numFilters)
    .filter((k) => numFilters[k] && typeof numFilters[k].value === 'number')
    .map((k) => ({
      col: parseInt(k, 10),
      rule: numFilters[k]
    }));

  const visibleDisplayRows = [1]; // Linha 1 (cabeçalho) sempre visível
  const overrides = sheet.cellOverrides || {};

  if (activeTextCols.length === 0 && activeNumCols.length === 0) {
    for (let r = 2; r <= FIXA8_TOTAL_ROWS; r++) visibleDisplayRows.push(r);
  } else {
    for (let i = 0; i < orderedRecords.length; i++) {
      const rec = orderedRecords[i];
      const displayRow = i + 2;
      let pass = true;

      for (const tf of activeTextCols) {
        const cellId = `${colIndexToLetter(tf.col)}${displayRow}`;
        const rawVal = overrides[cellId] !== undefined ? overrides[cellId] : rec.cols[tf.col];
        if (!tf.allowed.has(normalizeName(rawVal))) {
          pass = false;
          break;
        }
      }
      if (!pass) continue;

      for (const nf of activeNumCols) {
        const cellId = `${colIndexToLetter(nf.col)}${displayRow}`;
        let numVal;
        if (overrides[cellId] !== undefined) {
          numVal = parsePtBrNumber(overrides[cellId]);
        } else {
          numVal = nf.col === 2 ? rec.valorNum : parsePtBrNumber(rec.cols[nf.col]);
        }
        if (!matchesNumericFilter(numVal, nf.rule)) {
          pass = false;
          break;
        }
      }
      if (pass) visibleDisplayRows.push(displayRow);
    }
  }

  const view = { orderedRecords, visibleDisplayRows };
  viewCache.set(sheet, { sig, view });
  return view;
}

/** Lê o valor bruto de qualquer célula (row 1..5117, col 0..25) de uma aba virtualizada em O(1) */
export function getVirtualCellRaw(sheet, cellId) {
  if (!sheet || sheet.datasetId !== FIXA8_DATASET_ID) return undefined;
  if (sheet.cellOverrides && sheet.cellOverrides[cellId] !== undefined) {
    return sheet.cellOverrides[cellId];
  }
  if (sheet.cells && sheet.cells[cellId] !== undefined) {
    return sheet.cells[cellId];
  }
  const ref = parseCellRef(cellId);
  if (!ref || ref.col < 0 || ref.col > 5 || ref.row < 1 || ref.row > FIXA8_TOTAL_ROWS) {
    return '';
  }
  if (ref.row === 1) {
    return FIXA8_HEADERS[ref.col] || '';
  }
  const view = computeVirtualSheetView(sheet);
  const rec = view?.orderedRecords?.[ref.row - 2];
  return rec ? rec.cols[ref.col] : '';
}

/** Anexa o resolver leve `_getCellRaw` à aba virtualizada para compatibilidade com evaluateCell */
export function attachVirtualResolver(sheet) {
  if (!sheet || sheet.datasetId !== FIXA8_DATASET_ID) return sheet;
  if (typeof sheet._getCellRaw !== 'function') {
    Object.defineProperty(sheet, '_getCellRaw', {
      value: (cellId) => getVirtualCellRaw(sheet, cellId),
      enumerable: false,
      configurable: true
    });
  }
  return sheet;
}

/** Retorna valores únicos ordenados de uma coluna da Fixa8 (limitado para UI rápida em colunas de alta cardinalidade) */
export function getVirtualColumnUniqueValues(sheet, colIdx, maxItems = 60) {
  if (colIdx === 0) return [...SELLERS].sort((a, b) => a.localeCompare(b, 'pt-BR'));
  if (colIdx === 3) return ['Centro-Oeste', 'Nordeste', 'Norte', 'Sudeste', 'Sul'];
  if (colIdx === 4) {
    return [...new Set(LOCATIONS.map((l) => l.uf))].sort((a, b) => a.localeCompare(b, 'pt-BR'));
  }
  if (colIdx === 5) {
    return [...new Set(LOCATIONS.map((l) => l.cidade))].sort((a, b) => a.localeCompare(b, 'pt-BR'));
  }
  const view = computeVirtualSheetView(sheet);
  const recs = view?.orderedRecords || [];
  const seen = new Set();
  const out = [];
  for (let i = 0; i < recs.length && out.length < maxItems; i++) {
    const val = recs[i].cols[colIdx] || '';
    if (!seen.has(val)) {
      seen.add(val);
      out.push(val);
    }
  }
  return out;
}
