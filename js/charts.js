/**
 * charts.js — Motor de Gráficos Interativos 100% Offline (SVG Nativo)
 *
 * Sem dependências externas (compatível com APK offline e GitHub Pages).
 * Suporta Gráfico de Colunas Agrupadas com agregação automática (ex.: Valor × UF)
 * em 3 contextos: card flutuante, aba dedicada de gráfico (Gráfico1) e Visualizar Impressão.
 */

import {
  colIndexToLetter,
  evaluateCell,
  formatPtBrNumber,
  normalizeName,
  parsePtBrNumber
} from './formula-engine.js';
import {
  FIXA8_DATASET_ID,
  FIXA8_HEADERS,
  computeVirtualSheetView
} from './virtual-dataset.js';

function escapeXml(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function formatAxisMoney(val, isCurrency = true) {
  const prefix = isCurrency ? 'R$ ' : '';
  if (Math.abs(val) >= 1_000_000) {
    return `${prefix}${formatPtBrNumber(val / 1_000_000, { decimals: 1 })} mi`;
  }
  if (Math.abs(val) >= 1_000) {
    return `${prefix}${formatPtBrNumber(val / 1_000, { decimals: 0 })} mil`;
  }
  return `${prefix}${formatPtBrNumber(val, { decimals: 0 })}`;
}

function formatBarLabel(val) {
  if (Math.abs(val) >= 1_000_000) {
    return `${formatPtBrNumber(val / 1_000_000, { decimals: 1 })}M`;
  }
  if (Math.abs(val) >= 1_000) {
    return `${formatPtBrNumber(val / 1_000, { decimals: 1 })}k`;
  }
  return formatPtBrNumber(val, { decimals: 0 });
}

/** Detecta cabeçalhos e colunas numéricas de uma planilha (normal ou virtualizada) */
export function detectSheetColumns(sheet) {
  if (!sheet) return [];
  if (sheet.datasetId === FIXA8_DATASET_ID) {
    return FIXA8_HEADERS.map((label, colIdx) => ({
      colIdx,
      letter: colIndexToLetter(colIdx),
      label,
      isNumeric: colIdx === 2
    }));
  }

  // Encontra primeira linha com cabeçalhos (linha 1 ou linha 2 no caso de Fixa5)
  let headerRow = 1;
  let foundCols = [];
  for (let r = 1; r <= 3; r++) {
    const cols = [];
    for (let c = 0; c < 20; c++) {
      const id = `${colIndexToLetter(c)}${r}`;
      const raw = String(sheet.cells?.[id] ?? '').trim();
      if (raw) cols.push({ colIdx: c, letter: colIndexToLetter(c), label: raw, headerRow: r });
    }
    if (cols.length >= 2) {
      headerRow = r;
      foundCols = cols;
      break;
    }
  }

  return foundCols.map((col) => {
    let numCount = 0;
    let totalSample = 0;
    for (let r = headerRow + 1; r <= Math.min(headerRow + 25, 50); r++) {
      const ev = evaluateCell(`${col.letter}${r}`, sheet);
      if (ev.ok && ev.value !== '') {
        totalSample++;
        const n = typeof ev.value === 'number' ? ev.value : parsePtBrNumber(ev.value);
        if (!Number.isNaN(n)) numCount++;
      }
    }
    return {
      ...col,
      isNumeric: totalSample > 0 && numCount / totalSample >= 0.6
    };
  });
}

/** Escolhe automaticamente colunas padrão para gráfico (prioriza UF × Valor quando presentes!) */
export function pickDefaultChartColumns(sheet) {
  const cols = detectSheetColumns(sheet);
  if (!cols.length) return { categoryCol: 0, valueCol: 1, categoryLabel: 'Categoria', valueLabel: 'Valor', headerRow: 1 };

  const ufCol = cols.find((c) => normalizeName(c.label) === 'UF');
  const valCol = cols.find((c) => normalizeName(c.label) === 'VALOR') || cols.find((c) => c.isNumeric);
  const catCol = ufCol || cols.find((c) => !c.isNumeric) || cols[0];
  const chosenVal = valCol || cols.find((c) => c.colIdx !== catCol.colIdx) || cols[cols.length - 1];

  return {
    categoryCol: catCol.colIdx,
    valueCol: chosenVal.colIdx,
    categoryLabel: catCol.label,
    valueLabel: chosenVal.label,
    headerRow: catCol.headerRow || 1
  };
}

/** Agrega e soma os valores da coluna `valueCol` agrupados por `categoryCol` */
export function aggregateChartSeries(sheet, { categoryCol, valueCol, headerRow = 1 }) {
  if (!sheet) return [];
  const totals = new Map();

  if (sheet.datasetId === FIXA8_DATASET_ID) {
    const view = computeVirtualSheetView(sheet);
    const vis = view?.visibleDisplayRows || [];
    const recs = view?.orderedRecords || [];
    for (let i = 0; i < vis.length; i++) {
      const displayRow = vis[i];
      if (displayRow <= 1) continue;
      const rec = recs[displayRow - 2];
      if (!rec) continue;
      const cat = String(rec.cols[categoryCol] || '').trim();
      if (!cat) continue;
      const num = valueCol === 2 ? rec.valorNum : parsePtBrNumber(rec.cols[valueCol]);
      if (Number.isNaN(num)) continue;
      totals.set(cat, (totals.get(cat) || 0) + num);
    }
  } else {
    const catLetter = colIndexToLetter(categoryCol);
    const valLetter = colIndexToLetter(valueCol);
    const maxR = Math.min(sheet.rowCount || 50, 200);
    for (let r = (headerRow || 1) + 1; r <= maxR; r++) {
      const catEv = evaluateCell(`${catLetter}${r}`, sheet);
      const valEv = evaluateCell(`${valLetter}${r}`, sheet);
      const cat = catEv.ok ? String(catEv.value ?? '').trim() : '';
      if (!cat) continue;
      const n = valEv.ok
        ? (typeof valEv.value === 'number' ? valEv.value : parsePtBrNumber(valEv.value))
        : NaN;
      if (Number.isNaN(n)) continue;
      totals.set(cat, (totals.get(cat) || 0) + n);
    }
  }

  return [...totals.entries()].map(([label, value]) => ({
    label,
    value: Math.round(value * 100) / 100
  }));
}

/** Renderiza Gráfico de Colunas Agrupadas em SVG vetorial nítido e 100% offline */
export function renderClusteredColumnChartSVG(chart, sourceSheet, { width = 520, height = 260, printMode = false } = {}) {
  const series = aggregateChartSeries(sourceSheet, {
    categoryCol: chart.categoryCol,
    valueCol: chart.valueCol,
    headerRow: chart.headerRow || 1
  });

  const title = chart.title || `${chart.valueLabel || 'Valor'} por ${chart.categoryLabel || 'UF'}`;
  const isCurrency = normalizeName(chart.valueLabel || '').includes('VALOR');
  const padL = 68;
  const padR = 18;
  const padT = 36;
  const padB = 46;
  const plotW = Math.max(100, width - padL - padR);
  const plotH = Math.max(80, height - padT - padB);

  const maxVal = series.length ? Math.max(...series.map((s) => s.value), 1) : 100;
  // Escala bonita para cima
  const magnitude = Math.pow(10, Math.floor(Math.log10(maxVal)));
  const niceMax = Math.ceil((maxVal * 1.12) / (magnitude / 2)) * (magnitude / 2) || maxVal;
  const ticks = 4;

  let gridLines = '';
  for (let i = 0; i <= ticks; i++) {
    const frac = i / ticks;
    const y = padT + plotH - frac * plotH;
    const tickVal = niceMax * frac;
    gridLines += `
      <line x1="${padL}" y1="${y.toFixed(1)}" x2="${padL + plotW}" y2="${y.toFixed(1)}"
            stroke="${i === 0 ? '#94a3b8' : '#e2e8f0'}" stroke-width="${i === 0 ? 1.2 : 1}" />
      <text x="${padL - 7}" y="${(y + 3.5).toFixed(1)}" text-anchor="end"
            font-size="10" fill="#475569" font-family="system-ui, sans-serif">${escapeXml(formatAxisMoney(tickVal, isCurrency))}</text>
    `;
  }

  let bars = '';
  if (series.length === 0) {
    bars = `<text x="${padL + plotW / 2}" y="${padT + plotH / 2}" text-anchor="middle" font-size="12" fill="#64748b">Sem dados numéricos para exibir</text>`;
  } else {
    const slotW = plotW / series.length;
    const barW = Math.max(12, Math.min(44, slotW * 0.56));
    series.forEach((item, idx) => {
      const barH = Math.max(2, (item.value / niceMax) * plotH);
      const x = padL + idx * slotW + (slotW - barW) / 2;
      const y = padT + plotH - barH;
      const cx = x + barW / 2;
      bars += `
        <g class="chart-bar-grp">
          <rect x="${x.toFixed(1)}" y="${y.toFixed(1)}" width="${barW.toFixed(1)}" height="${barH.toFixed(1)}"
                rx="3" ry="3" fill="#4472c4">
            <title>${escapeXml(item.label)}: ${escapeXml(formatPtBrNumber(item.value, { currency: isCurrency }))}</title>
          </rect>
          <text x="${cx.toFixed(1)}" y="${Math.max(padT + 9, y - 4).toFixed(1)}" text-anchor="middle"
                font-size="9.5" font-weight="700" fill="#1e3a8a" font-family="system-ui, sans-serif">${escapeXml(formatBarLabel(item.value))}</text>
          <text x="${cx.toFixed(1)}" y="${(padT + plotH + 15).toFixed(1)}" text-anchor="middle"
                font-size="10.5" font-weight="700" fill="#1e293b" font-family="system-ui, sans-serif">${escapeXml(item.label.slice(0, 10))}</text>
        </g>
      `;
    });
  }

  const borderStroke = printMode ? '#cbd5e1' : '#dbe2ea';
  return `
    <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${width} ${height}" class="xl-chart-svg" role="img" aria-label="${escapeXml(title)}">
      <rect x="0.5" y="0.5" width="${width - 1}" height="${height - 1}" rx="6" fill="#ffffff" stroke="${borderStroke}" />
      <text x="${(width / 2).toFixed(1)}" y="21" text-anchor="middle"
            font-size="13" font-weight="800" fill="#0f172a" font-family="system-ui, sans-serif">${escapeXml(title)}</text>
      ${gridLines}
      ${bars}
      <g transform="translate(${Math.round(width / 2 - 42)}, ${height - 14})">
        <rect x="0" y="-8" width="10" height="10" rx="2" fill="#4472c4" />
        <text x="15" y="0" font-size="10" font-weight="700" fill="#334155" font-family="system-ui, sans-serif">${escapeXml(chart.valueLabel || 'Valor')} (${escapeXml(chart.categoryLabel || 'UF')})</text>
      </g>
    </svg>
  `;
}
