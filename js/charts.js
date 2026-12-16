/**
 * charts.js — Motor de Gráficos Interativos 100% Offline (SVG Nativo)
 *
 * Sem dependências externas (compatível com APK offline e GitHub Pages).
 * Suporta 3 tipos de gráfico em SVG puro:
 *  - 'column-clustered' (Colunas Agrupadas)
 *  - 'line'             (Gráfico de Linhas)
 *  - 'pie'              (Gráfico de Pizza com percentuais e legenda)
 * Funciona em card flutuante, aba dedicada de gráfico (Gráfico1) e Visualizar Impressão.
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

const PIE_PALETTE = [
  '#4472c4',
  '#ed7d31',
  '#10b981',
  '#f59e0b',
  '#8b5cf6',
  '#ec4899',
  '#06b6d4',
  '#64748b'
];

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

function isCurrencyHeader(label) {
  const n = normalizeName(label || '');
  return (
    n.includes('VALOR') ||
    n.includes('VENDA') ||
    n.includes('GASTO') ||
    n.includes('PRECO') ||
    n.includes('SALARIO') ||
    n.includes('TOTAL') ||
    n.includes('ORCAMENTO')
  );
}

/** Detecta cabeçalhos e colunas numéricas de uma planilha (normal ou virtualizada) */
export function detectSheetColumns(sheet, workbook = null) {
  if (!sheet) return [];
  if (sheet.datasetId === FIXA8_DATASET_ID) {
    return FIXA8_HEADERS.map((label, colIdx) => ({
      colIdx,
      letter: colIndexToLetter(colIdx),
      label,
      headerRow: 1,
      isNumeric: colIdx === 2
    }));
  }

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

  const wb = workbook || sheet._workbook || null;
  return foundCols.map((col) => {
    let numCount = 0;
    let totalSample = 0;
    for (let r = headerRow + 1; r <= Math.min(headerRow + 25, 50); r++) {
      const ev = evaluateCell(`${col.letter}${r}`, sheet, new Set(), wb);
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

/**
 * Escolhe automaticamente colunas padrão para gráfico conforme o tipo e os cabeçalhos da aba.
 * Prioriza:
 *  - 'line': Mês/Data × Vendas/Valor
 *  - 'pie':  Categoria × Gasto Real / Total / Valor
 *  - 'column-clustered': UF × Valor (ou Categoria/Vendedor × Valor)
 */
export function pickDefaultChartColumns(sheet, chartType = 'column-clustered', workbook = null) {
  const cols = detectSheetColumns(sheet, workbook);
  if (!cols.length) {
    return { categoryCol: 0, valueCol: 1, categoryLabel: 'Categoria', valueLabel: 'Valor', headerRow: 1 };
  }

  if (chartType === 'line') {
    const monthCol = cols.find((c) => ['MES', 'DATA', 'PERIODO'].includes(normalizeName(c.label)));
    const salesCol =
      cols.find((c) => ['VENDAS', 'VALOR', 'FATURAMENTO', 'RECEITA'].includes(normalizeName(c.label))) ||
      cols.find((c) => c.isNumeric && (!monthCol || c.colIdx !== monthCol.colIdx));
    if (monthCol && salesCol) {
      return {
        categoryCol: monthCol.colIdx,
        valueCol: salesCol.colIdx,
        categoryLabel: monthCol.label,
        valueLabel: salesCol.label,
        headerRow: monthCol.headerRow || 1
      };
    }
  }

  if (chartType === 'pie') {
    // Se houver quadro de resumo com Categoria + Gasto Real / Total (ex.: Financas_Chefao E1:G6) já calculado, usa-o!
    const gastoRealCol = cols.find((c) => normalizeName(c.label).includes('GASTO') && c.isNumeric);
    if (gastoRealCol) {
      const catNear = cols
        .filter((c) => normalizeName(c.label).includes('CATEGORIA') && c.colIdx < gastoRealCol.colIdx)
        .sort((a, b) => b.colIdx - a.colIdx)[0];
      if (catNear) {
        return {
          categoryCol: catNear.colIdx,
          valueCol: gastoRealCol.colIdx,
          categoryLabel: catNear.label,
          valueLabel: gastoRealCol.label,
          headerRow: catNear.headerRow || 1
        };
      }
    }
    const catCol = cols.find((c) => normalizeName(c.label).includes('CATEGORIA'));
    const valCol = cols.find((c) => normalizeName(c.label).includes('VALOR') && c.isNumeric) || cols.find((c) => c.isNumeric);
    if (catCol && valCol) {
      return {
        categoryCol: catCol.colIdx,
        valueCol: valCol.colIdx,
        categoryLabel: catCol.label,
        valueLabel: valCol.label,
        headerRow: catCol.headerRow || 1
      };
    }
  }

  const ufCol = cols.find((c) => normalizeName(c.label) === 'UF');
  const valCol =
    cols.find((c) => normalizeName(c.label) === 'VALOR') ||
    cols.find((c) => normalizeName(c.label) === 'VENDAS') ||
    cols.find((c) => c.isNumeric);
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
export function aggregateChartSeries(sheet, { categoryCol, valueCol, headerRow = 1 }, workbook = null) {
  if (!sheet) return [];
  const totals = new Map();
  const wb = workbook || sheet._workbook || null;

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
      const catEv = evaluateCell(`${catLetter}${r}`, sheet, new Set(), wb);
      const valEv = evaluateCell(`${valLetter}${r}`, sheet, new Set(), wb);
      const cat = catEv.ok ? String(catEv.value ?? '').trim() : '';
      if (!cat) continue;
      const normCat = normalizeName(cat);
      if (normCat === 'TOTAL' || normCat === 'TOTAL GERAL') continue;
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
export function renderClusteredColumnChartSVG(chart, sourceSheet, { width = 520, height = 260, printMode = false, workbook = null } = {}) {
  const series = aggregateChartSeries(
    sourceSheet,
    { categoryCol: chart.categoryCol, valueCol: chart.valueCol, headerRow: chart.headerRow || 1 },
    workbook
  );

  const title = chart.title || `${chart.valueLabel || 'Valor'} por ${chart.categoryLabel || 'UF'}`;
  const isCurrency = isCurrencyHeader(chart.valueLabel);
  const padL = 68;
  const padR = 18;
  const padT = 36;
  const padB = 46;
  const plotW = Math.max(100, width - padL - padR);
  const plotH = Math.max(80, height - padT - padB);

  const maxVal = series.length ? Math.max(...series.map((s) => s.value), 1) : 100;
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
      <g transform="translate(${Math.round(width / 2 - 48)}, ${height - 14})">
        <rect x="0" y="-8" width="10" height="10" rx="2" fill="#4472c4" />
        <text x="15" y="0" font-size="10" font-weight="700" fill="#334155" font-family="system-ui, sans-serif">${escapeXml(chart.valueLabel || 'Valor')} (${escapeXml(chart.categoryLabel || 'UF')})</text>
      </g>
    </svg>
  `;
}

/** Renderiza Gráfico de Linhas em SVG 100% offline (ideal para evolução mensal) */
export function renderLineChartSVG(chart, sourceSheet, { width = 520, height = 260, printMode = false, workbook = null } = {}) {
  const series = aggregateChartSeries(
    sourceSheet,
    { categoryCol: chart.categoryCol, valueCol: chart.valueCol, headerRow: chart.headerRow || 1 },
    workbook
  );

  const title = chart.title || `Evolução: ${chart.valueLabel || 'Vendas'} por ${chart.categoryLabel || 'Mês'}`;
  const isCurrency = isCurrencyHeader(chart.valueLabel);
  const padL = 68;
  const padR = 22;
  const padT = 36;
  const padB = 46;
  const plotW = Math.max(100, width - padL - padR);
  const plotH = Math.max(80, height - padT - padB);

  const maxVal = series.length ? Math.max(...series.map((s) => s.value), 1) : 100;
  const magnitude = Math.pow(10, Math.floor(Math.log10(maxVal)));
  const niceMax = Math.ceil((maxVal * 1.15) / (magnitude / 2)) * (magnitude / 2) || maxVal;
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

  let content = '';
  if (series.length === 0) {
    content = `<text x="${padL + plotW / 2}" y="${padT + plotH / 2}" text-anchor="middle" font-size="12" fill="#64748b">Sem dados numéricos para exibir</text>`;
  } else {
    const stepX = series.length > 1 ? plotW / (series.length - 1) : 0;
    const points = series.map((item, idx) => {
      const x = series.length > 1 ? padL + idx * stepX : padL + plotW / 2;
      const y = padT + plotH - (Math.max(0, item.value) / niceMax) * plotH;
      return { x, y, ...item };
    });

    const polyStr = points.map((p) => `${p.x.toFixed(1)},${p.y.toFixed(1)}`).join(' ');
    const areaPath =
      `M ${points[0].x.toFixed(1)} ${(padT + plotH).toFixed(1)} ` +
      points.map((p) => `L ${p.x.toFixed(1)} ${p.y.toFixed(1)}`).join(' ') +
      ` L ${points[points.length - 1].x.toFixed(1)} ${(padT + plotH).toFixed(1)} Z`;

    const dotsAndLabels = points
      .map(
        (p) => `
          <g class="chart-line-pt">
            <circle cx="${p.x.toFixed(1)}" cy="${p.y.toFixed(1)}" r="4" fill="#2563eb" stroke="#ffffff" stroke-width="1.5">
              <title>${escapeXml(p.label)}: ${escapeXml(formatPtBrNumber(p.value, { currency: isCurrency }))}</title>
            </circle>
            <text x="${p.x.toFixed(1)}" y="${Math.max(padT + 9, p.y - 8).toFixed(1)}" text-anchor="middle"
                  font-size="8.5" font-weight="700" fill="#1e3a8a" font-family="system-ui, sans-serif">${escapeXml(formatBarLabel(p.value))}</text>
            <text x="${p.x.toFixed(1)}" y="${(padT + plotH + 15).toFixed(1)}" text-anchor="middle"
                  font-size="9.5" font-weight="700" fill="#1e293b" font-family="system-ui, sans-serif">${escapeXml(p.label.slice(0, 8))}</text>
          </g>
        `
      )
      .join('');

    content = `
      <path d="${areaPath}" fill="rgba(37, 99, 235, 0.12)" />
      <polyline points="${polyStr}" fill="none" stroke="#2563eb" stroke-width="2.6" stroke-linejoin="round" stroke-linecap="round" />
      ${dotsAndLabels}
    `;
  }

  const borderStroke = printMode ? '#cbd5e1' : '#dbe2ea';
  return `
    <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${width} ${height}" class="xl-chart-svg" role="img" aria-label="${escapeXml(title)}">
      <rect x="0.5" y="0.5" width="${width - 1}" height="${height - 1}" rx="6" fill="#ffffff" stroke="${borderStroke}" />
      <text x="${(width / 2).toFixed(1)}" y="21" text-anchor="middle"
            font-size="13" font-weight="800" fill="#0f172a" font-family="system-ui, sans-serif">${escapeXml(title)}</text>
      ${gridLines}
      ${content}
      <g transform="translate(${Math.round(width / 2 - 54)}, ${height - 14})">
        <line x1="0" y1="-3" x2="14" y2="-3" stroke="#2563eb" stroke-width="2.5" />
        <circle cx="7" cy="-3" r="3" fill="#2563eb" />
        <text x="19" y="0" font-size="10" font-weight="700" fill="#334155" font-family="system-ui, sans-serif">${escapeXml(chart.valueLabel || 'Vendas')} (${escapeXml(chart.categoryLabel || 'Mês')})</text>
      </g>
    </svg>
  `;
}

/** Renderiza Gráfico de Pizza em SVG 100% offline com percentuais e legenda */
export function renderPieChartSVG(chart, sourceSheet, { width = 520, height = 260, printMode = false, workbook = null } = {}) {
  const rawSeries = aggregateChartSeries(
    sourceSheet,
    { categoryCol: chart.categoryCol, valueCol: chart.valueCol, headerRow: chart.headerRow || 1 },
    workbook
  ).filter((s) => s.value > 0);

  const title = chart.title || `${chart.valueLabel || 'Distribuição'} por ${chart.categoryLabel || 'Categoria'}`;
  const isCurrency = isCurrencyHeader(chart.valueLabel);
  const total = rawSeries.reduce((acc, item) => acc + item.value, 0);

  const cx = Math.round(width * 0.34);
  const cy = Math.round(height * 0.54);
  const r = Math.max(46, Math.min(height * 0.36, width * 0.24));

  let slices = '';
  let legend = '';

  if (rawSeries.length === 0 || total <= 0) {
    slices = `<text x="${width / 2}" y="${height / 2}" text-anchor="middle" font-size="12" fill="#64748b">Sem valores positivos para o Gráfico de Pizza</text>`;
  } else {
    let angle = -Math.PI / 2;
    const legendX = Math.round(width * 0.62);
    const legendStartY = Math.max(44, cy - (rawSeries.length * 22) / 2 + 8);

    rawSeries.forEach((item, idx) => {
      const pct = item.value / total;
      const pctLabel = `${Math.round(pct * 100)}%`;
      const color = PIE_PALETTE[idx % PIE_PALETTE.length];
      const sliceAngle = pct * Math.PI * 2;

      if (rawSeries.length === 1 || pct >= 0.999) {
        slices += `
          <circle cx="${cx}" cy="${cy}" r="${r}" fill="${color}" stroke="#ffffff" stroke-width="1.5">
            <title>${escapeXml(item.label)}: ${escapeXml(formatPtBrNumber(item.value, { currency: isCurrency }))} (100%)</title>
          </circle>
          <text x="${cx}" y="${cy + 4}" text-anchor="middle" font-size="11" font-weight="800" fill="#ffffff" font-family="system-ui, sans-serif">100%</text>
        `;
      } else {
        const x1 = cx + r * Math.cos(angle);
        const y1 = cy + r * Math.sin(angle);
        const nextAngle = angle + sliceAngle;
        const x2 = cx + r * Math.cos(nextAngle);
        const y2 = cy + r * Math.sin(nextAngle);
        const largeArc = sliceAngle > Math.PI ? 1 : 0;
        const midAngle = angle + sliceAngle / 2;
        const lx = cx + r * 0.62 * Math.cos(midAngle);
        const ly = cy + r * 0.62 * Math.sin(midAngle);

        slices += `
          <g class="chart-pie-slice">
            <path d="M ${cx} ${cy} L ${x1.toFixed(1)} ${y1.toFixed(1)} A ${r} ${r} 0 ${largeArc} 1 ${x2.toFixed(1)} ${y2.toFixed(1)} Z"
                  fill="${color}" stroke="#ffffff" stroke-width="1.5">
              <title>${escapeXml(item.label)}: ${escapeXml(formatPtBrNumber(item.value, { currency: isCurrency }))} (${pctLabel})</title>
            </path>
            ${pct >= 0.06
              ? `<text x="${lx.toFixed(1)}" y="${(ly + 3.5).toFixed(1)}" text-anchor="middle"
                       font-size="9.5" font-weight="800" fill="#ffffff" font-family="system-ui, sans-serif">${pctLabel}</text>`
              : ''}
          </g>
        `;
        angle = nextAngle;
      }

      const lyRow = legendStartY + idx * 22;
      if (lyRow < height - 10) {
        legend += `
          <g transform="translate(${legendX}, ${lyRow.toFixed(1)})">
            <rect x="0" y="-9" width="11" height="11" rx="2" fill="${color}" />
            <text x="16" y="0" font-size="10" font-weight="700" fill="#1e293b" font-family="system-ui, sans-serif">${escapeXml(item.label.slice(0, 14))}</text>
            <text x="16" y="10" font-size="8.5" fill="#64748b" font-family="system-ui, sans-serif">${escapeXml(formatPtBrNumber(item.value, { currency: isCurrency }))} (${pctLabel})</text>
          </g>
        `;
      }
    });
  }

  const borderStroke = printMode ? '#cbd5e1' : '#dbe2ea';
  return `
    <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${width} ${height}" class="xl-chart-svg" role="img" aria-label="${escapeXml(title)}">
      <rect x="0.5" y="0.5" width="${width - 1}" height="${height - 1}" rx="6" fill="#ffffff" stroke="${borderStroke}" />
      <text x="${(width / 2).toFixed(1)}" y="21" text-anchor="middle"
            font-size="13" font-weight="800" fill="#0f172a" font-family="system-ui, sans-serif">${escapeXml(title)}</text>
      ${slices}
      ${legend}
    </svg>
  `;
}

/** Despachante unificado para qualquer tipo de gráfico offline (Colunas, Linhas ou Pizza) */
export function renderChartSVG(chart, sourceSheet, opts = {}) {
  if (chart?.type === 'line') {
    return renderLineChartSVG(chart, sourceSheet, opts);
  }
  if (chart?.type === 'pie') {
    return renderPieChartSVG(chart, sourceSheet, opts);
  }
  return renderClusteredColumnChartSVG(chart, sourceSheet, opts);
}
