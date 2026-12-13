/**
 * challenges.js — Bloquinho com os 3 Exercícios de Fixação + Arquivos Pré-Carregados
 *
 * Contém:
 * - Factory dos arquivos pré-carregados (Exerc_Basico_2016 e modelo Lista de filmes)
 * - Definições e validação passo a passo automática dos 3 Exercícios de Fixação
 * - Modal do Bloquinho (na mesa 3D e no topo do PC) + Post-it recolhível dentro do Excel
 */

import { normalizeName, parsePtBrNumber } from './formula-engine.js';

const CHALLENGES_STORAGE_KEY = 'excelCozy3d_challenges_v1';

/** Cria a pasta de trabalho pré-carregada Exerc_Basico_2016 */
export function createExercBasicoWorkbook() {
  return {
    name: 'Exerc_Basico_2016',
    activeSheetIndex: 1, // Inicia em Planilha2 para o jogador ativar Fixa1 no Desafio 1!
    sheets: [
      {
        id: 'fixa1',
        name: 'Fixa1',
        zoom: 85, // Zoom inicial diferente de 100% para o Desafio 1 Etapa 3!
        defaultRowHeight: 20,
        rowHeights: {},
        colWidths: { 0: 130, 1: 110, 2: 110, 3: 110 },
        cells: {
          A1: 'Introdução ao Excel 2016',
          A3: 'Módulo', B3: 'Tópico', C3: 'Horas', D3: 'Status',
          A4: 'Módulo 1', B4: 'Interface e Zoom', C4: '2', D4: 'Em andamento',
          A5: 'Módulo 2', B5: 'Editando Planilhas', C5: '3', D5: 'Pendente',
          A6: 'Módulo 3', B6: 'Fórmulas PT-BR', C6: '4', D6: 'Pendente',
          A7: 'Total', C7: '=SOMA(C4:C6)'
        },
        styles: {
          A1: { bold: true, color: '#217346' },
          A3: { bold: true, bg: '#e2f2e9', border: true },
          B3: { bold: true, bg: '#e2f2e9', border: true },
          C3: { bold: true, bg: '#e2f2e9', border: true },
          D3: { bold: true, bg: '#e2f2e9', border: true },
          A7: { bold: true },
          C7: { bold: true }
        }
      },
      {
        id: 'planilha2',
        name: 'Planilha2',
        zoom: 100,
        defaultRowHeight: 20,
        rowHeights: {},
        colWidths: { 0: 135, 1: 92, 2: 102, 3: 98, 4: 48, 5: 112 },
        cells: {
          A1: 'Vendedor', B1: 'Data', C1: 'Valor', D1: 'Região', E1: 'UF', F1: 'Cidade',
          A2: 'Carlos Mendes', B2: '14/01/2013', C2: '18.450,00', D2: 'Sudeste', E2: 'SP', F2: 'Campinas',
          A3: 'Mariana Souza', B3: '19/01/2013', C3: '24.120,50', D3: 'Sul', E3: 'PR', F3: 'Curitiba',
          A4: 'João Ferreira', B4: '25/01/2013', C4: '15.890,00', D4: 'Nordeste', E4: 'PE', F4: 'Recife',
          A5: 'Ana Paula Lima', B5: '02/02/2013', C5: '31.200,00', D5: 'Sudeste', E5: 'RJ', F5: 'Niterói',
          A6: 'Pedro Rocha', B6: '08/02/2013', C6: '12.640,75', D6: 'Centro-Oeste', E6: 'GO', F6: 'Goiânia',
          A7: 'Fernanda Alves', B7: '14/02/2013', C7: '27.300,00', D7: 'Nordeste', E7: 'BA', F7: 'Salvador',
          A8: 'Lucas Martins', B8: '20/02/2013', C8: '19.750,20', D8: 'Sul', E8: 'RS', F8: 'Porto Alegre',
          A9: 'Juliana Costa', B9: '27/02/2013', C9: '41.900,00', D9: 'Sudeste', E9: 'MG', F9: 'Belo Horizonte',
          A10: 'Rafael Oliveira', B10: '04/03/2013', C10: '16.520,40', D10: 'Norte', E10: 'AM', F10: 'Manaus',
          A11: 'Patrícia Gomes', B11: '09/03/2013', C11: '29.840,00', D11: 'Sul', E11: 'SC', F11: 'Florianópolis',
          A12: 'Diego Santos', B12: '15/03/2013', C12: '22.110,90', D12: 'Nordeste', E12: 'CE', F12: 'Fortaleza'
        },
        styles: {
          A1: { bold: true, bg: '#217346', color: '#ffffff', border: true },
          B1: { bold: true, bg: '#217346', color: '#ffffff', border: true },
          C1: { bold: true, bg: '#217346', color: '#ffffff', border: true },
          D1: { bold: true, bg: '#217346', color: '#ffffff', border: true },
          E1: { bold: true, bg: '#217346', color: '#ffffff', border: true },
          F1: { bold: true, bg: '#217346', color: '#ffffff', border: true },
          C2: { currency: true }, C3: { currency: true }, C4: { currency: true },
          C5: { currency: true }, C6: { currency: true }, C7: { currency: true },
          C8: { currency: true }, C9: { currency: true }, C10: { currency: true },
          C11: { currency: true }, C12: { currency: true }
        }
      }
    ]
  };
}

/** Cria o modelo 'Lista de filmes' (encontrado em Arquivo -> Novo -> Pesquisar Modelos) */
export function createListaDeFilmesTemplate() {
  return {
    name: 'Lista de filmes',
    isTemplate: true,
    activeSheetIndex: 0,
    sheets: [
      {
        id: 'filmes',
        name: 'Lista de filmes',
        zoom: 100,
        defaultRowHeight: 22,
        rowHeights: { 1: 28, 2: 26 },
        colWidths: { 0: 130, 1: 160, 2: 110, 3: 80, 4: 90 },
        cells: {
          A1: 'LISTA DE FILMES',
          A2: 'Família:',
          B2: 'SILVA',
          A4: 'Título do Filme', B4: 'Gênero', C4: 'Diretor', D4: 'Ano', E4: 'Nota',
          A5: 'Interestelar', B5: 'Ficção Científica', C5: 'C. Nolan', D5: '2014', E5: '9,5',
          A6: 'Divertida Mente', B6: 'Animação', C6: 'P. Docter', D6: '2015', E6: '9,0',
          A7: 'O Auto da Compadecida', B7: 'Comédia', C7: 'G. Arraes', D7: '2000', E7: '10'
        },
        styles: {
          A1: { bold: true, color: '#217346' },
          A2: { bold: true, bg: '#fef3c7' },
          B2: { bold: true, bg: '#fef3c7', color: '#b45309', border: true },
          A4: { bold: true, bg: '#e2f2e9', border: true },
          B4: { bold: true, bg: '#e2f2e9', border: true },
          C4: { bold: true, bg: '#e2f2e9', border: true },
          D4: { bold: true, bg: '#e2f2e9', border: true },
          E4: { bold: true, bg: '#e2f2e9', border: true }
        }
      }
    ]
  };
}

export const CHALLENGES_DEF = [
  {
    id: 'desafio1',
    title: 'Desafio 1 — Exercício de Fixação 1',
    subtitle: 'Módulo 1: Introdução',
    steps: [
      { id: 'c1_open', label: '1. Abra a pasta de trabalho Exerc_Basico_2016.' },
      { id: 'c1_fixa1', label: '2. Ative a planilha Fixa1.' },
      { id: 'c1_zoom', label: '3. Configure o zoom para 100%.' },
      { id: 'c1_ribbon', label: '4. Configure a Faixa de Opções para "Exibir somente as guias".' },
      { id: 'c1_save_qat', label: '5. Salve a pasta de trabalho no botão de atalho (disquete).' },
      { id: 'c1_template', label: '6. Pesquise e abra o modelo Lista de filmes (Arquivo → Novo).' },
      { id: 'c1_martins', label: '7. Altere o nome da família para MARTINS.' },
      { id: 'c1_save_as', label: '8. Salve como "Filmes Familia Martins".' }
    ]
  },
  {
    id: 'desafio2',
    title: 'Desafio 2 — Exercício de Fixação 2',
    subtitle: 'Módulo 2: Editando a pasta ou planilha',
    steps: [
      { id: 'c2_open', label: '1. Abra a pasta de trabalho Exerc_Basico_2016.' },
      { id: 'c2_rename', label: '2. Renomeie Planilha2 para VendasPorRegião.' },
      { id: 'c2_select_rows', label: '3. Selecione as linhas 7, 9 e 11 juntas usando CTRL.' },
      { id: 'c2_row_height', label: '4. Altere a altura (das selecionadas ou de todas as linhas) para 25.' },
      { id: 'c2_insert_row2', label: '5. Adicione uma linha em branco após os títulos (linha 2).' },
      { id: 'c2_save', label: '6. Salve a pasta de trabalho.' }
    ]
  },
  {
    id: 'desafio3',
    title: 'Desafio 3 — Exercício de Fixação 3',
    subtitle: 'Continuação do Módulo 2',
    steps: [
      { id: 'c3_insert_row11', label: '1. Em VendasPorRegião, adicione uma linha após a linha 10.' },
      { id: 'c3_fill_row11', label: '2. Preencha A11:F11 (Renata Maldonado | 12/03/2013 | 52.367,88 | Nordeste | BA | Irecê).' },
      { id: 'c3_save_close', label: '3. Salve a pasta de trabalho e feche-a (Arquivo → Fechar).' }
    ]
  }
];

function cleanFileName(name) {
  return normalizeName(String(name ?? '').replace(/\.xlsx$/i, ''));
}

function isRowEmpty(sheet, rowNum) {
  for (let c = 0; c < 10; c++) {
    const colLetter = String.fromCharCode(65 + c);
    if (String(sheet.cells?.[`${colLetter}${rowNum}`] ?? '').trim() !== '') {
      return false;
    }
  }
  return true;
}

/**
 * Avaliador puro de progresso dos 3 desafios (usado na UI e nos testes automatizados Node.js).
 * Retorna { newlyCompletedSteps: string[], newlyCompletedChallenges: string[] }
 */
export function evaluateChallengesProgress(progressState, event, snapshot) {
  const newlyCompletedSteps = [];
  const newlyCompletedChallenges = [];

  const markStep = (challengeId, stepId) => {
    if (!progressState.completedSteps[challengeId]) {
      progressState.completedSteps[challengeId] = {};
    }
    if (!progressState.completedSteps[challengeId][stepId]) {
      progressState.completedSteps[challengeId][stepId] = true;
      newlyCompletedSteps.push(stepId);
    }
  };

  const wb = snapshot?.workbook || null;
  const wbName = wb ? cleanFileName(wb.name) : '';
  const activeSheet = wb ? wb.sheets[wb.activeSheetIndex] : null;
  const activeSheetNorm = activeSheet ? normalizeName(activeSheet.name) : '';
  const isExercBasico = wbName === 'EXERC_BASICO_2016';

  // ---------------- DESAFIO 1 ----------------
  if (isExercBasico) {
    markStep('desafio1', 'c1_open');
    if (activeSheetNorm === 'FIXA1') {
      markStep('desafio1', 'c1_fixa1');
      if (Number(activeSheet.zoom) === 100) {
        markStep('desafio1', 'c1_zoom');
      }
    }
    if (snapshot?.ribbonMode === 'tabs-only') {
      markStep('desafio1', 'c1_ribbon');
    }
    if (event?.type === 'save' && event?.source === 'qat') {
      markStep('desafio1', 'c1_save_qat');
    }
  }

  // Etapa 6: Pesquisar e abrir modelo Lista de filmes
  if (
    (event?.type === 'open_template' && normalizeName(event.templateName) === 'LISTA DE FILMES') ||
    wbName === 'LISTA DE FILMES' ||
    wb?.fromTemplate === 'Lista de filmes'
  ) {
    markStep('desafio1', 'c1_template');
  }

  // Etapa 7: Alterar nome da família para MARTINS (no modelo Lista de filmes ou cópia dele)
  if (wb && (wb.fromTemplate === 'Lista de filmes' || wbName === 'LISTA DE FILMES' || wbName.includes('FILMES'))) {
    const sh = wb.sheets[0];
    const hasMartins = Object.values(sh?.cells || {}).some((val) => {
      const n = normalizeName(val);
      return n === 'MARTINS' || n === 'FAMILIA MARTINS' || n.includes('MARTINS');
    });
    if (hasMartins) {
      markStep('desafio1', 'c1_martins');
    }
  }

  // Etapa 8: Salvar como "Filmes Familia Martins"
  if (event?.type === 'save_as' && cleanFileName(event.fileName) === 'FILMES FAMILIA MARTINS') {
    markStep('desafio1', 'c1_save_as');
  }

  // ---------------- DESAFIO 2 ----------------
  if (isExercBasico) {
    markStep('desafio2', 'c2_open');

    const vendasSheet = wb.sheets.find((s) => normalizeName(s.name) === 'VENDASPORREGIAO');
    if (vendasSheet) {
      markStep('desafio2', 'c2_rename');

      // Etapa 3: Selecionar linhas 7, 9 e 11 juntas com CTRL
      if (activeSheet === vendasSheet && Array.isArray(snapshot?.selectedRows)) {
        const rowsSet = new Set(snapshot.selectedRows);
        if (rowsSet.has(7) && rowsSet.has(9) && rowsSet.has(11)) {
          markStep('desafio2', 'c2_select_rows');
        }
      }

      // Etapa 4: Aceita TANTO alterar a altura das linhas 7, 9 e 11 QUANTO de todas as linhas para 25!
      const h7 = vendasSheet.rowHeights?.[7] ?? vendasSheet.defaultRowHeight;
      const h9 = vendasSheet.rowHeights?.[9] ?? vendasSheet.defaultRowHeight;
      const h11 = vendasSheet.rowHeights?.[11] ?? vendasSheet.defaultRowHeight;
      const allRows25 = Number(vendasSheet.defaultRowHeight) === 25;
      const selectedRows25 = Number(h7) === 25 && Number(h9) === 25 && Number(h11) === 25;
      if (allRows25 || selectedRows25) {
        markStep('desafio2', 'c2_row_height');
      }

      // Etapa 5: Linha em branco após os títulos (linha 2 vazia, linha 1 = Vendedor, linha 3 preenchida)
      if (
        normalizeName(vendasSheet.cells?.A1) === 'VENDEDOR' &&
        isRowEmpty(vendasSheet, 2) &&
        String(vendasSheet.cells?.A3 ?? '').trim() !== ''
      ) {
        markStep('desafio2', 'c2_insert_row2');
      }

      // Etapa 6: Salvar a pasta de trabalho (após renomear e editar)
      const c2 = progressState.completedSteps.desafio2 || {};
      if (
        (event?.type === 'save' || event?.type === 'save_as') &&
        c2.c2_rename &&
        c2.c2_row_height &&
        c2.c2_insert_row2
      ) {
        markStep('desafio2', 'c2_save');
      }
    }
  }

  // ---------------- DESAFIO 3 ----------------
  if (isExercBasico && activeSheetNorm === 'VENDASPORREGIAO') {
    // Etapa 1: Adicionar linha após a linha 10 (inseriu linha 11)
    if (event?.type === 'insert_row' && Number(event.insertedRow) === 11) {
      markStep('desafio3', 'c3_insert_row11');
    }

    // Etapa 2: Dados exatos em A11:F11
    const c = activeSheet.cells || {};
    const a11Ok = normalizeName(c.A11) === 'RENATA MALDONADO';
    const b11Ok = String(c.B11 ?? '').trim() === '12/03/2013';
    const c11Num = parsePtBrNumber(c.C11);
    const c11Ok = !Number.isNaN(c11Num) && Math.abs(c11Num - 52367.88) < 0.01;
    const d11Ok = normalizeName(c.D11) === 'NORDESTE';
    const e11Ok = normalizeName(c.E11) === 'BA';
    const f11Ok = normalizeName(c.F11) === 'IRECE';

    if (a11Ok && b11Ok && c11Ok && d11Ok && e11Ok && f11Ok) {
      // Se o jogador já preencheu a linha 11 corretamente, garante também o marco de inserção caso tenha vindo de arquivo pronto
      if (!progressState.completedSteps.desafio3?.c3_insert_row11 && event?.type === 'cell_edit') {
        // Mantém exigência de inserção explícita se ainda não inseriu; mas se já inseriu antes, fica tudo ok
      }
      markStep('desafio3', 'c3_fill_row11');
    }

    // Marca que salvou com A11:F11 preenchidos
    if ((event?.type === 'save' || event?.type === 'save_as') && progressState.completedSteps.desafio3?.c3_fill_row11) {
      progressState.meta.c3SavedWithData = true;
    }
  }

  // Etapa 3 do Desafio 3: Salvar e Fechar a pasta de trabalho
  if (
    event?.type === 'close_workbook' &&
    cleanFileName(event.fileName) === 'EXERC_BASICO_2016' &&
    progressState.completedSteps.desafio3?.c3_fill_row11 &&
    progressState.meta.c3SavedWithData
  ) {
    markStep('desafio3', 'c3_save_close');
  }

  // Verifica desafios recém-completados
  for (const ch of CHALLENGES_DEF) {
    const map = progressState.completedSteps[ch.id] || {};
    const allDone = ch.steps.every((s) => Boolean(map[s.id]));
    if (allDone && !progressState.completedChallenges[ch.id]) {
      progressState.completedChallenges[ch.id] = true;
      newlyCompletedChallenges.push(ch.id);
    }
  }

  return { newlyCompletedSteps, newlyCompletedChallenges };
}

export class ChallengesManager {
  constructor(audio, { onEnterPc } = {}) {
    this.audio = audio;
    this.onEnterPc = onEnterPc;
    this.excel = null;
    this.state = this.loadState();

    this.dom = {
      modal: document.getElementById('challenges-modal'),
      cards: document.getElementById('challenges-cards'),
      postit: document.getElementById('challenge-postit'),
      postitTitle: document.getElementById('postit-title'),
      postitSteps: document.getElementById('postit-steps')
    };

    this.bindEvents();
    this.renderAll();
  }

  attachExcel(excel) {
    this.excel = excel;
  }

  loadState() {
    const defaults = {
      activeChallengeId: null,
      completedSteps: { desafio1: {}, desafio2: {}, desafio3: {} },
      completedChallenges: {},
      meta: { c3SavedWithData: false }
    };
    try {
      const raw = localStorage.getItem(CHALLENGES_STORAGE_KEY);
      if (!raw) return defaults;
      const parsed = JSON.parse(raw);
      return {
        ...defaults,
        ...parsed,
        completedSteps: { ...defaults.completedSteps, ...(parsed.completedSteps || {}) },
        completedChallenges: { ...(parsed.completedChallenges || {}) },
        meta: { ...defaults.meta, ...(parsed.meta || {}) }
      };
    } catch {
      return defaults;
    }
  }

  saveState() {
    try {
      localStorage.setItem(CHALLENGES_STORAGE_KEY, JSON.stringify(this.state));
    } catch {
      // ignora
    }
  }

  bindEvents() {
    document.getElementById('btn-hud-challenges')?.addEventListener('click', () => this.openModal());
    document.getElementById('btn-pc-challenges')?.addEventListener('click', () => this.openModal());

    document.querySelectorAll('[data-close-overlay="challenges-modal"]').forEach((el) => {
      el.addEventListener('click', () => this.closeModal());
    });

    document.getElementById('btn-free-mode')?.addEventListener('click', () => {
      this.audio?.playClick();
      this.state.activeChallengeId = null;
      this.saveState();
      this.closeModal();
      this.renderPostit();
      this.onEnterPc?.();
    });

    document.getElementById('btn-reset-challenges')?.addEventListener('click', () => {
      this.audio?.playClick();
      this.resetAll();
      this.excel?.resetFilesToDefault();
      this.excel?.showToast('Arquivos e desafios restaurados ao estado inicial.');
    });

    document.getElementById('btn-postit-collapse')?.addEventListener('click', (e) => {
      e.stopPropagation();
      this.audio?.playClick();
      this.setPostitCollapsed(!this.dom.postit?.classList.contains('collapsed'));
    });

    document.getElementById('btn-postit-close')?.addEventListener('click', (e) => {
      e.stopPropagation();
      this.audio?.playClick();
      this.state.activeChallengeId = null;
      this.saveState();
      this.renderPostit();
    });

    this.bindPostitDrag();
  }

  setPostitCollapsed(collapsed) {
    if (!this.dom.postit || this.dom.postit.classList.contains('hidden')) return;
    this.dom.postit.classList.toggle('collapsed', Boolean(collapsed));
    const btn = document.getElementById('btn-postit-collapse');
    if (btn) btn.textContent = collapsed ? '▸' : '▾';
  }

  bindPostitDrag() {
    const postit = this.dom.postit;
    const header = postit?.querySelector('.postit-header');
    const stage = document.getElementById('excel-sheet-stage');
    if (!postit || !header || !stage) return;

    let pointerId = null;
    let startX = 0;
    let startY = 0;
    let origLeft = 0;
    let origTop = 0;
    let moved = false;

    header.addEventListener('pointerdown', (e) => {
      if (e.target.closest('button')) return;
      pointerId = e.pointerId;
      moved = false;
      header.setPointerCapture?.(e.pointerId);

      const pRect = postit.getBoundingClientRect();
      const sRect = stage.getBoundingClientRect();
      origLeft = pRect.left - sRect.left;
      origTop = pRect.top - sRect.top;
      startX = e.clientX;
      startY = e.clientY;
    });

    header.addEventListener('pointermove', (e) => {
      if (e.pointerId !== pointerId) return;
      const dx = e.clientX - startX;
      const dy = e.clientY - startY;
      if (!moved && Math.hypot(dx, dy) > 6) {
        moved = true;
        postit.classList.add('dragging');
      }
      if (!moved) return;

      const sRect = stage.getBoundingClientRect();
      const maxL = Math.max(4, sRect.width - postit.offsetWidth - 4);
      const maxT = Math.max(4, sRect.height - postit.offsetHeight - 4);
      const nextL = Math.max(4, Math.min(maxL, origLeft + dx));
      const nextT = Math.max(4, Math.min(maxT, origTop + dy));
      postit.style.left = `${Math.round(nextL)}px`;
      postit.style.top = `${Math.round(nextT)}px`;
      postit.style.right = 'auto';
    });

    const endDrag = (e) => {
      if (e.pointerId !== pointerId) return;
      pointerId = null;
      postit.classList.remove('dragging');
      // 1 toque na pílula recolhida expande rapidamente
      if (!moved && postit.classList.contains('collapsed')) {
        this.audio?.playClick();
        this.setPostitCollapsed(false);
      }
    };
    header.addEventListener('pointerup', endDrag);
    header.addEventListener('pointercancel', endDrag);
  }

  openModal() {
    this.audio?.playPageFlip();
    this.renderModalCards();
    this.dom.modal?.classList.remove('hidden');
  }

  closeModal() {
    this.audio?.playClick();
    this.dom.modal?.classList.add('hidden');
  }

  activateChallenge(challengeId) {
    this.audio?.playClick();
    this.state.activeChallengeId = challengeId;
    this.saveState();
    this.closeModal();
    this.dom.postit?.classList.remove('collapsed');
    this.renderAll();
    this.onEnterPc?.();
  }

  notify(event, snapshot) {
    const { newlyCompletedSteps, newlyCompletedChallenges } = evaluateChallengesProgress(
      this.state,
      event,
      snapshot
    );
    if (newlyCompletedSteps.length > 0 || newlyCompletedChallenges.length > 0) {
      this.saveState();
      this.renderAll();
      if (newlyCompletedChallenges.length > 0) {
        const ch = CHALLENGES_DEF.find((c) => c.id === newlyCompletedChallenges[0]);
        this.audio?.playChallengeComplete();
        this.excel?.showToast(`🏆 ${ch?.title || 'Desafio'} concluído com sucesso!`);
      } else {
        this.audio?.playStepDone();
      }
    }
  }

  resetAll() {
    this.state = {
      activeChallengeId: null,
      completedSteps: { desafio1: {}, desafio2: {}, desafio3: {} },
      completedChallenges: {},
      meta: { c3SavedWithData: false }
    };
    this.saveState();
    this.renderAll();
  }

  renderAll() {
    this.renderModalCards();
    this.renderPostit();
  }

  renderModalCards() {
    if (!this.dom.cards) return;
    this.dom.cards.innerHTML = '';

    for (const ch of CHALLENGES_DEF) {
      const doneMap = this.state.completedSteps[ch.id] || {};
      const doneCount = ch.steps.filter((s) => doneMap[s.id]).length;
      const isComplete = Boolean(this.state.completedChallenges[ch.id]);

      const card = document.createElement('div');
      card.className = `challenge-card ${isComplete ? 'completed' : ''}`;
      card.innerHTML = `
        <div class="challenge-card-head">
          <span class="challenge-badge">${isComplete ? '✓ Concluído' : `${doneCount}/${ch.steps.length} etapas`}</span>
        </div>
        <h3>${ch.title}</h3>
        <ul>
          ${ch.steps
            .map((s) => `<li class="${doneMap[s.id] ? 'done' : ''}">${doneMap[s.id] ? '✓' : '○'} ${s.label}</li>`)
            .join('')}
        </ul>
      `;

      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'excel-primary-btn';
      btn.setAttribute('data-start-challenge', ch.id);
      btn.textContent = isComplete ? 'Revisar no PC' : 'Ativar e Ir ao PC';
      btn.addEventListener('click', () => this.activateChallenge(ch.id));
      card.appendChild(btn);

      this.dom.cards.appendChild(card);
    }
  }

  renderPostit() {
    if (!this.dom.postit) return;
    const ch = CHALLENGES_DEF.find((c) => c.id === this.state.activeChallengeId);
    if (!ch) {
      this.dom.postit.classList.add('hidden');
      return;
    }

    const doneMap = this.state.completedSteps[ch.id] || {};
    const doneCount = ch.steps.filter((s) => doneMap[s.id]).length;
    this.dom.postitTitle.textContent = `${ch.title.split('—')[0].trim()} (${doneCount}/${ch.steps.length})`;
    this.dom.postitSteps.innerHTML = ch.steps
      .map(
        (s) => `
        <li class="postit-step ${doneMap[s.id] ? 'done' : ''}">
          <span>${doneMap[s.id] ? '✓' : '☐'}</span>
          <span>${s.label}</span>
        </li>
      `
      )
      .join('');
    this.dom.postit.classList.remove('hidden');
  }
}
