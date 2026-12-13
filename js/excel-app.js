/**
 * excel-app.js — Excel Desktop PT-BR Completo (A–Z × 1–50)
 *
 * Recursos:
 * - Barra de Acesso Rápido (Salvar, Desfazer, Refazer)
 * - Faixa de Opções configurável ("Mostrar guias e comandos" / "Exibir somente as guias")
 * - Backstage Arquivo (Abrir, Novo / Pesquisar Modelos com 'Lista de filmes', Salvar, Salvar Como, Fechar)
 * - Grade A–Z × 1–50 com motor real de fórmulas PT-BR (formula-engine.js)
 * - Seleção múltipla de linhas não adjacentes com CTRL (ex.: linhas 7, 9 e 11)
 * - Altura da Linha exata (ex.: 25), Inserir/Excluir Linhas e Colunas, Abas e Zoom funcional (50%–200%)
 * - Persistência automática de todos os arquivos simulados no localStorage
 */

import {
  colIndexToLetter,
  colLetterToIndex,
  parseCellRef,
  expandRange,
  evaluateCell,
  parsePtBrNumber,
  formatPtBrNumber,
  normalizeName
} from './formula-engine.js';
import {
  createExercBasicoWorkbook,
  createListaDeFilmesTemplate
} from './challenges.js';

const FILES_STORAGE_KEY = 'excelCozy3d_files_v1';
const COLS_COUNT = 26; // A..Z
const ROWS_COUNT = 50; // 1..50

function deepClone(obj) {
  return JSON.parse(JSON.stringify(obj));
}

function createBlankWorkbook(name = 'Pasta1') {
  return {
    name,
    activeSheetIndex: 0,
    sheets: [
      {
        id: `sheet_${Date.now()}`,
        name: 'Planilha1',
        zoom: 100,
        defaultRowHeight: 20,
        rowHeights: {},
        colWidths: {},
        cells: {},
        styles: {}
      }
    ]
  };
}

export class ExcelDesktopApp {
  constructor({ audio, challenges, onStandUp, onWorkbookChanged = null }) {
    this.audio = audio;
    this.challenges = challenges;
    this.onStandUp = onStandUp;
    this.onWorkbookChanged = onWorkbookChanged;
    this.inputOverlay = null;

    this.files = this.loadFiles();
    this.workbook = deepClone(this.files['Exerc_Basico_2016'] || createBlankWorkbook());
    this.isDirty = false;

    this.activeTab = 'inicio';
    this.ribbonMode = 'full'; // 'full' | 'tabs-only'

    // Seleção
    this.activeCell = 'A1';
    this.selection = {
      type: 'cell', // 'cell' | 'range' | 'rows' | 'cols' | 'all'
      cells: ['A1'],
      rangeStart: 'A1',
      rangeEnd: 'A1',
      rows: [],
      cols: []
    };
    this.dragRange = null;

    // Edição de célula
    this.isEditing = false;
    this.editBuffer = '';
    this.clipboard = null;

    // Histórico Undo/Redo
    this.undoStack = [];
    this.redoStack = [];

    // Diálogo customizado ou busca no Backstage (nunca abre teclado nativo!)
    this.activeDialog = null; // null | { title, label, value, hint, numericOnly, onConfirm }
    this.backstagePane = 'abrir';
    this.templateSearchQuery = '';
    this.backstageSearchActive = false;
    this.contextTarget = null;
    this.toastTimer = null;

    this.cacheDom();
    this.bindEvents();
    this.renderAll();
  }

  attachInputOverlay(overlay) {
    this.inputOverlay = overlay;
  }

  cacheDom() {
    this.dom = {
      filename: document.getElementById('excel-filename'),
      dirtyDot: document.getElementById('excel-dirty-dot'),
      ribbon: document.getElementById('excel-ribbon'),
      ribbonBody: document.getElementById('ribbon-body'),
      ribbonOptionsMenu: document.getElementById('ribbon-options-menu'),
      namebox: document.getElementById('excel-namebox'),
      formulaDisplay: document.getElementById('excel-formula-display'),
      formulaText: document.getElementById('excel-formula-text'),
      formulaCursor: document.getElementById('excel-formula-cursor'),
      gridViewport: document.getElementById('excel-grid-viewport'),
      zoomLayer: document.getElementById('excel-zoom-layer'),
      thead: document.getElementById('excel-thead'),
      tbody: document.getElementById('excel-tbody'),
      emptyWs: document.getElementById('excel-empty-workspace'),
      statusMode: document.getElementById('excel-status-mode'),
      sheetTabs: document.getElementById('excel-sheet-tabs'),
      selectionSummary: document.getElementById('excel-selection-summary'),
      zoomSlider: document.getElementById('zoom-slider'),
      zoomValue: document.getElementById('btn-zoom-value'),
      backstage: document.getElementById('backstage-overlay'),
      backstageContent: document.getElementById('backstage-content'),
      contextMenu: document.getElementById('context-menu'),
      dialog: document.getElementById('excel-dialog'),
      dialogTitle: document.getElementById('excel-dialog-title'),
      dialogLabel: document.getElementById('excel-dialog-label'),
      dialogValue: document.getElementById('excel-dialog-value'),
      dialogHint: document.getElementById('excel-dialog-hint'),
      toast: document.getElementById('excel-toast')
    };
  }

  /* ========================================================================
     SISTEMA DE ARQUIVOS SIMULADO (localStorage)
     ======================================================================== */
  loadFiles() {
    const base = {
      Exerc_Basico_2016: createExercBasicoWorkbook()
    };
    try {
      const raw = localStorage.getItem(FILES_STORAGE_KEY);
      if (!raw) return base;
      const parsed = JSON.parse(raw);
      return { ...base, ...parsed };
    } catch {
      return base;
    }
  }

  persistFiles() {
    try {
      localStorage.setItem(FILES_STORAGE_KEY, JSON.stringify(this.files));
    } catch {
      // ignora
    }
  }

  resetFilesToDefault() {
    this.files = {
      Exerc_Basico_2016: createExercBasicoWorkbook()
    };
    this.persistFiles();
    this.openWorkbookByName('Exerc_Basico_2016', false);
  }

  getActiveSheet() {
    if (!this.workbook) return null;
    return this.workbook.sheets[this.workbook.activeSheetIndex] || this.workbook.sheets[0] || null;
  }

  onFocusEnter() {
    this.renderAll();
    this.notifyChallenges({ type: 'focus_pc' });
  }

  /* ========================================================================
     BIND DE EVENTOS DA INTERFACE DO EXCEL DESKTOP
     ======================================================================== */
  bindEvents() {
    // Barra de Acesso Rápido
    document.getElementById('qat-save')?.addEventListener('click', () => {
      this.audio?.playClick();
      this.saveCurrentWorkbook('qat');
    });
    document.getElementById('qat-undo')?.addEventListener('click', () => {
      this.audio?.playClick();
      this.undo();
    });
    document.getElementById('qat-redo')?.addEventListener('click', () => {
      this.audio?.playClick();
      this.redo();
    });

    // Levantar do PC
    document.getElementById('btn-stand-up')?.addEventListener('click', () => {
      this.audio?.playClick();
      this.closeContextMenu();
      this.closeBackstage();
      this.onStandUp?.();
    });

    // Opções de Exibição da Faixa de Opções
    const btnRibbonOpt = document.getElementById('btn-ribbon-options');
    btnRibbonOpt?.addEventListener('click', (e) => {
      e.stopPropagation();
      this.audio?.playClick();
      this.dom.ribbonOptionsMenu?.classList.toggle('hidden');
    });

    this.dom.ribbonOptionsMenu?.querySelectorAll('[data-ribbon-mode]').forEach((btn) => {
      btn.addEventListener('click', () => {
        this.audio?.playClick();
        const mode = btn.getAttribute('data-ribbon-mode');
        this.setRibbonMode(mode);
        this.dom.ribbonOptionsMenu?.classList.add('hidden');
      });
    });

    // Guias da Faixa de Opções
    document.querySelectorAll('.ribbon-tab').forEach((tab) => {
      tab.addEventListener('click', () => {
        this.audio?.playClick();
        const id = tab.getAttribute('data-tab');
        if (id === 'arquivo') {
          this.openBackstage('abrir');
          return;
        }
        this.activeTab = id;
        document.querySelectorAll('.ribbon-tab').forEach((t) => {
          const active = t.getAttribute('data-tab') === id;
          t.classList.toggle('active', active);
          t.setAttribute('aria-selected', String(active));
        });
        this.renderRibbonBody();
      });
    });

    // Barra de Fórmulas
    this.dom.formulaDisplay?.addEventListener('click', () => {
      if (!this.workbook) return;
      this.audio?.playClick();
      this.startCellEditing(true);
      this.inputOverlay?.showKeyboard();
    });

    document.getElementById('btn-formula-cancel')?.addEventListener('click', () => {
      this.audio?.playClick();
      this.cancelCellEditing();
    });

    document.getElementById('btn-formula-commit')?.addEventListener('click', () => {
      this.audio?.playClick();
      this.commitCellEditing();
    });

    // Botão dedicado de Clique Direito (Mouse Híbrido)
    document.getElementById('btn-right-click')?.addEventListener('click', (e) => {
      e.stopPropagation();
      this.audio?.playClick();
      const rect = e.currentTarget.getBoundingClientRect();
      this.openContextMenuForSelection(Math.min(rect.left, window.innerWidth - 190), rect.bottom + 4);
    });

    // Botões do Workspace vazio
    document.getElementById('btn-empty-open')?.addEventListener('click', () => this.openBackstage('abrir'));
    document.getElementById('btn-empty-new')?.addEventListener('click', () => this.openBackstage('novo'));

    // Adicionar nova planilha (+)
    document.getElementById('btn-excel-add-sheet')?.addEventListener('click', () => {
      this.audio?.playClick();
      this.addSheet();
    });

    // Controle de Zoom
    document.getElementById('btn-zoom-out')?.addEventListener('click', () => {
      this.audio?.playClick();
      this.setZoom((this.getActiveSheet()?.zoom || 100) - 5);
    });
    document.getElementById('btn-zoom-in')?.addEventListener('click', () => {
      this.audio?.playClick();
      this.setZoom((this.getActiveSheet()?.zoom || 100) + 5);
    });
    this.dom.zoomSlider?.addEventListener('input', (e) => {
      this.setZoom(Number(e.target.value));
    });
    this.dom.zoomValue?.addEventListener('click', () => {
      if (!this.workbook) return;
      this.audio?.playClick();
      this.openDialog({
        title: 'Zoom',
        label: 'Porcentagem de zoom (50 a 200):',
        initialValue: '100',
        hint: 'Digite 100 no mini-teclado e clique em OK.',
        numericOnly: true,
        onConfirm: (val) => {
          const num = parseInt(val, 10);
          if (!Number.isNaN(num)) this.setZoom(num);
        }
      });
    });

    // Backstage Arquivo
    document.getElementById('btn-backstage-back')?.addEventListener('click', () => {
      this.audio?.playClick();
      this.closeBackstage();
    });

    document.querySelectorAll('.bs-nav-btn[data-bs-pane]').forEach((btn) => {
      btn.addEventListener('click', () => {
        this.audio?.playClick();
        this.openBackstage(btn.getAttribute('data-bs-pane'));
      });
    });

    document.querySelectorAll('.bs-nav-btn[data-bs-action]').forEach((btn) => {
      btn.addEventListener('click', () => {
        this.audio?.playClick();
        const act = btn.getAttribute('data-bs-action');
        if (act === 'salvar') {
          this.closeBackstage();
          this.saveCurrentWorkbook('backstage');
        } else if (act === 'salvar-como') {
          this.closeBackstage();
          this.promptSaveAs();
        } else if (act === 'fechar') {
          this.closeBackstage();
          this.closeWorkbook();
        }
      });
    });

    // Diálogo interno do Excel
    document.getElementById('excel-dialog-close')?.addEventListener('click', () => this.closeDialog());
    document.getElementById('excel-dialog-cancel')?.addEventListener('click', () => this.closeDialog());
    document.getElementById('excel-dialog-ok')?.addEventListener('click', () => this.confirmDialog());

    // Fecha menus suspensos ao clicar fora
    document.addEventListener('pointerdown', (e) => {
      if (this.dom.contextMenu && !this.dom.contextMenu.classList.contains('hidden')) {
        if (!this.dom.contextMenu.contains(e.target)) {
          this.closeContextMenu();
        }
      }
      if (this.dom.ribbonOptionsMenu && !this.dom.ribbonOptionsMenu.classList.contains('hidden')) {
        if (!this.dom.ribbonOptionsMenu.contains(e.target) && e.target !== btnRibbonOpt) {
          this.dom.ribbonOptionsMenu.classList.add('hidden');
        }
      }
    });
  }

  setRibbonMode(mode) {
    this.ribbonMode = mode === 'tabs-only' ? 'tabs-only' : 'full';
    this.dom.ribbon?.classList.toggle('tabs-only', this.ribbonMode === 'tabs-only');
    this.dom.ribbonOptionsMenu?.querySelectorAll('[data-ribbon-mode]').forEach((btn) => {
      btn.classList.toggle('active', btn.getAttribute('data-ribbon-mode') === this.ribbonMode);
    });
    this.showToast(
      this.ribbonMode === 'tabs-only'
        ? 'Faixa de Opções: Exibir somente as guias'
        : 'Faixa de Opções: Mostrar guias e comandos'
    );
    this.notifyChallenges({ type: 'ribbon_mode', mode: this.ribbonMode });
  }

  /* ========================================================================
     RENDERIZAÇÃO DA FAIXA DE OPÇÕES, GRADE E STATUS
     ======================================================================== */
  renderAll() {
    this.renderTitlebar();
    this.renderRibbonBody();
    this.renderFormulaBar();
    this.renderGrid();
    this.renderStatusBar();
  }

  renderTitlebar() {
    if (!this.workbook) {
      this.dom.filename.textContent = 'Sem pasta aberta';
      this.dom.dirtyDot.classList.add('hidden');
      return;
    }
    const name = this.workbook.name.endsWith('.xlsx') ? this.workbook.name : `${this.workbook.name}.xlsx`;
    this.dom.filename.textContent = name;
    this.dom.dirtyDot.classList.toggle('hidden', !this.isDirty);
  }

  renderRibbonBody() {
    const body = this.dom.ribbonBody;
    if (!body) return;
    body.innerHTML = '';

    const sheet = this.getActiveSheet();
    const style = sheet?.styles?.[this.activeCell] || {};

    const addGroup = (buttons) => {
      const grp = document.createElement('div');
      grp.className = 'ribbon-group';
      for (const b of buttons) {
        const btn = document.createElement('button');
        btn.type = 'button';
        btn.className = `rb-btn ${b.active ? 'is-active' : ''}`;
        btn.title = b.title || b.label;
        btn.innerHTML = b.html || b.label;
        btn.addEventListener('click', () => {
          this.audio?.playClick();
          b.onClick();
        });
        grp.appendChild(btn);
      }
      body.appendChild(grp);
    };

    if (this.activeTab === 'inicio') {
      addGroup([
        { label: 'Copiar', title: 'Copiar (Ctrl+C)', onClick: () => this.copySelection() },
        { label: 'Colar', title: 'Colar (Ctrl+V)', onClick: () => this.pasteSelection() }
      ]);
      addGroup([
        { label: '<b>N</b>', html: '<b>N</b>', active: Boolean(style.bold), title: 'Negrito (Ctrl+N)', onClick: () => this.toggleStyle('bold') },
        { label: '<i>I</i>', html: '<i>I</i>', active: Boolean(style.italic), title: 'Itálico (Ctrl+I)', onClick: () => this.toggleStyle('italic') },
        {
          html: '<span class="rb-color-dot" style="background:#fef08a"></span>Fundo',
          title: 'Cor de preenchimento',
          onClick: () => this.cycleFillColor()
        },
        {
          html: '<span class="rb-color-dot" style="background:#217346"></span>Cor',
          title: 'Cor da fonte',
          onClick: () => this.cycleTextColor()
        },
        { label: 'Bordas', active: Boolean(style.border), onClick: () => this.toggleStyle('border') }
      ]);
      addGroup([
        { label: 'Quebrar Texto', active: Boolean(style.wrap), title: 'Quebrar texto (Alt+Enter)', onClick: () => this.toggleStyle('wrap') },
        { label: 'R$', active: Boolean(style.currency), title: 'Formato Moeda (R$)', onClick: () => this.toggleStyle('currency') }
      ]);
      addGroup([
        { label: '+ Linha', title: 'Inserir linha acima da seleção', onClick: () => this.insertRowAtSelection('above') },
        { label: '+ Linha Abaixo', title: 'Inserir linha abaixo da seleção', onClick: () => this.insertRowAtSelection('below') },
        { label: '− Excluir Linha', title: 'Excluir linha selecionada', onClick: () => this.deleteSelectedRow() },
        { label: '+ Coluna', title: 'Inserir coluna à esquerda', onClick: () => this.insertColAtSelection() },
        { label: '↕ Altura da Linha', title: 'Definir altura exata da linha (ex.: 25)', onClick: () => this.promptRowHeight() }
      ]);
    } else if (this.activeTab === 'inserir') {
      addGroup([
        { label: '+ Linha Acima', onClick: () => this.insertRowAtSelection('above') },
        { label: '+ Linha Abaixo', onClick: () => this.insertRowAtSelection('below') },
        { label: '+ Coluna', onClick: () => this.insertColAtSelection() },
        { label: '+ Nova Planilha', onClick: () => this.addSheet() }
      ]);
    } else if (this.activeTab === 'layout') {
      addGroup([
        { label: '↕ Altura da Linha', onClick: () => this.promptRowHeight() },
        { label: 'Bordas', onClick: () => this.toggleStyle('border') },
        { label: 'Orientação: Paisagem', onClick: () => this.showToast('Layout configurado para Paisagem.') }
      ]);
    } else if (this.activeTab === 'formulas') {
      addGroup([
        { label: 'Σ SOMA', onClick: () => this.insertQuickFormula('SOMA') },
        { label: 'MÉDIA', onClick: () => this.insertQuickFormula('MÉDIA') },
        { label: 'MÁXIMO', onClick: () => this.insertQuickFormula('MÁXIMO') },
        { label: 'MÍNIMO', onClick: () => this.insertQuickFormula('MÍNIMO') },
        { label: 'SE', onClick: () => this.insertQuickFormula('SE') },
        { label: 'CONT.SE', onClick: () => this.insertQuickFormula('CONT.SE') }
      ]);
    } else if (this.activeTab === 'exibir') {
      addGroup([
        { label: 'Zoom 100%', onClick: () => this.setZoom(100) },
        { label: 'Somente Guias', active: this.ribbonMode === 'tabs-only', onClick: () => this.setRibbonMode(this.ribbonMode === 'tabs-only' ? 'full' : 'tabs-only') }
      ]);
    }
  }

  renderFormulaBar() {
    if (!this.workbook) {
      this.dom.namebox.textContent = '—';
      this.dom.formulaText.textContent = '';
      this.dom.formulaDisplay.classList.remove('editing');
      this.dom.formulaCursor.classList.add('hidden');
      this.inputOverlay?.updateFormulaAutocomplete('', false);
      return;
    }

    const sheet = this.getActiveSheet();
    let label = this.activeCell;
    if (this.selection.type === 'range' && this.selection.rangeStart && this.selection.rangeEnd) {
      label = `${this.selection.rangeStart}:${this.selection.rangeEnd}`;
    } else if (this.selection.type === 'rows' && this.selection.rows.length > 0) {
      label = this.selection.rows.map((r) => `${r}:${r}`).join(';');
    } else if (this.selection.type === 'cols' && this.selection.cols.length > 0) {
      label = this.selection.cols.map((c) => `${colIndexToLetter(c)}:${colIndexToLetter(c)}`).join(';');
    } else if (this.selection.type === 'all') {
      label = 'A1:Z50';
    }
    this.dom.namebox.textContent = label;

    const raw = this.isEditing ? this.editBuffer : (sheet?.cells?.[this.activeCell] ?? '');
    this.dom.formulaText.textContent = String(raw).replace(/\n/g, ' ↵ ');
    this.dom.formulaDisplay.classList.toggle('editing', this.isEditing);
    this.dom.formulaCursor.classList.toggle('hidden', !this.isEditing);
    this.dom.statusMode.textContent = this.isEditing ? 'Editando' : 'Pronto';
    this.inputOverlay?.updateFormulaAutocomplete(this.editBuffer, this.isEditing);
  }

  /** Helper de Toque Longo (~450ms) para abrir menu de Clique Direito no celular */
  attachLongPress(el, onLongPress) {
    let timer = null;
    let sx = 0;
    let sy = 0;

    const clear = () => {
      if (timer) {
        clearTimeout(timer);
        timer = null;
      }
    };

    el.addEventListener('pointerdown', (e) => {
      if (e.button === 2) return;
      if (e.target?.getAttribute?.('data-range-handle')) return;
      sx = e.clientX;
      sy = e.clientY;
      clear();
      timer = setTimeout(() => {
        timer = null;
        this.audio?.playLongPress();
        onLongPress(sx, sy);
      }, 450);
    });

    el.addEventListener('pointermove', (e) => {
      if (!timer) return;
      if (Math.hypot(e.clientX - sx, e.clientY - sy) > 10) clear();
    });

    el.addEventListener('pointerup', clear);
    el.addEventListener('pointercancel', clear);
  }

  /** Inicia seleção de intervalo tátil arrastando a alça verde da célula ativa */
  startRangeHandleDrag(e, startCellId) {
    e.stopPropagation();
    e.preventDefault();
    const pointerId = e.pointerId;
    this.audio?.playClick();

    const onMove = (ev) => {
      if (ev.pointerId !== pointerId) return;
      const hit = document.elementFromPoint(ev.clientX, ev.clientY);
      const cellEl = hit?.closest?.('[data-xl-cell]');
      const endId = cellEl?.getAttribute?.('data-xl-cell');
      if (!endId) return;
      if (this.selection.type === 'range' && this.selection.rangeEnd === endId) return;
      this.selectCellRange(startCellId, endId);
    };

    const onUp = (ev) => {
      if (ev.pointerId !== pointerId) return;
      window.removeEventListener('pointermove', onMove);
      window.removeEventListener('pointerup', onUp);
      window.removeEventListener('pointercancel', onUp);
    };

    window.addEventListener('pointermove', onMove);
    window.addEventListener('pointerup', onUp);
    window.addEventListener('pointercancel', onUp);
  }

  selectCellRange(startId, endId) {
    const cells = expandRange(`${startId}:${endId}`);
    if (cells.length <= 1) {
      this.activeCell = startId;
      this.selection = { type: 'cell', cells: [startId], rangeStart: startId, rangeEnd: startId, rows: [], cols: [] };
    } else {
      this.activeCell = startId;
      this.selection = { type: 'range', cells, rangeStart: startId, rangeEnd: endId, rows: [], cols: [] };
    }
    this.renderAll();
  }

  applyFormulaSuggestion(fnToken) {
    if (!this.isEditing) {
      this.isEditing = true;
      this.editBuffer = `=${fnToken}`;
    } else {
      const m = /(^=|[+\-*/(;:\s])([A-Za-zÀ-ÿ.]*)$/.exec(this.editBuffer);
      if (m) {
        const prefixLen = m[2].length;
        this.editBuffer = this.editBuffer.slice(0, this.editBuffer.length - prefixLen) + fnToken;
      } else {
        this.editBuffer += fnToken;
      }
    }
    this.renderFormulaBar();
  }

  renderGrid() {
    if (!this.workbook) {
      this.dom.gridViewport.classList.add('hidden');
      this.dom.emptyWs.classList.remove('hidden');
      return;
    }

    this.dom.gridViewport.classList.remove('hidden');
    this.dom.emptyWs.classList.add('hidden');

    const sheet = this.getActiveSheet();
    const zoomScale = (sheet.zoom || 100) / 100;
    this.dom.zoomLayer.style.transform = `scale(${zoomScale})`;

    const activeRef = parseCellRef(this.activeCell);
    const selectedRowSet = new Set(this.selection.rows);
    const selectedColSet = new Set(this.selection.cols);
    const selectedCellSet = new Set(this.selection.cells);

    // THEAD (Canto + A..Z)
    const headTr = document.createElement('tr');
    const cornerTh = document.createElement('th');
    cornerTh.className = `xl-corner ${this.selection.type === 'all' ? 'selected' : ''}`;
    cornerTh.textContent = '◢';
    cornerTh.title = 'Selecionar toda a planilha';
    cornerTh.addEventListener('click', () => this.selectAll());
    headTr.appendChild(cornerTh);

    for (let c = 0; c < COLS_COUNT; c++) {
      const th = document.createElement('th');
      const letter = colIndexToLetter(c);
      const isColSel =
        this.selection.type === 'all' ||
        selectedColSet.has(c) ||
        (this.selection.type === 'cell' && activeRef?.col === c);
      th.className = `xl-col-hdr ${isColSel ? 'selected' : ''}`;
      th.textContent = letter;
      th.setAttribute('data-xl-col', letter);
      const w = sheet.colWidths?.[c] || 88;
      th.style.width = `${w}px`;
      th.style.minWidth = `${w}px`;
      th.addEventListener('click', (e) => this.handleColHeaderClick(c, e));
      th.addEventListener('contextmenu', (e) => {
        e.preventDefault();
        this.handleColHeaderClick(c, e);
        this.openContextMenuForSelection(e.clientX, e.clientY);
      });
      this.attachLongPress(th, (x, y) => {
        this.handleColHeaderClick(c);
        this.openContextMenuForSelection(x, y);
      });
      headTr.appendChild(th);
    }

    this.dom.thead.innerHTML = '';
    this.dom.thead.appendChild(headTr);

    // TBODY (Linhas 1..50)
    const frag = document.createDocumentFragment();
    for (let r = 1; r <= ROWS_COUNT; r++) {
      const tr = document.createElement('tr');
      const rowH = sheet.rowHeights?.[r] ?? sheet.defaultRowHeight ?? 20;
      const visualH = Math.max(20, Math.round(rowH * 1.15));
      tr.style.height = `${visualH}px`;
      tr.setAttribute('data-xl-row-tr', String(r));

      const isRowSel =
        this.selection.type === 'all' ||
        selectedRowSet.has(r) ||
        (this.selection.type === 'cell' && activeRef?.row === r);

      const rTh = document.createElement('th');
      rTh.className = `xl-row-hdr ${isRowSel ? 'selected' : ''}`;
      rTh.textContent = String(r);
      rTh.setAttribute('data-xl-row', String(r));
      rTh.addEventListener('click', (e) => this.handleRowHeaderClick(r, e));
      rTh.addEventListener('contextmenu', (e) => {
        e.preventDefault();
        if (!selectedRowSet.has(r)) this.handleRowHeaderClick(r, e);
        this.openContextMenuForSelection(e.clientX, e.clientY);
      });
      this.attachLongPress(rTh, (x, y) => {
        if (!selectedRowSet.has(r)) this.handleRowHeaderClick(r);
        this.openContextMenuForSelection(x, y);
      });
      tr.appendChild(rTh);

      for (let c = 0; c < COLS_COUNT; c++) {
        const cellId = `${colIndexToLetter(c)}${r}`;
        const td = document.createElement('td');
        td.className = 'xl-cell';
        td.setAttribute('data-xl-cell', cellId);
        const w = sheet.colWidths?.[c] || 88;
        td.style.width = `${w}px`;
        td.style.minWidth = `${w}px`;
        td.style.height = `${visualH}px`;

        const ev = evaluateCell(cellId, sheet);
        const style = sheet.styles?.[cellId] || {};
        let display = '';
        let isNum = false;

        if (!ev.ok) {
          display = ev.error;
        } else if (ev.value !== '') {
          const parsedNum = typeof ev.value === 'number' ? ev.value : parsePtBrNumber(ev.value);
          if (!Number.isNaN(parsedNum) && !String(ev.value).includes('/')) {
            isNum = true;
            display = style.currency
              ? formatPtBrNumber(parsedNum, { currency: true })
              : (ev.isFormula ? formatPtBrNumber(parsedNum) : String(ev.value));
          } else if (typeof ev.value === 'boolean') {
            display = ev.value ? 'VERDADEIRO' : 'FALSO';
          } else {
            display = String(ev.value);
          }
        }

        if (isNum) td.classList.add('is-num');
        if (style.wrap || display.includes('\n')) td.classList.add('wrap-text');
        if (style.border) td.classList.add('has-border');
        if (style.bg) td.style.background = style.bg;

        const inSelection =
          this.selection.type === 'all' ||
          selectedRowSet.has(r) ||
          selectedColSet.has(c) ||
          selectedCellSet.has(cellId);

        if (inSelection && !(this.selection.type === 'cell' && this.selection.cells.length === 1)) {
          td.classList.add('in-selection');
        }
        const isActiveCell = cellId === this.activeCell && this.selection.type !== 'all';
        if (isActiveCell) {
          td.classList.add('is-active');
        }

        const inner = document.createElement('div');
        inner.className = 'xl-cell-inner';
        if (style.bold) inner.style.fontWeight = '700';
        if (style.italic) inner.style.fontStyle = 'italic';
        if (style.color) inner.style.color = style.color;
        inner.textContent = display;
        td.appendChild(inner);

        // Alça verde tátil para arrastar e selecionar intervalo (ex.: A1:C5)
        if (isActiveCell) {
          const handle = document.createElement('span');
          handle.className = 'xl-range-handle';
          handle.setAttribute('data-range-handle', 'true');
          handle.title = 'Arraste para selecionar um intervalo';
          handle.addEventListener('pointerdown', (ev) => this.startRangeHandleDrag(ev, cellId));
          td.appendChild(handle);
        }

        td.addEventListener('click', (e) => this.handleCellClick(cellId, e));
        td.addEventListener('dblclick', () => {
          this.startCellEditing(true);
          this.inputOverlay?.showKeyboard();
        });
        td.addEventListener('contextmenu', (e) => {
          e.preventDefault();
          if (this.selection.type === 'cell') this.handleCellClick(cellId, e);
          this.openContextMenuForSelection(e.clientX, e.clientY);
        });
        this.attachLongPress(td, (x, y) => {
          if (this.selection.type === 'cell') this.handleCellClick(cellId);
          this.openContextMenuForSelection(x, y);
        });

        tr.appendChild(td);
      }
      frag.appendChild(tr);
    }

    this.dom.tbody.innerHTML = '';
    this.dom.tbody.appendChild(frag);
  }

  renderStatusBar() {
    this.dom.sheetTabs.innerHTML = '';
    if (!this.workbook) {
      this.dom.zoomValue.textContent = '100%';
      this.dom.zoomSlider.value = '100';
      this.dom.selectionSummary.textContent = '';
      return;
    }

    const sheet = this.getActiveSheet();
    this.workbook.sheets.forEach((sh, idx) => {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.role = 'tab';
      btn.className = `xl-sheet-tab ${idx === this.workbook.activeSheetIndex ? 'active' : ''}`;
      btn.textContent = sh.name;
      btn.setAttribute('data-xl-sheet', sh.name);
      btn.addEventListener('click', () => this.switchSheet(idx));
      btn.addEventListener('contextmenu', (e) => {
        e.preventDefault();
        this.switchSheet(idx);
        this.openSheetContextMenu(e.clientX, e.clientY);
      });
      this.attachLongPress(btn, (x, y) => {
        this.switchSheet(idx);
        this.openSheetContextMenu(x, y);
      });
      this.dom.sheetTabs.appendChild(btn);
    });

    const z = sheet?.zoom || 100;
    this.dom.zoomSlider.value = String(z);
    this.dom.zoomValue.textContent = `${z}%`;

    // Resumo inteligente na Barra de Status (Linhas OU Média/Contagem/Soma de intervalo)
    if (this.selection.type === 'rows' && this.selection.rows.length > 0) {
      this.dom.selectionSummary.textContent = `${this.selection.rows.length} linha(s) · Alt: ${sheet.rowHeights?.[this.selection.rows[0]] ?? sheet.defaultRowHeight}`;
    } else if ((this.selection.type === 'range' || this.selection.type === 'cell') && this.selection.cells.length > 1) {
      const nums = [];
      let nonEmpty = 0;
      for (const id of this.selection.cells) {
        const ev = evaluateCell(id, sheet);
        if (ev.ok && ev.value !== '') {
          nonEmpty++;
          const n = typeof ev.value === 'number' ? ev.value : parsePtBrNumber(ev.value);
          if (!Number.isNaN(n)) nums.push(n);
        }
      }
      if (nums.length > 0) {
        const soma = nums.reduce((a, b) => a + b, 0);
        const media = soma / nums.length;
        this.dom.selectionSummary.textContent = `Média: ${formatPtBrNumber(media, { decimals: 2 })} · Cont: ${nonEmpty} · Soma: ${formatPtBrNumber(soma, { decimals: 2 })}`;
      } else {
        this.dom.selectionSummary.textContent = `Contagem: ${nonEmpty}`;
      }
    } else {
      this.dom.selectionSummary.textContent = '';
    }
  }

  /* ========================================================================
     INTERAÇÃO COM CÉLULAS, LINHAS (CTRL MULTI-SELEÇÃO) E COLUNAS
     ======================================================================== */
  handleCellClick(cellId, e = null) {
    if (!this.workbook) return;

    // Se estiver montando fórmula (=...), tocar na célula insere referência
    if (this.isEditing && this.editBuffer.trim().startsWith('=')) {
      const last = this.editBuffer.trimEnd().slice(-1);
      if (['=', '+', '-', '*', '/', '(', ';', ':', '&', '^', '>', '<'].includes(last)) {
        this.audio?.playClick();
        this.editBuffer += cellId;
        this.renderFormulaBar();
        return;
      }
    }

    if (this.isEditing) this.commitCellEditing();
    this.audio?.playClick();

    const ctrl = Boolean(e?.ctrlKey || e?.metaKey || this.inputOverlay?.isCtrlActive());
    const shift = Boolean(e?.shiftKey || this.inputOverlay?.isShiftActive());

    if (shift && this.activeCell) {
      this.inputOverlay?.consumeArmedModifiers();
      this.selectCellRange(this.activeCell, cellId);
      return;
    }

    if (ctrl && (this.selection.type === 'cell' || this.selection.type === 'range')) {
      const set = new Set(this.selection.cells);
      if (set.has(cellId) && set.size > 1) set.delete(cellId);
      else set.add(cellId);
      this.selection = { type: 'cell', cells: [...set], rangeStart: cellId, rangeEnd: cellId, rows: [], cols: [] };
      this.activeCell = cellId;
      this.inputOverlay?.consumeArmedModifiers();
    } else {
      this.activeCell = cellId;
      this.selection = { type: 'cell', cells: [cellId], rangeStart: cellId, rangeEnd: cellId, rows: [], cols: [] };
    }

    this.renderAll();
  }

  handleRowHeaderClick(rowNum, e = null) {
    if (!this.workbook) return;
    if (this.isEditing) this.commitCellEditing();
    this.audio?.playClick();

    const ctrl = Boolean(e?.ctrlKey || e?.metaKey || this.inputOverlay?.isCtrlActive());
    if (ctrl && this.selection.type === 'rows') {
      const set = new Set(this.selection.rows);
      if (set.has(rowNum) && set.size > 1) set.delete(rowNum);
      else set.add(rowNum);
      this.selection = {
        type: 'rows',
        cells: [],
        rows: [...set].sort((a, b) => a - b),
        cols: []
      };
      this.inputOverlay?.consumeArmedModifiers();
    } else if (ctrl && this.selection.type === 'cell') {
      const prevRow = parseCellRef(this.activeCell)?.row;
      const rows = prevRow && prevRow !== rowNum ? [prevRow, rowNum].sort((a, b) => a - b) : [rowNum];
      this.selection = { type: 'rows', cells: [], rows, cols: [] };
      this.inputOverlay?.consumeArmedModifiers();
    } else {
      this.selection = { type: 'rows', cells: [], rows: [rowNum], cols: [] };
    }

    this.activeCell = `A${rowNum}`;
    this.renderAll();
    this.notifyChallenges({ type: 'select_rows', rows: this.selection.rows });
  }

  handleColHeaderClick(colIdx, e = null) {
    if (!this.workbook) return;
    if (this.isEditing) this.commitCellEditing();
    this.audio?.playClick();

    const ctrl = Boolean(e?.ctrlKey || e?.metaKey || this.inputOverlay?.isCtrlActive());
    if (ctrl && this.selection.type === 'cols') {
      const set = new Set(this.selection.cols);
      if (set.has(colIdx) && set.size > 1) set.delete(colIdx);
      else set.add(colIdx);
      this.selection = { type: 'cols', cells: [], rows: [], cols: [...set].sort((a, b) => a - b) };
      this.inputOverlay?.consumeArmedModifiers();
    } else {
      this.selection = { type: 'cols', cells: [], rows: [], cols: [colIdx] };
    }

    this.activeCell = `${colIndexToLetter(colIdx)}1`;
    this.renderAll();
  }

  selectAll() {
    if (!this.workbook) return;
    if (this.isEditing) this.commitCellEditing();
    this.audio?.playClick();
    this.selection = { type: 'all', cells: [], rows: [], cols: [] };
    this.renderAll();
  }

  /* ========================================================================
     ENTRADA DE TECLADO (ROTEAMENTO: DIÁLOGO / BUSCA BACKSTAGE / PLANILHA)
     ======================================================================== */
  handleKeyInput({ key, ctrl = false, shift = false, alt = false }) {
    // 1) Se um diálogo customizado está aberto (Altura da Linha / Renomear / Salvar Como / Zoom)
    if (this.activeDialog) {
      if (key === 'Escape') {
        this.closeDialog();
      } else if (key === 'Enter') {
        this.confirmDialog();
      } else if (key === 'Backspace') {
        this.activeDialog.replaceOnFirst = false;
        this.activeDialog.value = this.activeDialog.value.slice(0, -1);
        this.dom.dialogValue.textContent = this.activeDialog.value;
      } else if (key.length === 1 && !ctrl && !alt) {
        if (this.activeDialog.numericOnly && !/[\d.,]/.test(key)) return;
        if (this.activeDialog.replaceOnFirst) {
          this.activeDialog.value = key;
          this.activeDialog.replaceOnFirst = false;
        } else {
          this.activeDialog.value += key;
        }
        this.dom.dialogValue.textContent = this.activeDialog.value;
      }
      return;
    }

    // 2) Se a busca de modelos no Backstage está ativa
    if (this.backstageSearchActive && !this.dom.backstage.classList.contains('hidden')) {
      if (key === 'Escape') {
        this.backstageSearchActive = false;
      } else if (key === 'Backspace') {
        this.templateSearchQuery = this.templateSearchQuery.slice(0, -1);
        this.renderBackstageContent();
      } else if (key === 'Enter') {
        this.renderBackstageContent();
      } else if (key.length === 1 && !ctrl && !alt) {
        this.templateSearchQuery += key;
        this.renderBackstageContent();
      }
      return;
    }

    if (!this.workbook) return;

    // 3) Atalhos com CTRL (padrão PT-BR)
    if (ctrl) {
      const k = key.toLowerCase();
      if (k === 'z') return this.undo();
      if (k === 'y') return this.redo();
      if (k === 'b' || k === 's') return this.saveCurrentWorkbook('shortcut');
      if (k === 'n') return this.toggleStyle('bold');
      if (k === 'i') return this.toggleStyle('italic');
      if (k === 'c') return this.copySelection();
      if (k === 'x') return this.cutSelection();
      if (k === 'v') return this.pasteSelection();
      if (key === 'Home') return this.jumpToCell('A1');
      if (key === 'End') return this.jumpToLastUsedCell();
      if (['ArrowUp', 'ArrowDown', 'ArrowLeft', 'ArrowRight'].includes(key)) {
        return this.jumpWithCtrlArrow(key);
      }
      return;
    }

    // 4) ALT + ENTER -> quebra de linha dentro da mesma célula
    if (alt && key === 'Enter') {
      if (!this.isEditing) this.startCellEditing(true);
      this.editBuffer += '\n';
      this.renderFormulaBar();
      return;
    }

    // 5) Teclas de controle na planilha
    if (key === 'F2') {
      this.startCellEditing(true);
      return;
    }
    if (key === 'Escape') {
      this.closeContextMenu();
      this.cancelCellEditing();
      return;
    }
    if (key === 'Delete') {
      if (this.isEditing) {
        this.editBuffer = '';
        this.renderFormulaBar();
      } else {
        this.clearSelectedCells();
      }
      return;
    }
    if (key === 'Backspace') {
      if (!this.isEditing) this.startCellEditing(true);
      this.editBuffer = this.editBuffer.slice(0, -1);
      this.renderFormulaBar();
      return;
    }
    if (key === 'Enter') {
      if (this.isEditing) this.commitCellEditing();
      this.moveActiveCell(0, shift ? -1 : 1);
      return;
    }
    if (key === 'Tab') {
      if (this.isEditing) this.commitCellEditing();
      this.moveActiveCell(shift ? -1 : 1, 0);
      return;
    }
    if (key === 'Home') {
      if (this.isEditing) this.commitCellEditing();
      const ref = parseCellRef(this.activeCell);
      if (ref) this.jumpToCell(`A${ref.row}`);
      return;
    }
    if (['ArrowUp', 'ArrowDown', 'ArrowLeft', 'ArrowRight'].includes(key)) {
      if (this.isEditing) this.commitCellEditing();
      const map = { ArrowUp: [0, -1], ArrowDown: [0, 1], ArrowLeft: [-1, 0], ArrowRight: [1, 0] };
      const [dc, dr] = map[key];
      this.moveActiveCell(dc, dr);
      return;
    }

    // 6) Digitação direta na célula
    if (key.length === 1 && !alt) {
      if (!this.isEditing) {
        this.isEditing = true;
        this.editBuffer = key;
      } else {
        this.editBuffer += key;
      }
      this.renderFormulaBar();
    }
  }

  startCellEditing(preserveExisting = true) {
    if (!this.workbook) return;
    const sheet = this.getActiveSheet();
    this.isEditing = true;
    this.editBuffer = preserveExisting ? String(sheet?.cells?.[this.activeCell] ?? '') : '';
    this.renderFormulaBar();
  }

  cancelCellEditing() {
    if (!this.isEditing) return;
    this.isEditing = false;
    this.editBuffer = '';
    this.renderFormulaBar();
  }

  commitCellEditing() {
    if (!this.isEditing || !this.workbook) return;
    this.pushUndo();
    const sheet = this.getActiveSheet();
    sheet.cells[this.activeCell] = this.editBuffer;
    if (this.editBuffer.includes('\n')) {
      sheet.styles[this.activeCell] = { ...(sheet.styles[this.activeCell] || {}), wrap: true };
    }
    this.isEditing = false;
    this.editBuffer = '';
    this.isDirty = true;
    this.renderAll();
    this.notifyChallenges({ type: 'cell_edit', cell: this.activeCell });
  }

  moveActiveCell(dc, dr) {
    const ref = parseCellRef(this.activeCell);
    if (!ref) return;
    const nc = Math.max(0, Math.min(COLS_COUNT - 1, ref.col + dc));
    const nr = Math.max(1, Math.min(ROWS_COUNT, ref.row + dr));
    this.jumpToCell(`${colIndexToLetter(nc)}${nr}`);
  }

  jumpToCell(cellId) {
    this.activeCell = cellId;
    this.selection = { type: 'cell', cells: [cellId], rows: [], cols: [] };
    this.renderAll();
    const td = this.dom.tbody.querySelector(`[data-xl-cell="${cellId}"]`);
    td?.scrollIntoView({ block: 'nearest', inline: 'nearest' });
  }

  jumpToLastUsedCell() {
    const sheet = this.getActiveSheet();
    if (!sheet) return;
    let maxR = 1;
    let maxC = 0;
    for (const [k, v] of Object.entries(sheet.cells)) {
      if (String(v ?? '').trim() === '') continue;
      const p = parseCellRef(k);
      if (p) {
        if (p.row > maxR) maxR = p.row;
        if (p.col > maxC) maxC = p.col;
      }
    }
    this.jumpToCell(`${colIndexToLetter(maxC)}${maxR}`);
  }

  jumpWithCtrlArrow(arrowKey) {
    const sheet = this.getActiveSheet();
    const ref = parseCellRef(this.activeCell);
    if (!sheet || !ref) return;
    const dirs = { ArrowUp: [0, -1], ArrowDown: [0, 1], ArrowLeft: [-1, 0], ArrowRight: [1, 0] };
    const [dc, dr] = dirs[arrowKey];
    let c = ref.col;
    let r = ref.row;
    const hasVal = (cc, rr) => String(sheet.cells[`${colIndexToLetter(cc)}${rr}`] ?? '').trim() !== '';

    const nextC = c + dc;
    const nextR = r + dr;
    if (nextC < 0 || nextC >= COLS_COUNT || nextR < 1 || nextR > ROWS_COUNT) return;

    if (hasVal(c, r) && hasVal(nextC, nextR)) {
      while (c + dc >= 0 && c + dc < COLS_COUNT && r + dr >= 1 && r + dr <= ROWS_COUNT && hasVal(c + dc, r + dr)) {
        c += dc;
        r += dr;
      }
    } else {
      c = nextC;
      r = nextR;
      while (c + dc >= 0 && c + dc < COLS_COUNT && r + dr >= 1 && r + dr <= ROWS_COUNT && !hasVal(c, r)) {
        c += dc;
        r += dr;
      }
    }
    this.jumpToCell(`${colIndexToLetter(c)}${r}`);
  }

  /* ========================================================================
     OPERAÇÕES DE FORMATAÇÃO, LINHAS, COLUNAS, ABAS, ZOOM E UNDO/REDO
     ======================================================================== */
  pushUndo() {
    if (!this.workbook) return;
    this.undoStack.push(deepClone(this.workbook));
    if (this.undoStack.length > 40) this.undoStack.shift();
    this.redoStack = [];
  }

  undo() {
    if (!this.undoStack.length) return;
    this.redoStack.push(deepClone(this.workbook));
    this.workbook = this.undoStack.pop();
    this.isEditing = false;
    this.isDirty = true;
    this.renderAll();
    this.showToast('Ação desfeita (Ctrl+Z)');
  }

  redo() {
    if (!this.redoStack.length) return;
    this.undoStack.push(deepClone(this.workbook));
    this.workbook = this.redoStack.pop();
    this.isEditing = false;
    this.isDirty = true;
    this.renderAll();
    this.showToast('Ação refeita (Ctrl+Y)');
  }

  getTargetCellIds() {
    if (this.selection.type === 'rows') {
      const list = [];
      for (const r of this.selection.rows) {
        for (let c = 0; c < COLS_COUNT; c++) list.push(`${colIndexToLetter(c)}${r}`);
      }
      return list;
    }
    if (this.selection.type === 'cols') {
      const list = [];
      for (const c of this.selection.cols) {
        const l = colIndexToLetter(c);
        for (let r = 1; r <= ROWS_COUNT; r++) list.push(`${l}${r}`);
      }
      return list;
    }
    if (this.selection.type === 'all') {
      return Object.keys(this.getActiveSheet()?.cells || {});
    }
    return this.selection.cells.length ? this.selection.cells : [this.activeCell];
  }

  toggleStyle(prop) {
    if (!this.workbook) return;
    this.pushUndo();
    const sheet = this.getActiveSheet();
    const targets = this.getTargetCellIds();
    const nextVal = !sheet.styles?.[this.activeCell]?.[prop];
    for (const id of targets) {
      sheet.styles[id] = { ...(sheet.styles[id] || {}), [prop]: nextVal };
    }
    this.isDirty = true;
    this.renderAll();
  }

  cycleFillColor() {
    if (!this.workbook) return;
    const palette = ['', '#fef08a', '#dcfce7', '#dbeafe', '#fee2e2'];
    this.pushUndo();
    const sheet = this.getActiveSheet();
    const curr = sheet.styles?.[this.activeCell]?.bg || '';
    const next = palette[(palette.indexOf(curr) + 1) % palette.length];
    for (const id of this.getTargetCellIds()) {
      sheet.styles[id] = { ...(sheet.styles[id] || {}), bg: next || undefined };
    }
    this.isDirty = true;
    this.renderAll();
  }

  cycleTextColor() {
    if (!this.workbook) return;
    const palette = ['', '#217346', '#dc2626', '#1d4ed8', '#b45309'];
    this.pushUndo();
    const sheet = this.getActiveSheet();
    const curr = sheet.styles?.[this.activeCell]?.color || '';
    const next = palette[(palette.indexOf(curr) + 1) % palette.length];
    for (const id of this.getTargetCellIds()) {
      sheet.styles[id] = { ...(sheet.styles[id] || {}), color: next || undefined };
    }
    this.isDirty = true;
    this.renderAll();
  }

  clearSelectedCells() {
    if (!this.workbook) return;
    this.pushUndo();
    const sheet = this.getActiveSheet();
    for (const id of this.getTargetCellIds()) {
      delete sheet.cells[id];
    }
    this.isDirty = true;
    this.renderAll();
  }

  copySelection() {
    if (!this.workbook) return;
    const sheet = this.getActiveSheet();
    this.clipboard = {
      value: sheet.cells[this.activeCell] ?? '',
      style: deepClone(sheet.styles[this.activeCell] || {})
    };
    this.showToast(`Copiado (${this.activeCell})`);
  }

  cutSelection() {
    if (!this.workbook) return;
    this.copySelection();
    this.clearSelectedCells();
    this.showToast(`Recortado (${this.activeCell})`);
  }

  pasteSelection() {
    if (!this.workbook || !this.clipboard) return;
    this.pushUndo();
    const sheet = this.getActiveSheet();
    sheet.cells[this.activeCell] = this.clipboard.value;
    if (Object.keys(this.clipboard.style).length) {
      sheet.styles[this.activeCell] = deepClone(this.clipboard.style);
    }
    this.isDirty = true;
    this.renderAll();
    this.notifyChallenges({ type: 'cell_edit', cell: this.activeCell });
  }

  insertQuickFormula(fnName) {
    if (!this.workbook) return;
    this.isEditing = true;
    this.editBuffer = `=${fnName}(`;
    this.renderFormulaBar();
    this.inputOverlay?.showKeyboard();
  }

  /** Insere linha em branco acima ('above') ou abaixo ('below') da linha ativa */
  insertRowAtSelection(position = 'above') {
    if (!this.workbook) return;
    const sheet = this.getActiveSheet();
    const baseRow =
      this.selection.type === 'rows' && this.selection.rows.length > 0
        ? this.selection.rows[0]
        : (parseCellRef(this.activeCell)?.row || 1);

    const targetRow = position === 'below' ? Math.min(ROWS_COUNT, baseRow + 1) : baseRow;
    this.pushUndo();

    const nextCells = {};
    for (const [k, v] of Object.entries(sheet.cells)) {
      const p = parseCellRef(k);
      if (!p) continue;
      if (p.row >= targetRow) {
        if (p.row + 1 <= ROWS_COUNT) nextCells[`${p.colLetter}${p.row + 1}`] = v;
      } else {
        nextCells[k] = v;
      }
    }

    const nextStyles = {};
    for (const [k, v] of Object.entries(sheet.styles || {})) {
      const p = parseCellRef(k);
      if (!p) continue;
      if (p.row >= targetRow) {
        if (p.row + 1 <= ROWS_COUNT) nextStyles[`${p.colLetter}${p.row + 1}`] = v;
      } else {
        nextStyles[k] = v;
      }
    }

    const nextHeights = {};
    for (const [rStr, h] of Object.entries(sheet.rowHeights || {})) {
      const r = parseInt(rStr, 10);
      if (r >= targetRow) {
        if (r + 1 <= ROWS_COUNT) nextHeights[r + 1] = h;
      } else {
        nextHeights[r] = h;
      }
    }

    sheet.cells = nextCells;
    sheet.styles = nextStyles;
    sheet.rowHeights = nextHeights;
    this.activeCell = `A${targetRow}`;
    this.selection = { type: 'cell', cells: [this.activeCell], rows: [], cols: [] };
    this.isDirty = true;
    this.renderAll();
    this.showToast(`Linha ${targetRow} inserida!`);
    this.notifyChallenges({ type: 'insert_row', insertedRow: targetRow });
  }

  deleteSelectedRow() {
    if (!this.workbook) return;
    const sheet = this.getActiveSheet();
    const rowsToDelete =
      this.selection.type === 'rows' && this.selection.rows.length > 0
        ? [...this.selection.rows].sort((a, b) => b - a)
        : [parseCellRef(this.activeCell)?.row || 1];

    this.pushUndo();
    for (const targetRow of rowsToDelete) {
      const nextCells = {};
      for (const [k, v] of Object.entries(sheet.cells)) {
        const p = parseCellRef(k);
        if (!p || p.row === targetRow) continue;
        nextCells[p.row > targetRow ? `${p.colLetter}${p.row - 1}` : k] = v;
      }
      sheet.cells = nextCells;
    }
    this.isDirty = true;
    this.renderAll();
    this.showToast('Linha(s) excluída(s).');
  }

  insertColAtSelection() {
    if (!this.workbook) return;
    const sheet = this.getActiveSheet();
    const targetCol =
      this.selection.type === 'cols' && this.selection.cols.length > 0
        ? this.selection.cols[0]
        : (parseCellRef(this.activeCell)?.col || 0);

    this.pushUndo();
    const nextCells = {};
    for (const [k, v] of Object.entries(sheet.cells)) {
      const p = parseCellRef(k);
      if (!p) continue;
      if (p.col >= targetCol) {
        if (p.col + 1 < COLS_COUNT) nextCells[`${colIndexToLetter(p.col + 1)}${p.row}`] = v;
      } else {
        nextCells[k] = v;
      }
    }
    sheet.cells = nextCells;
    this.isDirty = true;
    this.renderAll();
    this.showToast(`Coluna ${colIndexToLetter(targetCol)} inserida à esquerda.`);
  }

  deleteSelectedCol() {
    if (!this.workbook) return;
    const sheet = this.getActiveSheet();
    const targetCol =
      this.selection.type === 'cols' && this.selection.cols.length > 0
        ? this.selection.cols[0]
        : (parseCellRef(this.activeCell)?.col || 0);

    this.pushUndo();
    const nextCells = {};
    for (const [k, v] of Object.entries(sheet.cells)) {
      const p = parseCellRef(k);
      if (!p || p.col === targetCol) continue;
      nextCells[p.col > targetCol ? `${colIndexToLetter(p.col - 1)}${p.row}` : k] = v;
    }
    sheet.cells = nextCells;
    this.isDirty = true;
    this.renderAll();
    this.showToast(`Coluna ${colIndexToLetter(targetCol)} excluída.`);
  }

  promptRowHeight(applyToAll = false) {
    if (!this.workbook) return;
    const sheet = this.getActiveSheet();
    const isAll = applyToAll || this.selection.type === 'all';
    const targetRows =
      !isAll && this.selection.type === 'rows' && this.selection.rows.length > 0
        ? this.selection.rows
        : (!isAll ? [parseCellRef(this.activeCell)?.row || 1] : []);

    const currentH = isAll
      ? sheet.defaultRowHeight
      : (sheet.rowHeights?.[targetRows[0]] ?? sheet.defaultRowHeight ?? 20);

    this.openDialog({
      title: 'Altura da Linha',
      label: isAll
        ? 'Nova altura para TODAS as linhas:'
        : `Altura da(s) linha(s) ${targetRows.join(', ')}:`,
      initialValue: String(currentH),
      hint: 'Digite o valor exato (ex.: 25) no mini-teclado e clique em OK.',
      numericOnly: true,
      onConfirm: (val) => {
        const num = parseFloat(String(val).replace(',', '.'));
        if (Number.isNaN(num) || num < 8 || num > 120) {
          this.audio?.playError();
          this.showToast('Informe uma altura entre 8 e 120.');
          return;
        }
        this.pushUndo();
        if (isAll) {
          sheet.defaultRowHeight = num;
          sheet.rowHeights = {};
        } else {
          for (const r of targetRows) sheet.rowHeights[r] = num;
        }
        this.isDirty = true;
        this.renderAll();
        this.showToast(isAll ? `Altura de todas as linhas definida para ${num}.` : `Altura das linhas ${targetRows.join(', ')} definida para ${num}.`);
        this.notifyChallenges({ type: 'row_height', value: num, rows: targetRows, all: isAll });
      }
    });
  }

  /* ========================================================================
     PLANILHAS (ABAS) E ZOOM
     ======================================================================== */
  switchSheet(idx) {
    if (!this.workbook || idx < 0 || idx >= this.workbook.sheets.length) return;
    if (this.isEditing) this.commitCellEditing();
    this.audio?.playClick();
    this.workbook.activeSheetIndex = idx;
    this.activeCell = 'A1';
    this.selection = { type: 'cell', cells: ['A1'], rows: [], cols: [] };
    this.renderAll();
    this.notifyChallenges({ type: 'switch_sheet', sheetName: this.getActiveSheet().name });
  }

  addSheet() {
    if (!this.workbook) return;
    this.pushUndo();
    const num = this.workbook.sheets.length + 1;
    this.workbook.sheets.push({
      id: `sheet_${Date.now()}`,
      name: `Planilha${num}`,
      zoom: 100,
      defaultRowHeight: 20,
      rowHeights: {},
      colWidths: {},
      cells: {},
      styles: {}
    });
    this.workbook.activeSheetIndex = this.workbook.sheets.length - 1;
    this.isDirty = true;
    this.renderAll();
  }

  promptRenameSheet() {
    if (!this.workbook) return;
    const sheet = this.getActiveSheet();
    this.openDialog({
      title: 'Renomear Planilha',
      label: `Novo nome para "${sheet.name}":`,
      initialValue: '',
      hint: 'Use o mini-teclado (tecla ~ + a = ã) para digitar ex.: VendasPorRegião',
      onConfirm: (val) => {
        const clean = val.trim();
        if (!clean) return;
        this.pushUndo();
        sheet.name = clean;
        this.isDirty = true;
        this.renderAll();
        this.showToast(`Planilha renomeada para "${clean}".`);
        this.notifyChallenges({ type: 'rename_sheet', sheetName: clean });
      }
    });
  }

  deleteActiveSheet() {
    if (!this.workbook || this.workbook.sheets.length <= 1) {
      this.audio?.playError();
      this.showToast('A pasta precisa manter pelo menos 1 planilha.');
      return;
    }
    this.pushUndo();
    this.workbook.sheets.splice(this.workbook.activeSheetIndex, 1);
    this.workbook.activeSheetIndex = Math.max(0, this.workbook.activeSheetIndex - 1);
    this.isDirty = true;
    this.renderAll();
  }

  setZoom(pct) {
    const sheet = this.getActiveSheet();
    if (!sheet) return;
    const clamped = Math.max(50, Math.min(200, Math.round(pct)));
    sheet.zoom = clamped;
    this.renderGrid();
    this.renderStatusBar();
    this.notifyChallenges({ type: 'zoom', zoom: clamped });
  }

  /* ========================================================================
     BACKSTAGE ARQUIVO (ABRIR, NOVO / MODELOS, SALVAR, SALVAR COMO, FECHAR)
     ======================================================================== */
  openBackstage(pane = 'abrir') {
    this.backstagePane = pane;
    this.backstageSearchActive = false;
    this.dom.backstage.classList.remove('hidden');
    document.querySelectorAll('.bs-nav-btn[data-bs-pane]').forEach((b) => {
      b.classList.toggle('active', b.getAttribute('data-bs-pane') === pane);
    });
    this.renderBackstageContent();
  }

  closeBackstage() {
    this.backstageSearchActive = false;
    this.dom.backstage.classList.add('hidden');
  }

  renderBackstageContent() {
    const el = this.dom.backstageContent;
    if (!el) return;

    if (this.backstagePane === 'abrir') {
      const fileKeys = Object.keys(this.files);
      el.innerHTML = `
        <h3 class="bs-heading">Abrir · Documentos / Excel</h3>
        <div class="bs-file-grid" id="bs-open-grid"></div>
      `;
      const grid = el.querySelector('#bs-open-grid');
      for (const key of fileKeys) {
        const f = this.files[key];
        const card = document.createElement('button');
        card.type = 'button';
        card.className = 'bs-file-card';
        card.setAttribute('data-open-file', key);
        card.innerHTML = `
          <span class="bs-file-badge">XLSX</span>
          <span class="bs-file-info">
            <span class="bs-file-name">${f.name}.xlsx</span>
            <span class="bs-file-meta">${f.sheets.length} planilha(s) · Salvo no PC</span>
          </span>
        `;
        card.addEventListener('click', () => {
          this.audio?.playClick();
          this.openWorkbookByName(key, true);
          this.closeBackstage();
        });
        grid.appendChild(card);
      }
      return;
    }

    if (this.backstagePane === 'novo') {
      const q = normalizeName(this.templateSearchQuery);
      const templates = [
        {
          id: 'blank',
          name: 'Pasta de trabalho em branco',
          meta: 'Planilha vazia A–Z × 1–50',
          badge: 'NEW',
          create: () => createBlankWorkbook('Pasta1')
        },
        {
          id: 'lista-filmes',
          name: 'Lista de filmes',
          meta: 'Modelo oficial · Catálogo familiar editável',
          badge: '🎬',
          create: () => {
            const tpl = createListaDeFilmesTemplate();
            tpl.fromTemplate = 'Lista de filmes';
            return tpl;
          }
        }
      ];

      const filtered = q
        ? templates.filter((t) => normalizeName(t.name).includes(q) || normalizeName(t.meta).includes(q))
        : templates;

      el.innerHTML = `
        <h3 class="bs-heading">Novo · Pesquisar Modelos Online</h3>
        <div class="bs-search-row">
          <div id="bs-template-search" class="bs-search-box" role="textbox" aria-readonly="true">
            <span>${this.templateSearchQuery || 'Toque para pesquisar modelos (ex.: Lista de filmes)...'}</span>
            ${this.backstageSearchActive ? '<span class="fb-cursor"></span>' : ''}
          </div>
          <button type="button" id="bs-search-clear" class="excel-secondary-btn">Limpar</button>
        </div>
        <div class="bs-file-grid" id="bs-tpl-grid"></div>
      `;

      el.querySelector('#bs-template-search')?.addEventListener('click', () => {
        this.audio?.playClick();
        this.backstageSearchActive = true;
        this.renderBackstageContent();
        this.inputOverlay?.showKeyboard();
      });

      el.querySelector('#bs-search-clear')?.addEventListener('click', () => {
        this.audio?.playClick();
        this.templateSearchQuery = '';
        this.renderBackstageContent();
      });

      const grid = el.querySelector('#bs-tpl-grid');
      if (filtered.length === 0) {
        grid.innerHTML = '<p style="font-size:0.76rem;color:#64748b">Nenhum modelo encontrado. Tente "Lista de filmes".</p>';
      } else {
        for (const tpl of filtered) {
          const card = document.createElement('button');
          card.type = 'button';
          card.className = 'bs-file-card';
          card.setAttribute('data-open-template', tpl.id);
          card.innerHTML = `
            <span class="bs-file-badge">${tpl.badge}</span>
            <span class="bs-file-info">
              <span class="bs-file-name">${tpl.name}</span>
              <span class="bs-file-meta">${tpl.meta}</span>
            </span>
          `;
          card.addEventListener('click', () => {
            this.audio?.playClick();
            this.backstageSearchActive = false;
            this.workbook = tpl.create();
            this.isDirty = true;
            this.undoStack = [];
            this.redoStack = [];
            this.activeCell = tpl.id === 'lista-filmes' ? 'B2' : 'A1';
            this.selection = { type: 'cell', cells: [this.activeCell], rows: [], cols: [] };
            this.closeBackstage();
            this.renderAll();
            this.showToast(`Modelo "${tpl.name}" aberto!`);
            this.notifyChallenges({ type: 'open_template', templateName: tpl.name });
          });
          grid.appendChild(card);
        }
      }
    }
  }

  openWorkbookByName(nameKey, notify = true) {
    const file = this.files[nameKey];
    if (!file) return;
    this.workbook = deepClone(file);
    this.isDirty = false;
    this.undoStack = [];
    this.redoStack = [];
    this.activeCell = 'A1';
    this.selection = { type: 'cell', cells: ['A1'], rows: [], cols: [] };
    this.renderAll();
    if (notify) {
      this.showToast(`"${this.workbook.name}.xlsx" aberto.`);
      this.notifyChallenges({ type: 'open_workbook', fileName: this.workbook.name });
    }
  }

  saveCurrentWorkbook(source = 'qat') {
    if (!this.workbook) return;
    if (this.isEditing) this.commitCellEditing();
    const key = this.workbook.name.replace(/\.xlsx$/i, '');
    this.files[key] = deepClone(this.workbook);
    this.persistFiles();
    this.isDirty = false;
    this.renderTitlebar();
    this.showToast(`Salvo: ${key}.xlsx`);
    this.notifyChallenges({ type: 'save', source, fileName: key });
  }

  promptSaveAs() {
    if (!this.workbook) return;
    if (this.isEditing) this.commitCellEditing();
    this.openDialog({
      title: 'Salvar Como',
      label: 'Nome do arquivo (.xlsx):',
      initialValue: '',
      hint: 'Digite o novo nome no mini-teclado (ex.: Filmes Familia Martins) e clique em OK.',
      onConfirm: (val) => {
        const clean = val.trim().replace(/\.xlsx$/i, '');
        if (!clean) return;
        this.workbook.name = clean;
        this.files[clean] = deepClone(this.workbook);
        this.persistFiles();
        this.isDirty = false;
        this.renderTitlebar();
        this.showToast(`Arquivo salvo como "${clean}.xlsx"!`);
        this.notifyChallenges({ type: 'save_as', fileName: clean });
      }
    });
  }

  closeWorkbook() {
    if (!this.workbook) return;
    const closedName = this.workbook.name;
    this.workbook = null;
    this.isEditing = false;
    this.isDirty = false;
    this.renderAll();
    this.showToast(`"${closedName}.xlsx" fechado.`);
    this.notifyChallenges({ type: 'close_workbook', fileName: closedName });
  }

  /* ========================================================================
     MENU DE CONTEXTO (CLIQUE DIREITO) E DIÁLOGO CUSTOMIZADO
     ======================================================================== */
  openContextMenuForSelection(x, y) {
    if (!this.workbook) return;
    const items = [
      { label: 'Inserir Linha (Acima)', onClick: () => this.insertRowAtSelection('above') },
      { label: 'Inserir Linha (Abaixo)', onClick: () => this.insertRowAtSelection('below') },
      { label: 'Excluir Linha', onClick: () => this.deleteSelectedRow() },
      { sep: true },
      { label: 'Altura da Linha...', onClick: () => this.promptRowHeight(false) },
      { label: 'Altura de TODAS as Linhas...', onClick: () => this.promptRowHeight(true) },
      { sep: true },
      { label: 'Inserir Coluna', onClick: () => this.insertColAtSelection() },
      { label: 'Excluir Coluna', onClick: () => this.deleteSelectedCol() },
      { sep: true },
      { label: 'Renomear Planilha Ativa...', onClick: () => this.promptRenameSheet() },
      { label: 'Limpar Conteúdo (DEL)', onClick: () => this.clearSelectedCells() }
    ];
    this.showContextMenu(items, x, y);
  }

  openSheetContextMenu(x, y) {
    const items = [
      { label: 'Renomear Planilha...', onClick: () => this.promptRenameSheet() },
      { label: 'Inserir Nova Planilha', onClick: () => this.addSheet() },
      { label: 'Excluir Planilha', onClick: () => this.deleteActiveSheet() }
    ];
    this.showContextMenu(items, x, y);
  }

  showContextMenu(items, x, y) {
    const menu = this.dom.contextMenu;
    if (!menu) return;
    menu.innerHTML = '';
    for (const item of items) {
      if (item.sep) {
        const sep = document.createElement('div');
        sep.className = 'ctx-sep';
        menu.appendChild(sep);
        continue;
      }
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'ctx-item';
      btn.textContent = item.label;
      btn.addEventListener('click', () => {
        this.audio?.playClick();
        this.closeContextMenu();
        item.onClick();
      });
      menu.appendChild(btn);
    }

    menu.classList.remove('hidden');
    const mw = menu.offsetWidth || 184;
    const mh = menu.offsetHeight || 220;
    const clampedX = Math.max(8, Math.min(x, window.innerWidth - mw - 8));
    const clampedY = Math.max(36, Math.min(y, window.innerHeight - mh - 8));
    menu.style.left = `${Math.round(clampedX)}px`;
    menu.style.top = `${Math.round(clampedY)}px`;
  }

  closeContextMenu() {
    this.dom.contextMenu?.classList.add('hidden');
  }

  openDialog({ title, label, initialValue = '', hint = '', numericOnly = false, onConfirm }) {
    this.activeDialog = {
      title,
      label,
      value: String(initialValue),
      replaceOnFirst: String(initialValue).length > 0,
      hint,
      numericOnly,
      onConfirm
    };
    this.dom.dialogTitle.textContent = title;
    this.dom.dialogLabel.textContent = label;
    this.dom.dialogValue.textContent = String(initialValue);
    this.dom.dialogHint.textContent = hint;
    this.dom.dialog.classList.remove('hidden');
    this.inputOverlay?.showKeyboard();
  }

  closeDialog() {
    this.activeDialog = null;
    this.dom.dialog.classList.add('hidden');
  }

  confirmDialog() {
    if (!this.activeDialog) return;
    const { value, onConfirm } = this.activeDialog;
    this.closeDialog();
    this.audio?.playClick();
    onConfirm?.(value);
  }

  /* ========================================================================
     NOTIFICAÇÃO PARA OS 3 DESAFIOS & TOAST
     ======================================================================== */
  getChallengeSnapshot() {
    return {
      workbook: this.workbook,
      ribbonMode: this.ribbonMode,
      selectedRows: this.selection.type === 'rows' ? this.selection.rows : []
    };
  }

  notifyChallenges(event) {
    this.challenges?.notify(event, this.getChallengeSnapshot());
    this.onWorkbookChanged?.(this.workbook);
  }

  showToast(msg) {
    const el = this.dom.toast;
    if (!el) return;
    el.textContent = msg;
    el.classList.remove('hidden');
    clearTimeout(this.toastTimer);
    this.toastTimer = setTimeout(() => el.classList.add('hidden'), 2600);
  }
}
