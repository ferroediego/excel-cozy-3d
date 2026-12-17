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
  normalizeName,
  shiftFormula,
  toggleLastCellRefAbsolute
} from './formula-engine.js';
import {
  createExercBasicoWorkbook,
  createDefaultExercSheetById,
  migrateExercBasicoWorkbook,
  createListaDeFilmesTemplate,
  createExtraWorkbooksMap,
  createDefaultWorkbookByName
} from './challenges.js';
import {
  FIXA8_DATASET_ID,
  FIXA8_TOTAL_ROWS,
  attachVirtualResolver,
  computeVirtualSheetView,
  getVirtualCellRaw,
  getVirtualColumnUniqueValues,
  matchesNumericFilter
} from './virtual-dataset.js';
import {
  detectSheetColumns,
  pickDefaultChartColumns,
  renderClusteredColumnChartSVG,
  renderChartSVG
} from './charts.js';

const FILES_STORAGE_KEY = 'excelCozy3d_files_v1';
const COLS_COUNT = 26; // A..Z
const ROWS_COUNT = 50; // 1..50 padrão (abas virtualizadas usam sheet.rowCount)

export const NAMED_FILL_COLORS = [
  { name: 'Sem Preenchimento', bg: '' },
  { name: 'Azul, Ênfase 1, Mais Claro 80%', bg: '#d9e1f2' },
  { name: 'Azul Claro', bg: '#00b0f0' },
  { name: 'Verde Claro', bg: '#dcfce7' },
  { name: 'Amarelo Claro', bg: '#fef08a' },
  { name: 'Laranja Claro', bg: '#ffedd5' },
  { name: 'Vermelho Claro', bg: '#fee2e2' },
  { name: 'Cinza Claro', bg: '#e2e8f0' }
];

export const TABLE_STYLES = {
  'light-1': {
    id: 'light-1',
    name: 'Estilo de Tabela Clara 1',
    headerBg: '#ffffff',
    headerColor: '#1f2328',
    headerBorder: '#1f2328',
    stripeBg: '#f2f2f2',
    baseBg: '#ffffff',
    borderColor: '#cbd5e1'
  },
  'light-2': {
    id: 'light-2',
    name: 'Estilo de Tabela Clara 2',
    headerBg: '#d9e2f3',
    headerColor: '#1e3a8a',
    headerBorder: '#4472c4',
    stripeBg: '#e9eff8',
    baseBg: '#ffffff',
    borderColor: '#8ea9db'
  },
  'light-5': {
    id: 'light-5',
    name: 'Estilo de Tabela Clara 5',
    headerBg: '#ffffff',
    headerColor: '#1f2328',
    headerBorder: '#5b9bd5',
    stripeBg: '#ddebf7',
    baseBg: '#ffffff',
    borderColor: '#9bc2e6'
  },
  'light-17': {
    id: 'light-17',
    name: 'Estilo de Tabela Clara 17',
    headerBg: '#d9e1f2',
    headerColor: '#1f2328',
    headerBorder: '#4472c4',
    stripeBg: '#edf2f8',
    baseBg: '#ffffff',
    borderColor: '#b4c6e7'
  }
};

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
        orientation: 'portrait',
        defaultRowHeight: 20,
        rowHeights: {},
        colWidths: {},
        colWidthUnits: {},
        cells: {},
        styles: {},
        merges: [],
        tables: [],
        charts: [],
        sortSpec: [],
        autoFittedCols: []
      }
    ]
  };
}

export class ExcelDesktopApp {
  constructor({ audio, challenges, onStandUp, onMinimizeToDeskOS = null, onWorkbookChanged = null, onPrintTo3D = null }) {
    this.audio = audio;
    this.challenges = challenges;
    this.onStandUp = onStandUp;
    this.onMinimizeToDeskOS = onMinimizeToDeskOS;
    this.onWorkbookChanged = onWorkbookChanged;
    this.onPrintTo3D = onPrintTo3D;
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

    // AutoFill (alça âmbar quando ativo)
    this.autoFillMode = false;
    this.autoFillPreviewCells = [];

    // Edição de célula
    this.isEditing = false;
    this.editBuffer = '';
    this.clipboard = null;

    // Edição inline do Nome da Tabela (Design da Tabela)
    this.editingTableName = null; // null | { tableId, value, replaceOnFirst }

    // Modal Localizar e Substituir (Ctrl+U)
    this.findReplace = null; // null | { activeField: 'find'|'replace', find, replace, formatBg, formatBgName }

    // V4: Gráficos, Classificar, Mover Gráfico, Print Preview & Virtual Scroll
    this.selectedChartId = null;
    this.sortModalState = null;
    this.chartDataState = null;
    this.moveChartState = null;
    this.printPreviewOpen = false;
    this.virtualScrollRaf = null;
    this.lastVirtualWindow = null;

    // V5: Formatação Condicional & Validação de Dados
    this.condFormatModal = null;
    this.validationModal = null;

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
      ribbonPopover: document.getElementById('ribbon-popover'),
      tabTableDesign: document.getElementById('tab-table-design'),
      tabChartDesign: document.getElementById('tab-chart-design'),
      btnAutoFill: document.getElementById('btn-autofill-mode'),
      namebox: document.getElementById('excel-namebox'),
      formulaDisplay: document.getElementById('excel-formula-display'),
      formulaText: document.getElementById('excel-formula-text'),
      formulaCursor: document.getElementById('excel-formula-cursor'),
      gridViewport: document.getElementById('excel-grid-viewport'),
      zoomLayer: document.getElementById('excel-zoom-layer'),
      thead: document.getElementById('excel-thead'),
      tbody: document.getElementById('excel-tbody'),
      chartLayer: document.getElementById('excel-chart-layer'),
      chartSheetView: document.getElementById('excel-chart-sheet-view'),
      emptyWs: document.getElementById('excel-empty-workspace'),
      statusMode: document.getElementById('excel-status-mode'),
      sheetTabs: document.getElementById('excel-sheet-tabs'),
      selectionSummary: document.getElementById('excel-selection-summary'),
      zoomSlider: document.getElementById('zoom-slider'),
      zoomValue: document.getElementById('btn-zoom-value'),
      backstage: document.getElementById('backstage-overlay'),
      backstageContent: document.getElementById('backstage-content'),
      contextMenu: document.getElementById('context-menu'),
      findReplaceModal: document.getElementById('find-replace-modal'),
      frFindField: document.getElementById('fr-find-field'),
      frFindValue: document.getElementById('fr-find-value'),
      frFindCursor: document.getElementById('fr-find-cursor'),
      frReplaceField: document.getElementById('fr-replace-field'),
      frReplaceValue: document.getElementById('fr-replace-value'),
      frReplaceCursor: document.getElementById('fr-replace-cursor'),
      frFormatSwatches: document.getElementById('fr-format-swatches'),
      frFormatStatus: document.getElementById('fr-format-status'),
      sortModal: document.getElementById('sort-modal'),
      sortLevelsList: document.getElementById('sort-levels-list'),
      chartDataModal: document.getElementById('chart-data-modal'),
      cdCatSelect: document.getElementById('cd-cat-select'),
      cdValSelect: document.getElementById('cd-val-select'),
      moveChartModal: document.getElementById('move-chart-modal'),
      mcRadioNew: document.getElementById('mc-radio-new'),
      mcRadioObj: document.getElementById('mc-radio-obj'),
      mcNewNameField: document.getElementById('mc-new-name-field'),
      mcNewNameValue: document.getElementById('mc-new-name-value'),
      mcNewNameCursor: document.getElementById('mc-new-name-cursor'),
      mcObjSelect: document.getElementById('mc-obj-select'),
      printPreviewModal: document.getElementById('print-preview-modal'),
      printPaper: document.getElementById('print-paper'),
      ppOrientBadge: document.getElementById('pp-orient-badge'),
      btnPpPortrait: document.getElementById('btn-pp-portrait'),
      btnPpLandscape: document.getElementById('btn-pp-landscape'),
      dialog: document.getElementById('excel-dialog'),
      dialogTitle: document.getElementById('excel-dialog-title'),
      dialogLabel: document.getElementById('excel-dialog-label'),
      dialogValue: document.getElementById('excel-dialog-value'),
      dialogHint: document.getElementById('excel-dialog-hint'),
      toast: document.getElementById('excel-toast')
    };
  }

  /* ========================================================================
     SISTEMA DE ARQUIVOS SIMULADO (localStorage + Migração Segura V3/V4/V5)
     ======================================================================== */
  ensureWorkbookV5Fields(wb, keyName = '') {
    if (!wb || !Array.isArray(wb.sheets)) return wb;
    const normKey = normalizeName(keyName || wb.name);
    if (normKey === 'EXERC_BASICO_2016') {
      wb = migrateExercBasicoWorkbook(wb);
    } else {
      if (!wb.folder) wb.folder = wb.isSystem ? 'Desafios Extras' : 'Documentos';
      for (const sh of wb.sheets) {
        if (!sh.merges) sh.merges = [];
        if (!sh.tables) sh.tables = [];
        if (!sh.colWidthUnits) sh.colWidthUnits = {};
        if (!sh.autoFittedCols) sh.autoFittedCols = [];
        if (!sh.charts) sh.charts = [];
        if (!sh.sortSpec) sh.sortSpec = [];
        if (!sh.orientation) sh.orientation = 'portrait';
        if (!sh.condFormats) sh.condFormats = [];
        if (!sh.freeze) sh.freeze = { rows: 0, cols: 0 };
        if (!sh.validations) sh.validations = {};
      }
    }
    return wb;
  }

  loadFiles() {
    const base = {
      Exerc_Basico_2016: createExercBasicoWorkbook(),
      ...createExtraWorkbooksMap()
    };
    try {
      const raw = localStorage.getItem(FILES_STORAGE_KEY);
      if (!raw) return base;
      const parsed = JSON.parse(raw);
      const merged = { ...base, ...parsed };
      for (const [key, wb] of Object.entries(merged)) {
        merged[key] = this.ensureWorkbookV5Fields(wb, key);
      }
      return merged;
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
      Exerc_Basico_2016: createExercBasicoWorkbook(),
      ...createExtraWorkbooksMap()
    };
    this.persistFiles();
    this.openWorkbookByName('Exerc_Basico_2016', false);
  }

  /** Restaura uma pasta de trabalho específica (usada pelos Desafios 10–15) sem afetar os outros arquivos */
  resetWorkbookByName(name) {
    const fresh = createDefaultWorkbookByName(name);
    if (!fresh) return;
    const key = fresh.name;
    this.files[key] = deepClone(fresh);
    this.persistFiles();
    if (this.workbook && normalizeName(this.workbook.name.replace(/\.xlsx$/i, '')) === normalizeName(key)) {
      this.workbook = deepClone(fresh);
      this.activeCell = 'A1';
      this.selectedChartId = null;
      this.selection = { type: 'cell', cells: ['A1'], rangeStart: 'A1', rangeEnd: 'A1', rows: [], cols: [] };
      this.editingTableName = null;
      this.isDirty = false;
      this.renderAll();
    }
  }

  /** Lista arquivos agrupados com pasta para o Explorador do DeskOS */
  listFilesForDeskOS() {
    return Object.entries(this.files).map(([key, wb]) => ({
      key,
      name: wb?.name || key,
      folder: wb?.folder || (wb?.isSystem ? 'Desafios Extras' : 'Documentos'),
      isSystem: Boolean(wb?.isSystem),
      sheetsCount: wb?.sheets?.length || 1
    }));
  }

  /** Cria uma nova pasta de trabalho em branco na pasta Documentos (DeskOS Explorer) */
  createNewWorkbookInDocumentos(rawName) {
    const clean = String(rawName ?? '').trim().replace(/\.xlsx$/i, '') || `Planilha_${Object.keys(this.files).length + 1}`;
    const wb = createBlankWorkbook(clean);
    wb.folder = 'Documentos';
    wb.isSystem = false;
    this.files[clean] = deepClone(wb);
    this.persistFiles();
    return clean;
  }

  /** Renomeia arquivo criado pelo usuário em Documentos (protege arquivos de sistema) */
  renameUserFile(oldKey, rawNewName) {
    const existing = this.files[oldKey];
    if (!existing || existing.isSystem) return null;
    const clean = String(rawNewName ?? '').trim().replace(/\.xlsx$/i, '');
    if (!clean || clean === oldKey) return oldKey;
    const renamed = deepClone(existing);
    renamed.name = clean;
    delete this.files[oldKey];
    this.files[clean] = renamed;
    if (this.workbook && normalizeName(this.workbook.name.replace(/\.xlsx$/i, '')) === normalizeName(oldKey)) {
      this.workbook.name = clean;
      this.renderTitlebar();
    }
    this.persistFiles();
    return clean;
  }

  /** Exclui arquivo do usuário em Documentos (protege arquivos de sistema) */
  deleteUserFile(key) {
    const existing = this.files[key];
    if (!existing || existing.isSystem) return false;
    delete this.files[key];
    if (this.workbook && normalizeName(this.workbook.name.replace(/\.xlsx$/i, '')) === normalizeName(key)) {
      this.workbook = null;
      this.renderAll();
    }
    this.persistFiles();
    return true;
  }

  /** Restaura apenas abas específicas de Exerc_Basico_2016 sem afetar as demais abas ou arquivos */
  resetExercSheets(sheetIds = [], { removeChartSheets = false } = {}) {
    if (!sheetIds.length) return;
    if (!this.files.Exerc_Basico_2016) {
      this.files.Exerc_Basico_2016 = createExercBasicoWorkbook();
    }

    const replaceInWb = (wb) => {
      if (!wb || !Array.isArray(wb.sheets)) return;
      if (removeChartSheets) {
        wb.sheets = wb.sheets.filter((s) => s.type !== 'chart');
      }
      for (const id of sheetIds) {
        const fresh = createDefaultExercSheetById(id);
        if (!fresh) continue;
        let idx = wb.sheets.findIndex((s) => s.id === id || normalizeName(s.name) === normalizeName(fresh.name));
        if (idx < 0 && id === 'planilha2') {
          idx = wb.sheets.findIndex((s) => normalizeName(s.name) === 'VENDASPORREGIAO');
        }
        if (idx >= 0) wb.sheets[idx] = fresh;
        else wb.sheets.push(fresh);
      }
      if (wb.activeSheetIndex >= wb.sheets.length) {
        wb.activeSheetIndex = Math.max(0, wb.sheets.length - 1);
      }
    };

    replaceInWb(this.files.Exerc_Basico_2016);
    this.persistFiles();

    if (this.workbook && normalizeName(this.workbook.name.replace(/\.xlsx$/i, '')) === 'EXERC_BASICO_2016') {
      replaceInWb(this.workbook);
      this.activeCell = 'A1';
      this.selectedChartId = null;
      this.selection = { type: 'cell', cells: ['A1'], rangeStart: 'A1', rangeEnd: 'A1', rows: [], cols: [] };
      this.editingTableName = null;
      this.renderAll();
    }
  }

  getActiveSheet() {
    if (!this.workbook) return null;
    const sheet = this.workbook.sheets[this.workbook.activeSheetIndex] || this.workbook.sheets[0] || null;
    if (sheet) {
      if (!sheet.merges) sheet.merges = [];
      if (!sheet.tables) sheet.tables = [];
      if (!sheet.colWidthUnits) sheet.colWidthUnits = {};
      if (!sheet.autoFittedCols) sheet.autoFittedCols = [];
      if (!sheet.charts) sheet.charts = [];
      if (!sheet.sortSpec) sheet.sortSpec = [];
      if (!sheet.orientation) sheet.orientation = 'portrait';
      if (!sheet.condFormats) sheet.condFormats = [];
      if (!sheet.freeze) sheet.freeze = { rows: 0, cols: 0 };
      if (!sheet.validations) sheet.validations = {};
      Object.defineProperty(sheet, '_workbook', {
        value: this.workbook,
        writable: true,
        configurable: true,
        enumerable: false
      });
      if (sheet.datasetId === FIXA8_DATASET_ID) {
        attachVirtualResolver(sheet);
      }
    }
    return sheet;
  }

  getActiveSheetTableNames() {
    const sheet = this.getActiveSheet();
    return (sheet?.tables || []).map((t) => t.name).filter(Boolean);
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

    // Minimizar Excel para o DeskOS
    document.getElementById('btn-minimize-deskos')?.addEventListener('click', () => {
      this.audio?.playClick();
      if (this.isEditing) this.commitCellEditing();
      this.closeContextMenu();
      this.closeRibbonPopover();
      this.closeFindReplace();
      this.closeCondFormatModal();
      this.closeValidationModal();
      this.closeBackstage();
      this.onMinimizeToDeskOS?.();
    });

    // Levantar do PC
    document.getElementById('btn-stand-up')?.addEventListener('click', () => {
      this.audio?.playClick();
      this.closeContextMenu();
      this.closeRibbonPopover();
      this.closeFindReplace();
      this.closeCondFormatModal();
      this.closeValidationModal();
      this.closeBackstage();
      this.onStandUp?.();
    });

    this.bindV5Modals();

    // Opções de Exibição da Faixa de Opções
    const btnRibbonOpt = document.getElementById('btn-ribbon-options');
    btnRibbonOpt?.addEventListener('click', (e) => {
      e.stopPropagation();
      this.audio?.playClick();
      this.closeRibbonPopover();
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

    // Guias da Faixa de Opções (incluindo guia contextual Design da Tabela)
    document.querySelectorAll('.ribbon-tab').forEach((tab) => {
      tab.addEventListener('click', () => {
        this.audio?.playClick();
        this.closeRibbonPopover();
        const id = tab.getAttribute('data-tab');
        if (id === 'arquivo') {
          this.openBackstage('abrir');
          return;
        }
        this.setActiveTab(id);
      });
    });

    // Barra de Fórmulas
    this.dom.formulaDisplay?.addEventListener('click', () => {
      if (!this.workbook) return;
      this.audio?.playClick();
      this.editingTableName = null;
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

    // Botão AutoFill (alterna a alça entre Seleção Verde e AutoFill Âmbar)
    this.dom.btnAutoFill?.addEventListener('click', (e) => {
      e.stopPropagation();
      this.audio?.playClick();
      this.setAutoFillMode(!this.autoFillMode);
    });

    // Botão dedicado de Clique Direito (Mouse Híbrido)
    document.getElementById('btn-right-click')?.addEventListener('click', (e) => {
      e.stopPropagation();
      this.audio?.playClick();
      this.closeRibbonPopover();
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
        initialValue: String(this.getActiveSheet()?.zoom || 100),
        hint: 'Digite o valor (ex.: 100 ou 90) no mini-teclado e clique em OK.',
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
        } else if (act === 'imprimir') {
          this.closeBackstage();
          this.openPrintPreview();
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

    // Modal Localizar e Substituir (Ctrl+U)
    document.getElementById('btn-fr-close')?.addEventListener('click', () => this.closeFindReplace());
    document.getElementById('btn-fr-cancel')?.addEventListener('click', () => this.closeFindReplace());
    document.getElementById('btn-fr-replace-all')?.addEventListener('click', () => {
      this.audio?.playClick();
      this.executeReplaceAll();
    });
    this.dom.frFindField?.addEventListener('click', () => {
      if (!this.findReplace) return;
      this.audio?.playClick();
      this.findReplace.activeField = 'find';
      this.renderFindReplaceModal();
      this.inputOverlay?.showKeyboard();
    });
    this.dom.frReplaceField?.addEventListener('click', () => {
      if (!this.findReplace) return;
      this.audio?.playClick();
      this.findReplace.activeField = 'replace';
      this.renderFindReplaceModal();
      this.inputOverlay?.showKeyboard();
    });

    // V4: Modal Classificar em Múltiplos Níveis
    document.getElementById('btn-sort-close')?.addEventListener('click', () => this.closeSortModal());
    document.getElementById('btn-sort-cancel')?.addEventListener('click', () => this.closeSortModal());
    document.getElementById('btn-sort-add-level')?.addEventListener('click', () => {
      this.audio?.playClick();
      this.addSortLevel();
    });
    document.getElementById('btn-sort-ok')?.addEventListener('click', () => {
      this.audio?.playClick();
      this.confirmSortModal();
    });

    // V4: Modal Selecionar Dados do Gráfico
    document.getElementById('btn-cd-close')?.addEventListener('click', () => this.closeChartDataModal());
    document.getElementById('btn-cd-cancel')?.addEventListener('click', () => this.closeChartDataModal());
    document.getElementById('btn-cd-ok')?.addEventListener('click', () => {
      this.audio?.playClick();
      this.confirmChartDataModal();
    });

    // V4: Modal Mover Gráfico
    document.getElementById('btn-mc-close')?.addEventListener('click', () => this.closeMoveChartModal());
    document.getElementById('btn-mc-cancel')?.addEventListener('click', () => this.closeMoveChartModal());
    document.getElementById('btn-mc-ok')?.addEventListener('click', () => {
      this.audio?.playClick();
      this.confirmMoveChartModal();
    });
    this.dom.mcRadioNew?.addEventListener('change', () => {
      if (!this.moveChartState) return;
      this.moveChartState.dest = 'new';
      this.renderMoveChartModal();
    });
    this.dom.mcRadioObj?.addEventListener('change', () => {
      if (!this.moveChartState) return;
      this.moveChartState.dest = 'object';
      this.renderMoveChartModal();
    });
    this.dom.mcNewNameField?.addEventListener('click', () => {
      if (!this.moveChartState) return;
      this.audio?.playClick();
      this.moveChartState.dest = 'new';
      this.moveChartState.replaceOnFirst = false;
      this.renderMoveChartModal();
      this.inputOverlay?.showKeyboard();
    });

    // V4: Visualizar Impressão
    document.getElementById('btn-pp-close')?.addEventListener('click', () => {
      this.audio?.playClick();
      this.closePrintPreview();
    });
    this.dom.btnPpPortrait?.addEventListener('click', () => {
      this.audio?.playClick();
      this.setPageOrientation('portrait');
      this.renderPrintPreview();
    });
    this.dom.btnPpLandscape?.addEventListener('click', () => {
      this.audio?.playClick();
      this.setPageOrientation('landscape');
      this.renderPrintPreview();
    });
    document.getElementById('btn-print-to-3d')?.addEventListener('click', () => {
      this.printCurrentSheetTo3D();
    });

    // V4: Virtual Scrolling com rAF para planilhas grandes (Fixa8 A1:F5117)
    this.dom.gridViewport?.addEventListener('scroll', () => {
      const sheet = this.getActiveSheet();
      if (!sheet || (sheet.rowCount || ROWS_COUNT) <= 100) return;
      if (this.virtualScrollRaf) return;
      this.virtualScrollRaf = requestAnimationFrame(() => {
        this.virtualScrollRaf = null;
        this.renderVirtualGridRows(sheet);
      });
    }, { passive: true });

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
      if (this.dom.ribbonPopover && !this.dom.ribbonPopover.classList.contains('hidden')) {
        if (!this.dom.ribbonPopover.contains(e.target) && !e.target.closest?.('.rb-btn') && !e.target.closest?.('.xl-filter-btn')) {
          this.closeRibbonPopover();
        }
      }
    });
  }

  setActiveTab(id) {
    this.activeTab = id;
    document.querySelectorAll('.ribbon-tab').forEach((t) => {
      const active = t.getAttribute('data-tab') === id;
      t.classList.toggle('active', active);
      t.setAttribute('aria-selected', String(active));
    });
    this.renderRibbonBody();
  }

  setAutoFillMode(flag) {
    this.autoFillMode = Boolean(flag);
    this.dom.btnAutoFill?.setAttribute('aria-pressed', String(this.autoFillMode));
    this.renderGrid();
    if (this.autoFillMode) {
      this.showToast('AutoFill ativo: arraste a alça âmbar para preencher!');
    }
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
    this.updateContextualTabs();
    this.renderRibbonBody();
    this.renderFormulaBar();
    this.renderGrid();
    this.renderCharts();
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

  updateContextualTabs() {
    const activeTbl = this.getActiveTable();
    const tblTab = this.dom.tabTableDesign;
    if (tblTab) {
      if (activeTbl) {
        tblTab.classList.remove('hidden');
      } else {
        tblTab.classList.add('hidden');
        this.editingTableName = null;
        if (this.activeTab === 'table-design') {
          this.activeTab = 'inicio';
        }
      }
    }

    const activeChart = this.getSelectedChart();
    const chartTab = this.dom.tabChartDesign;
    if (chartTab) {
      if (activeChart) {
        chartTab.classList.remove('hidden');
      } else {
        chartTab.classList.add('hidden');
        if (this.activeTab === 'chart-design') {
          this.activeTab = 'inicio';
        }
      }
    }

    document.querySelectorAll('.ribbon-tab').forEach((t) => {
      const active = t.getAttribute('data-tab') === this.activeTab;
      t.classList.toggle('active', active);
      t.setAttribute('aria-selected', String(active));
    });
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
        if (b.dataAction) btn.setAttribute('data-rb-action', b.dataAction);
        btn.innerHTML = b.html || b.label;
        btn.addEventListener('click', (e) => {
          e.stopPropagation();
          this.audio?.playClick();
          b.onClick(btn, e);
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
          html: `<span class="rb-color-dot" style="background:${style.bg || '#d9e1f2'}"></span>Preenchimento ▾`,
          title: 'Cor de preenchimento (Azul, Ênfase 1, Mais Claro 80%, Azul Claro...)',
          dataAction: 'fill-palette',
          onClick: (btn) => this.openFillColorPopover(btn)
        },
        {
          html: '<span class="rb-color-dot" style="background:#217346"></span>Cor',
          title: 'Cor da fonte',
          onClick: () => this.cycleTextColor()
        },
        { label: 'Bordas', active: Boolean(style.border), onClick: () => this.toggleStyle('border') }
      ]);
      addGroup([
        {
          label: 'Alinhar no Meio',
          active: style.vAlign === 'middle',
          title: 'Alinhamento Vertical: Alinhar no Meio',
          dataAction: 'valign-middle',
          onClick: () => this.setVerticalAlign('middle')
        },
        {
          label: 'Mesclar Células',
          active: Boolean(this.getMergeAtCell(this.activeCell)),
          title: 'Mesclar células selecionadas',
          dataAction: 'merge-cells',
          onClick: () => this.mergeSelection({ center: false })
        },
        {
          label: 'Mesclar e Centralizar',
          active: Boolean(this.getMergeAtCell(this.activeCell)) && style.hAlign === 'center',
          title: 'Mesclar e Centralizar células selecionadas',
          dataAction: 'merge-center',
          onClick: () => this.mergeSelection({ center: true })
        },
        {
          label: 'Orientação ▾',
          active: Boolean(style.rotate),
          title: 'Orientação do texto (ex.: Girar Texto Para Cima)',
          dataAction: 'orientation',
          onClick: (btn) => this.openOrientationPopover(btn)
        },
        { label: 'Quebrar Texto', active: Boolean(style.wrap), title: 'Quebrar texto (Alt+Enter)', onClick: () => this.toggleStyle('wrap') }
      ]);
      addGroup([
        { label: 'R$', active: Boolean(style.currency), title: 'Formato Moeda (R$)', onClick: () => this.toggleStyle('currency') },
        {
          label: '🎨 Form. Condicional',
          active: (sheet?.condFormats || []).length > 0,
          title: 'Formatação Condicional (Maior que, Menor que, Texto que Contém, Escala de Cor)',
          dataAction: 'cond-format',
          onClick: () => this.openCondFormatModal()
        },
        {
          label: 'Formatar como Tabela ▾',
          active: Boolean(this.getActiveTable()),
          title: 'Formatar intervalo como Tabela (Clara 1, Clara 2, Clara 5, Clara 17)',
          dataAction: 'format-table',
          onClick: (btn) => this.openTableStylePopover(btn)
        }
      ]);
      addGroup([
        { label: '+ Linha', title: 'Inserir linha acima da seleção', onClick: () => this.insertRowAtSelection('above') },
        { label: '+ Linha Abaixo', title: 'Inserir linha abaixo da seleção', onClick: () => this.insertRowAtSelection('below') },
        { label: '− Excluir Linha', title: 'Excluir linha selecionada', onClick: () => this.deleteSelectedRow() },
        { label: '+ Coluna', title: 'Inserir coluna à esquerda', onClick: () => this.insertColAtSelection() },
        {
          label: 'Formatar ▾',
          title: 'Altura da Linha, Largura da Coluna e AutoAjuste',
          dataAction: 'format-menu',
          onClick: (btn) => this.openFormatMenuPopover(btn)
        },
        {
          label: '↕ Classificar',
          title: 'Classificar em Múltiplos Níveis (ex.: Vendedor ↑, Valor ↓)',
          dataAction: 'sort-multi',
          onClick: () => this.openSortModal()
        },
        {
          label: '🔍 Localizar',
          title: 'Localizar e Substituir (Ctrl+U)',
          dataAction: 'find-replace',
          onClick: () => this.openFindReplace()
        }
      ]);
    } else if (this.activeTab === 'inserir') {
      addGroup([
        {
          label: 'Formatar como Tabela ▾',
          title: 'Criar Tabela formatada',
          dataAction: 'format-table',
          onClick: (btn) => this.openTableStylePopover(btn)
        },
        {
          label: '📊 Colunas Agrupadas',
          title: 'Inserir Gráfico de Colunas Agrupadas (ex.: Valor × UF)',
          dataAction: 'insert-chart-col',
          onClick: () => this.insertChart('column-clustered')
        },
        {
          label: '📈 Gráfico de Linhas',
          title: 'Inserir Gráfico de Linhas (evolução mensal)',
          dataAction: 'insert-chart-line',
          onClick: () => this.insertChart('line')
        },
        {
          label: '🥧 Gráfico de Pizza',
          title: 'Inserir Gráfico de Pizza (distribuição percentual)',
          dataAction: 'insert-chart-pie',
          onClick: () => this.insertChart('pie')
        }
      ]);
      addGroup([
        { label: '+ Linha Acima', onClick: () => this.insertRowAtSelection('above') },
        { label: '+ Linha Abaixo', onClick: () => this.insertRowAtSelection('below') },
        { label: '+ Coluna', onClick: () => this.insertColAtSelection() },
        { label: '+ Nova Planilha', onClick: () => this.addSheet() }
      ]);
    } else if (this.activeTab === 'layout') {
      const orientLbl = (sheet?.orientation || 'portrait') === 'landscape' ? 'Paisagem' : 'Retrato';
      addGroup([
        {
          label: `Orientação: ${orientLbl} ▾`,
          active: sheet?.orientation === 'landscape',
          title: 'Alternar Orientação da Página (Retrato / Paisagem)',
          dataAction: 'page-orientation',
          onClick: (btn) => this.openPageOrientationPopover(btn)
        },
        {
          label: '🖨️ Visualizar Impressão',
          title: 'Visualizar Impressão da planilha ou gráfico',
          dataAction: 'print-preview',
          onClick: () => this.openPrintPreview()
        }
      ]);
      addGroup([
        { label: '↕ Altura da Linha', onClick: () => this.promptRowHeight() },
        { label: '↔ Largura da Coluna', onClick: () => this.promptColumnWidth() },
        { label: 'AutoAjuste Coluna', onClick: () => this.autoFitSelectedColumns() },
        { label: 'Bordas', onClick: () => this.toggleStyle('border') }
      ]);
    } else if (this.activeTab === 'formulas') {
      addGroup([
        { label: 'Σ SOMA', onClick: () => this.insertQuickFormula('SOMA') },
        { label: 'MÉDIA', onClick: () => this.insertQuickFormula('MÉDIA') },
        { label: 'MÁXIMO', onClick: () => this.insertQuickFormula('MÁXIMO') },
        { label: 'MÍNIMO', onClick: () => this.insertQuickFormula('MÍNIMO') },
        { label: 'SE', onClick: () => this.insertQuickFormula('SE') },
        { label: 'PROCV', onClick: () => this.insertQuickFormula('PROCV') },
        { label: 'SOMASE', onClick: () => this.insertQuickFormula('SOMASE') },
        { label: 'MÉDIASE', onClick: () => this.insertQuickFormula('MÉDIASE') },
        { label: 'CONT.SE', onClick: () => this.insertQuickFormula('CONT.SE') },
        { label: 'CONT.VALORES', onClick: () => this.insertQuickFormula('CONT.VALORES') }
      ]);
    } else if (this.activeTab === 'dados') {
      const tbl = this.getActiveTable() || (sheet?.tables || [])[0] || null;
      const hasFilters = tbl && (Object.keys(tbl.filters || {}).length > 0 || Object.keys(tbl.numFilters || {}).length > 0);
      addGroup([
        {
          label: '↕ Classificar',
          title: 'Classificar em Múltiplos Níveis',
          dataAction: 'sort-multi',
          onClick: () => this.openSortModal()
        },
        {
          label: '✓ Validação de Dados',
          title: 'Criar Lista Suspensa nas células selecionadas',
          dataAction: 'data-validation',
          onClick: () => this.openValidationModal()
        },
        {
          label: 'Formatar como Tabela ▾',
          title: 'Criar ou alterar estilo de Tabela',
          dataAction: 'format-table',
          onClick: (btn) => this.openTableStylePopover(btn)
        },
        ...(hasFilters
          ? [{
              label: 'Limpar Filtros',
              title: 'Remover todos os filtros ativos da tabela',
              dataAction: 'clear-table-filters',
              onClick: () => this.clearTableFilters(tbl.id)
            }]
          : [])
      ]);
    } else if (this.activeTab === 'exibir') {
      const frozenActive = (sheet?.freeze?.rows || 0) > 0 || (sheet?.freeze?.cols || 0) > 0;
      addGroup([
        {
          label: '❄️ Congelar Painéis ▾',
          active: frozenActive,
          title: 'Congelar Linha Superior, Primeira Coluna ou Descongelar',
          dataAction: 'freeze-panes',
          onClick: (btn) => this.openFreezePanesPopover(btn)
        },
        { label: 'Zoom 100%', onClick: () => this.setZoom(100) },
        { label: 'Zoom 90%', onClick: () => this.setZoom(90) },
        { label: 'Somente Guias', active: this.ribbonMode === 'tabs-only', onClick: () => this.setRibbonMode(this.ribbonMode === 'tabs-only' ? 'full' : 'tabs-only') }
      ]);
    } else if (this.activeTab === 'table-design') {
      const tbl = this.getActiveTable();
      if (!tbl) return;

      // Grupo 1: Nome da Tabela (editável via mini-teclado + ENTER!)
      const nameGrp = document.createElement('div');
      nameGrp.className = 'ribbon-group';
      const wrap = document.createElement('div');
      wrap.className = 'rb-tbl-name-wrap';

      const lbl = document.createElement('span');
      lbl.className = 'rb-tbl-name-label';
      lbl.textContent = 'Nome da Tabela:';

      const isEd = this.editingTableName && this.editingTableName.tableId === tbl.id;
      const box = document.createElement('div');
      box.className = `rb-tbl-name-box ${isEd ? 'editing' : ''}`;
      box.setAttribute('role', 'textbox');
      box.setAttribute('aria-readonly', 'true');
      box.setAttribute('data-table-name-box', 'true');
      box.title = 'Clique para renomear a tabela e pressione ENTER';
      box.innerHTML = `<span>${isEd ? this.editingTableName.value : tbl.name}</span>${isEd ? '<span class="fb-cursor"></span>' : ''}`;
      box.addEventListener('click', (e) => {
        e.stopPropagation();
        this.audio?.playClick();
        this.startEditingTableName(tbl);
      });

      wrap.appendChild(lbl);
      wrap.appendChild(box);

      if (isEd) {
        const okBtn = document.createElement('button');
        okBtn.type = 'button';
        okBtn.className = 'rb-btn is-active';
        okBtn.textContent = '✓';
        okBtn.title = 'Confirmar Nome da Tabela (ENTER)';
        okBtn.addEventListener('click', (e) => {
          e.stopPropagation();
          this.audio?.playClick();
          this.commitTableNameEdit();
        });
        wrap.appendChild(okBtn);
      }

      nameGrp.appendChild(wrap);
      body.appendChild(nameGrp);

      // Grupo 2: Ferramentas da Tabela
      const hasFilters = Object.keys(tbl.filters || {}).length > 0 || Object.keys(tbl.numFilters || {}).length > 0;
      addGroup([
        {
          label: '↕ Classificar',
          title: 'Classificar tabela em múltiplos níveis',
          dataAction: 'sort-multi',
          onClick: () => this.openSortModal()
        },
        {
          label: 'Converter em Intervalo',
          title: 'Remove a estrutura de tabela mantendo os dados clássicos',
          dataAction: 'convert-to-range',
          onClick: () => this.convertActiveTableToRange()
        },
        ...(hasFilters
          ? [{
              label: 'Limpar Filtros',
              title: 'Exibir todas as linhas da tabela novamente',
              dataAction: 'clear-table-filters',
              onClick: () => this.clearTableFilters(tbl.id)
            }]
          : [])
      ]);

      // Grupo 3: Estilos rápidos
      addGroup(
        Object.values(TABLE_STYLES).map((st) => ({
          label: st.name.replace('Estilo de Tabela ', ''),
          title: st.name,
          active: tbl.style === st.id,
          dataAction: `table-style-${st.id}`,
          onClick: () => this.changeActiveTableStyle(st.id)
        }))
      );
    } else if (this.activeTab === 'chart-design') {
      const ch = this.getSelectedChart();
      if (!ch) return;
      addGroup([
        {
          label: '📊 Selecionar Dados',
          title: 'Configurar colunas de Categoria (UF) e Valores (Valor)',
          dataAction: 'chart-select-data',
          onClick: () => this.openChartDataModal()
        },
        {
          label: '↗ Mover Gráfico',
          title: 'Mover gráfico para uma Nova Planilha dedicada',
          dataAction: 'chart-move',
          onClick: () => this.openMoveChartModal()
        }
      ]);
      addGroup([
        {
          label: '🖨️ Visualizar Impressão',
          title: 'Prévia de impressão do gráfico (Retrato / Paisagem)',
          dataAction: 'print-preview',
          onClick: () => this.openPrintPreview()
        },
        {
          label: '🗑 Excluir Gráfico',
          title: 'Remover gráfico selecionado',
          dataAction: 'chart-delete',
          onClick: () => this.deleteSelectedChart()
        }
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

    const raw = this.isEditing
      ? this.editBuffer
      : (sheet?.datasetId === FIXA8_DATASET_ID ? getVirtualCellRaw(sheet, this.activeCell) : (sheet?.cells?.[this.activeCell] ?? ''));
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

  /** Inicia seleção de intervalo tátil (verde) OU preenchimento AutoFill (âmbar) arrastando a alça */
  startRangeHandleDrag(e, startCellId) {
    e.stopPropagation();
    e.preventDefault();
    const pointerId = e.pointerId;
    const isAutoFill = this.autoFillMode;
    this.audio?.playClick();

    let lastEndId = startCellId;

    const computeAutoFillTargets = (originId, targetId) => {
      const a = parseCellRef(originId);
      const b = parseCellRef(targetId);
      if (!a || !b) return [];
      const dc = b.col - a.col;
      const dr = b.row - a.row;
      if (dc === 0 && dr === 0) return [];
      const out = [];
      if (Math.abs(dr) >= Math.abs(dc)) {
        const step = dr > 0 ? 1 : -1;
        for (let r = a.row + step; step > 0 ? r <= b.row : r >= b.row; r += step) {
          out.push(`${colIndexToLetter(a.col)}${r}`);
        }
      } else {
        const step = dc > 0 ? 1 : -1;
        for (let c = a.col + step; step > 0 ? c <= b.col : c >= b.col; c += step) {
          out.push(`${colIndexToLetter(c)}${a.row}`);
        }
      }
      return out;
    };

    const onMove = (ev) => {
      if (ev.pointerId !== pointerId) return;
      const hit = document.elementFromPoint(ev.clientX, ev.clientY);
      const cellEl = hit?.closest?.('[data-xl-cell]');
      const endId = cellEl?.getAttribute?.('data-xl-cell');
      if (!endId || endId === lastEndId) return;
      lastEndId = endId;

      if (isAutoFill) {
        this.autoFillPreviewCells = computeAutoFillTargets(startCellId, endId);
        this.renderGrid();
      } else {
        this.selectCellRange(startCellId, endId);
      }
    };

    const onUp = (ev) => {
      if (ev.pointerId !== pointerId) return;
      window.removeEventListener('pointermove', onMove);
      window.removeEventListener('pointerup', onUp);
      window.removeEventListener('pointercancel', onUp);

      if (isAutoFill) {
        const targets = [...this.autoFillPreviewCells];
        this.autoFillPreviewCells = [];
        this.autoFillMode = false;
        this.dom.btnAutoFill?.setAttribute('aria-pressed', 'false');
        if (targets.length > 0) {
          this.applyAutoFill(startCellId, targets);
        } else {
          this.renderGrid();
        }
      }
    };

    window.addEventListener('pointermove', onMove);
    window.addEventListener('pointerup', onUp);
    window.addEventListener('pointercancel', onUp);
  }

  applyAutoFill(originId, targetIds) {
    if (!this.workbook || !targetIds.length) return;
    const sheet = this.getActiveSheet();
    const originRef = parseCellRef(originId);
    if (!originRef) return;

    this.pushUndo();
    const raw = String(sheet.cells?.[originId] ?? '');
    const originStyle = sheet.styles?.[originId] ? deepClone(sheet.styles[originId]) : null;
    const months = ['Jan', 'Fev', 'Mar', 'Abr', 'Mai', 'Jun', 'Jul', 'Ago', 'Set', 'Out', 'Nov', 'Dez'];
    const monthIdx = months.findIndex((m) => normalizeName(m) === normalizeName(raw));
    const trailingNumMatch = /^(.+?)(\d+)$/.exec(raw.trim());
    const pureNum = !raw.trim().startsWith('=') && !raw.includes('/') ? parsePtBrNumber(raw) : NaN;

    targetIds.forEach((tid, idx) => {
      const tRef = parseCellRef(tid);
      if (!tRef) return;
      const dc = tRef.col - originRef.col;
      const dr = tRef.row - originRef.row;
      const step = idx + 1;

      if (raw.trim().startsWith('=')) {
        sheet.cells[tid] = shiftFormula(raw, dc, dr);
      } else if (monthIdx >= 0) {
        sheet.cells[tid] = months[(monthIdx + step) % 12];
      } else if (!Number.isNaN(pureNum) && raw.trim() !== '') {
        const nextVal = pureNum + step;
        sheet.cells[tid] = Number.isInteger(nextVal) ? String(nextVal) : formatPtBrNumber(nextVal);
      } else if (trailingNumMatch) {
        sheet.cells[tid] = `${trailingNumMatch[1]}${parseInt(trailingNumMatch[2], 10) + step}`;
      } else {
        sheet.cells[tid] = raw;
      }

      if (originStyle) {
        sheet.styles[tid] = deepClone(originStyle);
      }
    });

    this.isDirty = true;
    this.selectCellRange(originId, targetIds[targetIds.length - 1]);
    this.showToast(`AutoFill aplicado em ${targetIds.length} célula(s)!`);
    this.notifyChallenges({ type: 'autofill', origin: originId, targets: targetIds });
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
    this.notifyChallenges({ type: 'select_range', range: `${startId}:${endId}` });
  }

  applyFormulaSuggestion(token) {
    if (!this.isEditing) {
      this.isEditing = true;
      this.editBuffer = `=${token}`;
    } else {
      const m = /(^=|[+\-*/(;:\s])([A-Za-zÀ-ÿ0-9_.]*)$/.exec(this.editBuffer);
      if (m) {
        const prefixLen = m[2].length;
        this.editBuffer = this.editBuffer.slice(0, this.editBuffer.length - prefixLen) + token;
      } else {
        this.editBuffer += token;
      }
    }
    this.renderFormulaBar();
  }

  renderGrid() {
    if (!this.workbook) {
      this.dom.gridViewport.classList.add('hidden');
      this.dom.chartSheetView?.classList.add('hidden');
      this.dom.emptyWs.classList.remove('hidden');
      return;
    }

    const sheet = this.getActiveSheet();
    this.dom.emptyWs.classList.add('hidden');

    // Aba dedicada de Gráfico (ex.: Gráfico1 após Mover Gráfico → Nova Planilha)
    if (sheet?.type === 'chart') {
      this.dom.gridViewport.classList.add('hidden');
      this.dom.chartLayer?.classList.add('hidden');
      this.dom.chartSheetView?.classList.remove('hidden');
      return;
    }

    this.dom.chartSheetView?.classList.add('hidden');
    this.dom.chartLayer?.classList.remove('hidden');
    this.dom.gridViewport.classList.remove('hidden');

    const zoomScale = (sheet.zoom || 100) / 100;
    this.dom.zoomLayer.style.transform = `scale(${zoomScale})`;

    const activeRef = parseCellRef(this.activeCell);
    const selectedRowSet = new Set(this.selection.rows);
    const selectedColSet = new Set(this.selection.cols);
    const selectedCellSet = new Set(this.selection.cells);
    const autoFillSet = new Set(this.autoFillPreviewCells);

    // THEAD (Canto + A..Z)
    const headTr = document.createElement('tr');
    const cornerTh = document.createElement('th');
    cornerTh.className = `xl-corner ${this.selection.type === 'all' ? 'selected' : ''}`;
    cornerTh.textContent = '◢';
    cornerTh.title = 'Selecionar toda a planilha';
    cornerTh.addEventListener('click', () => this.selectAll());
    headTr.appendChild(cornerTh);

    const freezeRows = sheet.freeze?.rows || 0;
    const freezeCols = sheet.freeze?.cols || 0;
    const visibleColCount = sheet.datasetId === FIXA8_DATASET_ID ? 10 : COLS_COUNT;
    for (let c = 0; c < visibleColCount; c++) {
      const th = document.createElement('th');
      const letter = colIndexToLetter(c);
      const isColSel =
        this.selection.type === 'all' ||
        selectedColSet.has(c) ||
        (this.selection.type === 'cell' && activeRef?.col === c);
      th.className = `xl-col-hdr ${isColSel ? 'selected' : ''} ${c < freezeCols ? 'xl-frozen-col' : ''}`;
      th.textContent = letter;
      th.setAttribute('data-xl-col', letter);
      const w = sheet.colWidths?.[c] || 88;
      th.style.width = `${w}px`;
      th.style.minWidth = `${w}px`;
      th.addEventListener('click', (e) => this.handleColHeaderClick(c, e));
      th.addEventListener('contextmenu', (e) => {
        e.preventDefault();
        if (!selectedColSet.has(c)) this.handleColHeaderClick(c, e);
        this.openContextMenuForSelection(e.clientX, e.clientY);
      });
      this.attachLongPress(th, (x, y) => {
        if (!selectedColSet.has(c)) this.handleColHeaderClick(c);
        this.openContextMenuForSelection(x, y);
      });
      headTr.appendChild(th);
    }

    this.dom.thead.innerHTML = '';
    this.dom.thead.appendChild(headTr);

    // VIRTUAL SCROLLING PARA PLANILHAS GRANDES (> 100 linhas, ex.: Fixa8 A1:F5117)
    if ((sheet.rowCount || ROWS_COUNT) > 100 && sheet.datasetId === FIXA8_DATASET_ID) {
      this.lastVirtualWindow = null;
      this.renderVirtualGridRows(sheet, true);
      return;
    }

    // Pré-computa linhas ocultas por filtros de tabela + mapa de mesclagens + mapa de tabelas
    const hiddenRows = this.getHiddenRowsSet(sheet);
    const { masters: mergeMasters, covered: mergeCovered } = this.buildMergeMaps(sheet);
    const tableBoundsList = (sheet.tables || [])
      .map((tbl) => ({ tbl, bounds: this.parseTableBounds(tbl) }))
      .filter((x) => Boolean(x.bounds));

    const getTableInfo = (r, c) => {
      for (const item of tableBoundsList) {
        const b = item.bounds;
        if (r >= b.minR && r <= b.maxR && c >= b.minC && c <= b.maxC) {
          return {
            tbl: item.tbl,
            bounds: b,
            styleDef: TABLE_STYLES[item.tbl.style] || TABLE_STYLES['light-5'],
            isHeader: r === b.minR,
            isStripe: r > b.minR && (r - b.minR) % 2 === 1
          };
        }
      }
      return null;
    };

    // TBODY padrão (Linhas 1..50)
    const frag = document.createDocumentFragment();
    for (let r = 1; r <= ROWS_COUNT; r++) {
      const tr = document.createElement('tr');
      const rowH = sheet.rowHeights?.[r] ?? sheet.defaultRowHeight ?? 20;
      const visualH = Math.max(20, Math.round(rowH * 1.15));
      tr.style.height = `${visualH}px`;
      tr.setAttribute('data-xl-row-tr', String(r));
      if (r <= freezeRows) {
        tr.classList.add('xl-frozen-row');
      }
      if (hiddenRows.has(r)) {
        tr.classList.add('xl-row-hidden');
      }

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
        if (mergeCovered.has(cellId)) continue;

        const mergeInfo = mergeMasters.get(cellId) || null;
        const td = document.createElement('td');
        td.className = `xl-cell ${c < freezeCols ? 'xl-frozen-col' : ''}`;
        td.setAttribute('data-xl-cell', cellId);

        let cellW = sheet.colWidths?.[c] || 88;
        let cellH = visualH;
        if (mergeInfo) {
          const spanCols = mergeInfo.maxC - mergeInfo.minC + 1;
          const spanRows = mergeInfo.maxR - mergeInfo.minR + 1;
          if (spanCols > 1) td.colSpan = spanCols;
          if (spanRows > 1) td.rowSpan = spanRows;
          td.classList.add('xl-merged');
          cellW = 0;
          for (let mc = mergeInfo.minC; mc <= mergeInfo.maxC; mc++) {
            cellW += sheet.colWidths?.[mc] || 88;
          }
          cellH = 0;
          for (let mr = mergeInfo.minR; mr <= mergeInfo.maxR; mr++) {
            const mh = sheet.rowHeights?.[mr] ?? sheet.defaultRowHeight ?? 20;
            cellH += Math.max(20, Math.round(mh * 1.15));
          }
        }
        td.style.width = `${cellW}px`;
        td.style.minWidth = `${cellW}px`;
        td.style.height = `${cellH}px`;

        const ev = evaluateCell(cellId, sheet, new Set(), this.workbook);
        const style = sheet.styles?.[cellId] || {};
        const tblInfo = getTableInfo(r, c);
        const condStyle = this.evaluateConditionalStyle(cellId, ev, sheet);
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
        if (style.hAlign === 'center') td.classList.add('align-center');
        else if (style.hAlign === 'right') td.classList.add('align-right');
        if (style.vAlign === 'middle') td.classList.add('valign-middle');
        else if (style.vAlign === 'top') td.classList.add('valign-top');
        if (style.rotate === 'up') td.classList.add('rotate-up');
        else if (style.rotate === 'down') td.classList.add('rotate-down');

        if (condStyle?.bg) {
          td.style.background = condStyle.bg;
        } else if (tblInfo) {
          const stDef = tblInfo.styleDef;
          if (tblInfo.isHeader) {
            td.classList.add('xl-tbl-header');
            td.style.background = style.bg || stDef.headerBg;
            td.style.borderTop = `2px solid ${stDef.headerBorder}`;
            td.style.borderBottom = `2px solid ${stDef.headerBorder}`;
          } else {
            td.style.background = style.bg || (tblInfo.isStripe ? stDef.stripeBg : stDef.baseBg);
            td.style.borderBottomColor = stDef.borderColor;
            if (r === tblInfo.bounds.maxR) {
              td.style.borderBottom = `2px solid ${stDef.headerBorder}`;
            }
          }
        } else if (style.bg) {
          td.style.background = style.bg;
        }

        const inSelection =
          this.selection.type === 'all' ||
          selectedRowSet.has(r) ||
          selectedColSet.has(c) ||
          selectedCellSet.has(cellId);

        if (inSelection && !(this.selection.type === 'cell' && this.selection.cells.length === 1)) {
          td.classList.add('in-selection');
        }
        if (autoFillSet.has(cellId)) {
          td.classList.add('autofill-preview');
        }
        const isActiveCell = cellId === this.activeCell && this.selection.type !== 'all';
        if (isActiveCell) {
          td.classList.add('is-active');
        }

        const inner = document.createElement('div');
        inner.className = 'xl-cell-inner';
        if (style.bold || tblInfo?.isHeader) inner.style.fontWeight = '700';
        if (style.italic) inner.style.fontStyle = 'italic';
        if (condStyle?.color) inner.style.color = condStyle.color;
        else if (style.color) inner.style.color = style.color;
        else if (tblInfo?.isHeader) inner.style.color = tblInfo.styleDef.headerColor;

        const textSpan = document.createElement('span');
        textSpan.className = 'xl-cell-text';
        textSpan.textContent = display;
        inner.appendChild(textSpan);

        if (tblInfo?.isHeader) {
          const fBtn = document.createElement('button');
          fBtn.type = 'button';
          const isFiltered = Array.isArray(tblInfo.tbl.filters?.[c]) || Boolean(tblInfo.tbl.numFilters?.[c]);
          fBtn.className = `xl-filter-btn ${isFiltered ? 'is-filtered' : ''}`;
          fBtn.setAttribute('data-filter-table', tblInfo.tbl.id);
          fBtn.setAttribute('data-filter-col', String(c));
          fBtn.title = isFiltered ? `Filtro ativo em ${display}` : `Filtrar coluna ${display}`;
          fBtn.textContent = '▾';
          fBtn.addEventListener('click', (evClick) => {
            evClick.stopPropagation();
            this.audio?.playClick();
            this.openTableFilterPopover(tblInfo.tbl, c, fBtn);
          });
          inner.appendChild(fBtn);
        }

        const valRule = sheet.validations?.[cellId];
        if (valRule && Array.isArray(valRule.items) && valRule.items.length > 0 && !tblInfo?.isHeader) {
          td.classList.add('has-validation');
          const vBtn = document.createElement('button');
          vBtn.type = 'button';
          vBtn.className = 'xl-val-btn';
          vBtn.setAttribute('data-val-cell', cellId);
          vBtn.title = 'Escolher item da lista suspensa';
          vBtn.textContent = '▾';
          vBtn.addEventListener('click', (evClick) => {
            evClick.stopPropagation();
            this.audio?.playClick();
            this.openCellValidationPicker(cellId, valRule.items, vBtn);
          });
          inner.appendChild(vBtn);
        }

        td.appendChild(inner);

        if (isActiveCell) {
          const handle = document.createElement('span');
          handle.className = `xl-range-handle ${this.autoFillMode ? 'is-autofill' : ''}`;
          handle.setAttribute('data-range-handle', 'true');
          handle.title = this.autoFillMode
            ? 'Arraste para preencher células (AutoFill)'
            : 'Arraste para selecionar um intervalo';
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

  /** Renderizador virtualizado de 60fps para Fixa8 (A1:F5117): mantém < 40 TRs no DOM! */
  renderVirtualGridRows(sheet, force = false) {
    const view = computeVirtualSheetView(sheet);
    if (!view) return;

    const visibleRows = view.visibleDisplayRows; // [1, 2, ... 5117] ou filtrado (ex.: 19 linhas)
    const totalCount = visibleRows.length;
    const visualH = Math.max(22, Math.round((sheet.defaultRowHeight || 20) * 1.15));
    const zoomScale = (sheet.zoom || 100) / 100;
    const vp = this.dom.gridViewport;
    const scrollTop = (vp?.scrollTop || 0) / zoomScale;
    const vpHeight = (vp?.clientHeight || 240) / zoomScale;

    const BUFFER = 7;
    const firstIdx = Math.max(0, Math.floor(scrollTop / visualH) - BUFFER);
    const visibleCount = Math.ceil(vpHeight / visualH) + BUFFER * 2;
    const lastIdx = Math.min(totalCount - 1, firstIdx + visibleCount);

    // Sempre inclui a linha 1 (cabeçalho da tabela) quando o usuário está no topo ou janela inclui 0
    const winKey = `${firstIdx}:${lastIdx}:${totalCount}`;
    if (!force && this.lastVirtualWindow === winKey) return;
    this.lastVirtualWindow = winKey;

    const tbl = (sheet.tables || [])[0] || null;
    const tblStyle = tbl ? (TABLE_STYLES[tbl.style] || TABLE_STYLES['light-2']) : null;
    const tblBounds = tbl ? this.parseTableBounds(tbl) : null;
    const activeRef = parseCellRef(this.activeCell);
    const selectedColSet = new Set(this.selection.cols);
    const selectedRowSet = new Set(this.selection.rows);
    const visibleColCount = 10;

    const frag = document.createDocumentFragment();

    // Spacer superior
    if (firstIdx > 0) {
      const topTr = document.createElement('tr');
      topTr.className = 'xl-vspacer';
      const topTd = document.createElement('td');
      topTd.colSpan = visibleColCount + 1;
      topTd.style.height = `${firstIdx * visualH}px`;
      topTr.appendChild(topTd);
      frag.appendChild(topTr);
    }

    for (let idx = firstIdx; idx <= lastIdx; idx++) {
      const r = visibleRows[idx];
      const tr = document.createElement('tr');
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
      tr.appendChild(rTh);

      for (let c = 0; c < visibleColCount; c++) {
        const cellId = `${colIndexToLetter(c)}${r}`;
        const td = document.createElement('td');
        td.className = 'xl-cell';
        td.setAttribute('data-xl-cell', cellId);
        const w = sheet.colWidths?.[c] || 88;
        td.style.width = `${w}px`;
        td.style.minWidth = `${w}px`;
        td.style.height = `${visualH}px`;

        const rawVal = getVirtualCellRaw(sheet, cellId);
        const isTblCell = tblBounds && r >= tblBounds.minR && r <= tblBounds.maxR && c >= tblBounds.minC && c <= tblBounds.maxC;
        const isHeader = isTblCell && r === tblBounds.minR;
        const isStripe = isTblCell && r > tblBounds.minR && (idx % 2 === 1);
        const isNum = c === 2 && r > 1 && rawVal !== '';
        const display = isNum ? `R$ ${rawVal}` : String(rawVal ?? '');

        if (isNum) td.classList.add('is-num');
        if (isTblCell && tblStyle) {
          if (isHeader) {
            td.classList.add('xl-tbl-header');
            td.style.background = tblStyle.headerBg;
            td.style.borderTop = `2px solid ${tblStyle.headerBorder}`;
            td.style.borderBottom = `2px solid ${tblStyle.headerBorder}`;
          } else {
            td.style.background = isStripe ? tblStyle.stripeBg : tblStyle.baseBg;
            td.style.borderBottomColor = tblStyle.borderColor;
          }
        }

        const isActiveCell = cellId === this.activeCell && this.selection.type !== 'all';
        if (isActiveCell) td.classList.add('is-active');
        else if (selectedColSet.has(c) || selectedRowSet.has(r) || this.selection.type === 'all') {
          td.classList.add('in-selection');
        }

        const inner = document.createElement('div');
        inner.className = 'xl-cell-inner';
        if (r === 1) inner.style.fontWeight = '700';
        if (isHeader && tblStyle) inner.style.color = tblStyle.headerColor;

        const textSpan = document.createElement('span');
        textSpan.className = 'xl-cell-text';
        textSpan.textContent = display;
        inner.appendChild(textSpan);

        if (isHeader && tbl) {
          const fBtn = document.createElement('button');
          fBtn.type = 'button';
          const isFiltered = Array.isArray(tbl.filters?.[c]) || Boolean(tbl.numFilters?.[c]);
          fBtn.className = `xl-filter-btn ${isFiltered ? 'is-filtered' : ''}`;
          fBtn.setAttribute('data-filter-table', tbl.id);
          fBtn.setAttribute('data-filter-col', String(c));
          fBtn.title = isFiltered ? `Filtro ativo em ${display}` : `Filtrar coluna ${display}`;
          fBtn.textContent = '▾';
          fBtn.addEventListener('click', (ev) => {
            ev.stopPropagation();
            this.audio?.playClick();
            this.openTableFilterPopover(tbl, c, fBtn);
          });
          inner.appendChild(fBtn);
        }

        td.appendChild(inner);
        td.addEventListener('click', (e) => this.handleCellClick(cellId, e));
        tr.appendChild(td);
      }
      frag.appendChild(tr);
    }

    // Spacer inferior
    const remaining = totalCount - 1 - lastIdx;
    if (remaining > 0) {
      const botTr = document.createElement('tr');
      botTr.className = 'xl-vspacer';
      const botTd = document.createElement('td');
      botTd.colSpan = visibleColCount + 1;
      botTd.style.height = `${remaining * visualH}px`;
      botTr.appendChild(botTd);
      frag.appendChild(botTr);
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
      btn.textContent = sh.type === 'chart' ? `📊 ${sh.name}` : sh.name;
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

    // Resumo inteligente na Barra de Status
    if (sheet?.type === 'chart') {
      const orient = sheet.orientation === 'landscape' ? 'Paisagem' : 'Retrato';
      this.dom.selectionSummary.textContent = `Aba de Gráfico · ${orient}`;
    } else if (sheet?.datasetId === FIXA8_DATASET_ID) {
      const view = computeVirtualSheetView(sheet);
      const shown = Math.max(0, (view?.visibleDisplayRows?.length || 1) - 1);
      const total = FIXA8_TOTAL_ROWS - 1;
      this.dom.selectionSummary.textContent = shown < total
        ? `${shown} de ${total.toLocaleString('pt-BR')} registros`
        : `${FIXA8_TOTAL_ROWS.toLocaleString('pt-BR')} linhas (Virtual)`;
    } else if (this.selection.type === 'rows' && this.selection.rows.length > 0) {
      this.dom.selectionSummary.textContent = `${this.selection.rows.length} linha(s) · Alt: ${sheet.rowHeights?.[this.selection.rows[0]] ?? sheet.defaultRowHeight}`;
    } else if (this.selection.type === 'cols' && this.selection.cols.length > 0) {
      const c0 = this.selection.cols[0];
      const u = sheet.colWidthUnits?.[c0] ?? Math.round((sheet.colWidths?.[c0] || 88) / 7.5);
      this.dom.selectionSummary.textContent = `${this.selection.cols.length} col(s) · Larg: ${u}`;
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
     INTERAÇÃO COM CÉLULAS, LINHAS (CTRL MULTI-SELEÇÃO) E COLUNAS (SHIFT/CTRL)
     ======================================================================== */
  handleCellClick(cellId, e = null) {
    if (!this.workbook) return;
    this.closeRibbonPopover();
    if (this.editingTableName) this.commitTableNameEdit();
    if (this.selectedChartId) {
      this.selectedChartId = null;
    }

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
    this.closeRibbonPopover();
    if (this.editingTableName) this.commitTableNameEdit();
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
    this.closeRibbonPopover();
    if (this.editingTableName) this.commitTableNameEdit();
    if (this.isEditing) this.commitCellEditing();
    this.audio?.playClick();

    const ctrl = Boolean(e?.ctrlKey || e?.metaKey || this.inputOverlay?.isCtrlActive());
    const shift = Boolean(e?.shiftKey || this.inputOverlay?.isShiftActive());

    if (shift && (this.selection.type === 'cols' || this.activeCell)) {
      const anchorCol =
        this.selection.type === 'cols' && this.selection.cols.length > 0
          ? this.selection.cols[0]
          : (parseCellRef(this.activeCell)?.col ?? colIdx);
      const minC = Math.min(anchorCol, colIdx);
      const maxC = Math.max(anchorCol, colIdx);
      const cols = [];
      for (let c = minC; c <= maxC; c++) cols.push(c);
      this.selection = { type: 'cols', cells: [], rows: [], cols };
      this.inputOverlay?.consumeArmedModifiers();
    } else if (ctrl && this.selection.type === 'cols') {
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
     ENTRADA DE TECLADO (ROTEAMENTO: DIÁLOGO / LOCALIZAR / NOME TABELA / PLANILHA)
     ======================================================================== */
  handleKeyInput({ key, ctrl = false, shift = false, alt = false }) {
    // 1) Se um diálogo customizado está aberto (Altura / Largura / Renomear / Salvar Como / Zoom)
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

    // 1.2) Se o modal Formatação Condicional está aberto (zero teclado nativo)
    if (this.condFormatModal) {
      if (key === 'Escape') {
        this.closeCondFormatModal();
      } else if (key === 'Enter') {
        this.applyCondFormatFromModal();
      } else if (key === 'Backspace') {
        this.condFormatModal.value = this.condFormatModal.value.slice(0, -1);
        this.renderCondFormatModal();
      } else if (key.length === 1 && !ctrl && !alt) {
        this.condFormatModal.value += key;
        this.renderCondFormatModal();
      }
      return;
    }

    // 1.3) Se o modal Validação de Dados (Lista Suspensa) está aberto
    if (this.validationModal) {
      if (key === 'Escape') {
        this.closeValidationModal();
      } else if (key === 'Enter') {
        this.confirmValidationModal();
      } else if (key === 'Backspace') {
        this.validationModal.value = this.validationModal.value.slice(0, -1);
        this.renderValidationModal();
      } else if (key.length === 1 && !ctrl && !alt) {
        this.validationModal.value += key;
        this.renderValidationModal();
      }
      return;
    }

    // 2) Se o modal Localizar e Substituir está aberto
    if (this.findReplace) {
      const fKey = this.findReplace.activeField;
      if (key === 'Escape') {
        this.closeFindReplace();
      } else if (key === 'Tab') {
        this.findReplace.activeField = fKey === 'find' ? 'replace' : 'find';
        this.renderFindReplaceModal();
      } else if (key === 'Enter') {
        this.executeReplaceAll();
      } else if (key === 'Backspace') {
        this.findReplace[fKey] = this.findReplace[fKey].slice(0, -1);
        this.renderFindReplaceModal();
      } else if (key.length === 1 && !ctrl && !alt) {
        this.findReplace[fKey] += key;
        this.renderFindReplaceModal();
      }
      return;
    }

    // 2.5) Se o modal Mover Gráfico está aberto
    if (this.moveChartState) {
      if (key === 'Escape') {
        this.closeMoveChartModal();
      } else if (key === 'Enter') {
        this.confirmMoveChartModal();
      } else if (this.moveChartState.dest === 'new') {
        if (key === 'Backspace') {
          this.moveChartState.replaceOnFirst = false;
          this.moveChartState.newName = this.moveChartState.newName.slice(0, -1);
          this.renderMoveChartModal();
        } else if (key.length === 1 && !ctrl && !alt) {
          if (this.moveChartState.replaceOnFirst) {
            this.moveChartState.newName = key;
            this.moveChartState.replaceOnFirst = false;
          } else {
            this.moveChartState.newName += key;
          }
          this.renderMoveChartModal();
        }
      }
      return;
    }

    if (this.sortModalState && key === 'Escape') {
      this.closeSortModal();
      return;
    }
    if (this.chartDataState && key === 'Escape') {
      this.closeChartDataModal();
      return;
    }
    if (this.printPreviewOpen && key === 'Escape') {
      this.closePrintPreview();
      return;
    }

    // 3) Se estiver editando o Nome da Tabela inline na guia Design da Tabela
    if (this.editingTableName) {
      if (key === 'Escape') {
        this.editingTableName = null;
        this.renderRibbonBody();
      } else if (key === 'Enter') {
        this.commitTableNameEdit();
      } else if (key === 'Backspace') {
        this.editingTableName.replaceOnFirst = false;
        this.editingTableName.value = this.editingTableName.value.slice(0, -1);
        this.renderRibbonBody();
      } else if (key.length === 1 && !ctrl && !alt) {
        if (key === ' ') return; // Nomes de tabela no Excel não permitem espaços
        if (this.editingTableName.replaceOnFirst) {
          this.editingTableName.value = key;
          this.editingTableName.replaceOnFirst = false;
        } else {
          this.editingTableName.value += key;
        }
        this.renderRibbonBody();
      }
      return;
    }

    // 4) Se a busca de modelos no Backstage está ativa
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

    // 5) Atalhos com CTRL (padrão PT-BR)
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
      if (k === 'u' || k === 'h' || k === 'l') return this.openFindReplace();
      if (k === 'p') return this.openPrintPreview();
      if (key === 'Home') return this.jumpToCell('A1');
      if (key === 'End') return this.jumpToLastUsedCell();
      if (['ArrowUp', 'ArrowDown', 'ArrowLeft', 'ArrowRight'].includes(key)) {
        return this.jumpWithCtrlArrow(key);
      }
      return;
    }

    // 6) ALT + ENTER -> quebra de linha dentro da mesma célula
    if (alt && key === 'Enter') {
      if (!this.isEditing) this.startCellEditing(true);
      this.editBuffer += '\n';
      this.renderFormulaBar();
      return;
    }

    // 7) Teclas de controle na planilha
    if (key === 'F4') {
      if (this.isEditing && this.editBuffer.trim().startsWith('=')) {
        const next = toggleLastCellRefAbsolute(this.editBuffer);
        if (next !== this.editBuffer) {
          this.editBuffer = next;
          this.renderFormulaBar();
        }
      }
      return;
    }

    if (key === 'F2') {
      this.startCellEditing(true);
      return;
    }
    if (key === 'Escape') {
      this.closeContextMenu();
      this.closeRibbonPopover();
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
    if (sheet?.type === 'chart') return;
    this.isEditing = true;
    const existing = sheet?.datasetId === FIXA8_DATASET_ID
      ? getVirtualCellRaw(sheet, this.activeCell)
      : (sheet?.cells?.[this.activeCell] ?? '');
    this.editBuffer = preserveExisting ? String(existing ?? '') : '';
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
    if (sheet.datasetId === FIXA8_DATASET_ID) {
      if (!sheet.cellOverrides) sheet.cellOverrides = {};
      sheet.cellOverrides[this.activeCell] = this.editBuffer;
    } else {
      sheet.cells[this.activeCell] = this.editBuffer;
      if (this.editBuffer.includes('\n')) {
        sheet.styles[this.activeCell] = { ...(sheet.styles[this.activeCell] || {}), wrap: true };
      }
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
    const m = this.getMergeAtCell(this.activeCell);
    let nextC = ref.col + dc;
    let nextR = ref.row + dr;
    if (m) {
      if (dc > 0) nextC = m.maxC + dc;
      else if (dc < 0) nextC = m.minC + dc;
      if (dr > 0) nextR = m.maxR + dr;
      else if (dr < 0) nextR = m.minR + dr;
    }
    const nc = Math.max(0, Math.min(COLS_COUNT - 1, nextC));
    const nr = Math.max(1, Math.min(ROWS_COUNT, nextR));
    this.jumpToCell(`${colIndexToLetter(nc)}${nr}`);
  }

  jumpToCell(cellId) {
    const m = this.getMergeAtCell(cellId);
    const resolvedId = m ? `${colIndexToLetter(m.minC)}${m.minR}` : cellId;
    this.activeCell = resolvedId;
    this.selection = { type: 'cell', cells: [resolvedId], rangeStart: resolvedId, rangeEnd: resolvedId, rows: [], cols: [] };
    this.renderAll();
    const td = this.dom.tbody.querySelector(`[data-xl-cell="${resolvedId}"]`);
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
    this.editingTableName = null;
    this.closeRibbonPopover();
    this.closeFindReplace();
    this.closeSortModal();
    this.closeChartDataModal();
    this.closeMoveChartModal();
    this.closePrintPreview();
    this.audio?.playClick();
    this.workbook.activeSheetIndex = idx;
    const nextSheet = this.getActiveSheet();
    this.selectedChartId = nextSheet?.type === 'chart' && nextSheet.chart ? nextSheet.chart.id : null;
    this.activeCell = 'A1';
    this.selection = { type: 'cell', cells: ['A1'], rangeStart: 'A1', rangeEnd: 'A1', rows: [], cols: [] };
    if (this.dom.gridViewport) this.dom.gridViewport.scrollTop = 0;
    this.renderAll();
    this.notifyChallenges({ type: 'switch_sheet', sheetName: nextSheet.name });
  }

  addSheet() {
    if (!this.workbook) return;
    this.pushUndo();
    const num = this.workbook.sheets.length + 1;
    this.workbook.sheets.push({
      id: `sheet_${Date.now()}`,
      name: `Planilha${num}`,
      zoom: 100,
      orientation: 'portrait',
      defaultRowHeight: 20,
      rowHeights: {},
      colWidths: {},
      colWidthUnits: {},
      cells: {},
      styles: {},
      merges: [],
      tables: [],
      charts: [],
      sortSpec: [],
      autoFittedCols: []
    });
    this.workbook.activeSheetIndex = this.workbook.sheets.length - 1;
    this.selectedChartId = null;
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

  openWorkbookByName(nameKey, notify = true, source = 'excel') {
    const file = this.files[nameKey];
    if (!file) return;
    this.workbook = this.ensureWorkbookV5Fields(deepClone(file), nameKey);
    this.isDirty = false;
    this.undoStack = [];
    this.redoStack = [];
    this.activeCell = 'A1';
    this.selectedChartId = null;
    this.selection = { type: 'cell', cells: ['A1'], rangeStart: 'A1', rangeEnd: 'A1', rows: [], cols: [] };
    this.renderAll();
    if (notify) {
      this.showToast(`"${this.workbook.name}.xlsx" aberto.`);
      this.notifyChallenges({ type: 'open_workbook', fileName: this.workbook.name, source });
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
        this.workbook.folder = 'Documentos';
        this.workbook.isSystem = false;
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
    this.editingTableName = null;
    this.selectedChartId = null;
    this.closeRibbonPopover();
    this.closeFindReplace();
    this.closeSortModal();
    this.closeChartDataModal();
    this.closeMoveChartModal();
    this.closePrintPreview();
    this.renderAll();
    this.showToast(`"${closedName}.xlsx" fechado.`);
    this.notifyChallenges({ type: 'close_workbook', fileName: closedName });
  }

  /* ========================================================================
     V3: MESCLAGEM, ALINHAMENTO, ORIENTAÇÃO E PALETA DE CORES NOMEADAS
     ======================================================================== */
  buildMergeMaps(sheet) {
    const masters = new Map();
    const covered = new Set();
    for (const m of sheet?.merges || []) {
      const parts = String(m.range || '').split(':');
      if (parts.length !== 2) continue;
      const a = parseCellRef(parts[0]);
      const b = parseCellRef(parts[1]);
      if (!a || !b) continue;
      const minC = Math.min(a.col, b.col);
      const maxC = Math.max(a.col, b.col);
      const minR = Math.min(a.row, b.row);
      const maxR = Math.max(a.row, b.row);
      const masterId = `${colIndexToLetter(minC)}${minR}`;
      masters.set(masterId, { range: `${masterId}:${colIndexToLetter(maxC)}${maxR}`, minC, maxC, minR, maxR });
      for (let r = minR; r <= maxR; r++) {
        for (let c = minC; c <= maxC; c++) {
          const id = `${colIndexToLetter(c)}${r}`;
          if (id !== masterId) covered.add(id);
        }
      }
    }
    return { masters, covered };
  }

  getMergeAtCell(cellId) {
    const sheet = this.getActiveSheet();
    const ref = parseCellRef(cellId);
    if (!sheet || !ref) return null;
    for (const m of sheet.merges || []) {
      const parts = String(m.range || '').split(':');
      if (parts.length !== 2) continue;
      const a = parseCellRef(parts[0]);
      const b = parseCellRef(parts[1]);
      if (!a || !b) continue;
      const minC = Math.min(a.col, b.col);
      const maxC = Math.max(a.col, b.col);
      const minR = Math.min(a.row, b.row);
      const maxR = Math.max(a.row, b.row);
      if (ref.col >= minC && ref.col <= maxC && ref.row >= minR && ref.row <= maxR) {
        return { ...m, minC, maxC, minR, maxR };
      }
    }
    return null;
  }

  mergeSelection({ center = false } = {}) {
    if (!this.workbook) return;
    const sheet = this.getActiveSheet();

    // Se a célula ativa já é mesclada e não há um intervalo maior selecionado, desfaz mesclagem
    const existingAtActive = this.getMergeAtCell(this.activeCell);
    if (this.selection.type !== 'range' && existingAtActive) {
      this.pushUndo();
      sheet.merges = (sheet.merges || []).filter((m) => m.range !== existingAtActive.range);
      this.isDirty = true;
      this.renderAll();
      this.showToast(`Mesclagem ${existingAtActive.range} desfeita.`);
      return;
    }

    if (this.selection.type !== 'range' || !this.selection.rangeStart || !this.selection.rangeEnd) {
      this.audio?.playError();
      this.showToast('Selecione um intervalo (ex.: A1:G1 ou A2:A11) usando a alça verde ou SHIFT+Clique.');
      return;
    }

    const a = parseCellRef(this.selection.rangeStart);
    const b = parseCellRef(this.selection.rangeEnd);
    if (!a || !b) return;
    const minC = Math.min(a.col, b.col);
    const maxC = Math.max(a.col, b.col);
    const minR = Math.min(a.row, b.row);
    const maxR = Math.max(a.row, b.row);
    if (minC === maxC && minR === maxR) return;

    const masterId = `${colIndexToLetter(minC)}${minR}`;
    const normRange = `${masterId}:${colIndexToLetter(maxC)}${maxR}`;

    this.pushUndo();
    // Preserva primeiro valor não-vazio dentro do intervalo na célula mestre
    let keptVal = sheet.cells[masterId] ?? '';
    for (let r = minR; r <= maxR; r++) {
      for (let c = minC; c <= maxC; c++) {
        const id = `${colIndexToLetter(c)}${r}`;
        if (!keptVal && sheet.cells[id]) keptVal = sheet.cells[id];
        if (id !== masterId) delete sheet.cells[id];
      }
    }
    if (keptVal !== '') sheet.cells[masterId] = keptVal;

    // Remove merges sobrepostos e adiciona o novo
    sheet.merges = (sheet.merges || []).filter((m) => {
      const parts = String(m.range || '').split(':');
      if (parts.length !== 2) return false;
      const p1 = parseCellRef(parts[0]);
      const p2 = parseCellRef(parts[1]);
      if (!p1 || !p2) return false;
      const oMinC = Math.min(p1.col, p2.col);
      const oMaxC = Math.max(p1.col, p2.col);
      const oMinR = Math.min(p1.row, p2.row);
      const oMaxR = Math.max(p1.row, p2.row);
      return oMaxC < minC || oMinC > maxC || oMaxR < minR || oMinR > maxR;
    });
    sheet.merges.push({ range: normRange });

    if (center) {
      sheet.styles[masterId] = { ...(sheet.styles[masterId] || {}), hAlign: 'center' };
    }

    this.activeCell = masterId;
    this.selection = { type: 'cell', cells: [masterId], rangeStart: masterId, rangeEnd: masterId, rows: [], cols: [] };
    this.isDirty = true;
    this.renderAll();
    this.showToast(center ? `Mesclado e centralizado (${normRange})` : `Células mescladas (${normRange})`);
    this.notifyChallenges({ type: 'merge', range: normRange, center });
  }

  setVerticalAlign(align) {
    if (!this.workbook) return;
    this.pushUndo();
    const sheet = this.getActiveSheet();
    for (const id of this.getTargetCellIds()) {
      sheet.styles[id] = { ...(sheet.styles[id] || {}), vAlign: align };
    }
    this.isDirty = true;
    this.renderAll();
    this.showToast('Alinhamento vertical: Alinhar no Meio.');
    this.notifyChallenges({ type: 'format_align', vAlign: align });
  }

  setTextRotation(rot) {
    if (!this.workbook) return;
    this.pushUndo();
    const sheet = this.getActiveSheet();
    for (const id of this.getTargetCellIds()) {
      const next = { ...(sheet.styles[id] || {}) };
      if (rot) next.rotate = rot;
      else delete next.rotate;
      sheet.styles[id] = next;
    }
    this.isDirty = true;
    this.renderAll();
    this.showToast(
      rot === 'up'
        ? 'Orientação: Girar Texto Para Cima'
        : (rot === 'down' ? 'Orientação: Girar Texto Para Baixo' : 'Orientação padrão restaurada.')
    );
    this.notifyChallenges({ type: 'format_rotate', rotate: rot });
  }

  applyNamedFillColor(bg, bgName) {
    if (!this.workbook) return;
    this.pushUndo();
    const sheet = this.getActiveSheet();
    for (const id of this.getTargetCellIds()) {
      const next = { ...(sheet.styles[id] || {}) };
      if (bg) {
        next.bg = bg;
        next.bgName = bgName;
      } else {
        delete next.bg;
        delete next.bgName;
      }
      sheet.styles[id] = next;
    }
    this.isDirty = true;
    this.renderAll();
    this.showToast(`Preenchimento: ${bgName}`);
    this.notifyChallenges({ type: 'format_fill', bg, bgName });
  }

  /* ========================================================================
     V3: FORMATAR COMO TABELA, DESIGN DA TABELA, FILTROS & CONVERTER EM INTERVALO
     ======================================================================== */
  parseTableBounds(tbl) {
    const parts = String(tbl?.range || '').split(':');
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
  }

  getActiveTable() {
    const sheet = this.getActiveSheet();
    const ref = parseCellRef(this.activeCell);
    if (!sheet || !ref) return null;
    for (const tbl of sheet.tables || []) {
      const b = this.parseTableBounds(tbl);
      if (b && ref.col >= b.minC && ref.col <= b.maxC && ref.row >= b.minR && ref.row <= b.maxR) {
        return tbl;
      }
    }
    return null;
  }

  /** Detecta automaticamente o bloco contíguo de dados ao redor de uma célula (como o Excel real!) */
  detectContiguousRange(cellId, sheet) {
    const start = parseCellRef(cellId);
    if (!start || !sheet) return null;

    // Fast-path O(1) para abas virtualizadas como Fixa8 (A1:F5117)!
    if (sheet.datasetId === FIXA8_DATASET_ID) {
      if (start.col >= 0 && start.col <= 5 && start.row >= 1 && start.row <= FIXA8_TOTAL_ROWS) {
        return `A1:F${FIXA8_TOTAL_ROWS}`;
      }
      return null;
    }

    const hasVal = (c, r) => String(sheet.cells?.[`${colIndexToLetter(c)}${r}`] ?? '').trim() !== '';

    if (!hasVal(start.col, start.row)) return null;

    let minC = start.col;
    let maxC = start.col;
    let minR = start.row;
    let maxR = start.row;

    let expanded = true;
    while (expanded) {
      expanded = false;
      if (minC > 0) {
        for (let r = minR; r <= maxR; r++) {
          if (hasVal(minC - 1, r)) { minC--; expanded = true; break; }
        }
      }
      if (maxC < COLS_COUNT - 1) {
        for (let r = minR; r <= maxR; r++) {
          if (hasVal(maxC + 1, r)) { maxC++; expanded = true; break; }
        }
      }
      if (minR > 1) {
        for (let c = minC; c <= maxC; c++) {
          if (hasVal(c, minR - 1)) { minR--; expanded = true; break; }
        }
      }
      if (maxR < ROWS_COUNT) {
        for (let c = minC; c <= maxC; c++) {
          if (hasVal(c, maxR + 1)) { maxR++; expanded = true; break; }
        }
      }
    }

    return `${colIndexToLetter(minC)}${minR}:${colIndexToLetter(maxC)}${maxR}`;
  }

  formatAsTable(styleId) {
    if (!this.workbook) return;
    const sheet = this.getActiveSheet();
    const stDef = TABLE_STYLES[styleId] || TABLE_STYLES['light-5'];

    // Se já está dentro de uma tabela existente, apenas troca o estilo!
    const existing = this.getActiveTable();
    if (existing) {
      this.pushUndo();
      existing.style = stDef.id;
      this.isDirty = true;
      this.setActiveTab('table-design');
      this.renderAll();
      this.showToast(`Estilo alterado para ${stDef.name}`);
      this.notifyChallenges({ type: 'format_table', style: stDef.id, range: existing.range, tableName: existing.name });
      return;
    }

    let rangeStr = null;
    if (this.selection.type === 'range' && this.selection.rangeStart && this.selection.rangeEnd) {
      const a = parseCellRef(this.selection.rangeStart);
      const b = parseCellRef(this.selection.rangeEnd);
      if (a && b) {
        rangeStr = `${colIndexToLetter(Math.min(a.col, b.col))}${Math.min(a.row, b.row)}:${colIndexToLetter(Math.max(a.col, b.col))}${Math.max(a.row, b.row)}`;
      }
    } else {
      rangeStr = this.detectContiguousRange(this.activeCell, sheet);
    }

    if (!rangeStr) {
      this.audio?.playError();
      this.showToast('Selecione uma célula dentro dos dados (ou um intervalo) para formatar como tabela.');
      return;
    }

    this.pushUndo();
    const nextNum = (sheet.tables?.length || 0) + 1;
    const tbl = {
      id: `tbl_${Date.now()}_${nextNum}`,
      name: `Tabela${nextNum}`,
      range: rangeStr,
      style: stDef.id,
      filters: {},
      numFilters: {}
    };
    sheet.tables.push(tbl);
    this.isDirty = true;
    this.activeTab = 'table-design';
    this.renderAll();
    this.setActiveTab('table-design');
    this.showToast(`Tabela ${tbl.name} (${rangeStr}) criada — ${stDef.name}!`);
    this.notifyChallenges({ type: 'format_table', style: stDef.id, range: rangeStr, tableName: tbl.name });
  }

  changeActiveTableStyle(styleId) {
    const tbl = this.getActiveTable();
    if (!tbl || !TABLE_STYLES[styleId]) return;
    this.pushUndo();
    tbl.style = styleId;
    this.isDirty = true;
    this.renderAll();
    this.showToast(`Tabela "${tbl.name}": ${TABLE_STYLES[styleId].name}`);
    this.notifyChallenges({ type: 'format_table', style: styleId, range: tbl.range, tableName: tbl.name });
  }

  startEditingTableName(tbl) {
    if (!tbl) return;
    this.editingTableName = {
      tableId: tbl.id,
      value: tbl.name,
      replaceOnFirst: true
    };
    this.renderRibbonBody();
    this.inputOverlay?.showKeyboard();
  }

  commitTableNameEdit() {
    if (!this.editingTableName || !this.workbook) return;
    const sheet = this.getActiveSheet();
    const tbl = (sheet?.tables || []).find((t) => t.id === this.editingTableName.tableId);
    const clean = this.editingTableName.value.trim().replace(/\s+/g, '');
    this.editingTableName = null;
    if (tbl && clean && clean !== tbl.name) {
      this.pushUndo();
      tbl.name = clean;
      this.isDirty = true;
      this.renderAll();
      this.showToast(`Nome da tabela alterado para "${clean}"!`);
      this.notifyChallenges({ type: 'rename_table', tableName: clean, range: tbl.range });
    } else {
      this.renderRibbonBody();
    }
  }

  convertActiveTableToRange() {
    const tbl = this.getActiveTable();
    const sheet = this.getActiveSheet();
    if (!tbl || !sheet) return;

    this.pushUndo();
    const b = this.parseTableBounds(tbl);
    const stDef = TABLE_STYLES[tbl.style] || TABLE_STYLES['light-5'];
    if (b) {
      for (let c = b.minC; c <= b.maxC; c++) {
        const hid = `${colIndexToLetter(c)}${b.minR}`;
        sheet.styles[hid] = {
          ...(sheet.styles[hid] || {}),
          bold: true,
          border: true,
          bg: sheet.styles[hid]?.bg || stDef.stripeBg
        };
      }
    }
    sheet.tables = sheet.tables.filter((t) => t.id !== tbl.id);
    sheet.convertedFromTable = true;
    this.editingTableName = null;
    this.isDirty = true;
    this.setActiveTab('inicio');
    this.renderAll();
    this.showToast(`Tabela "${tbl.name}" convertida em intervalo clássico!`);
    this.notifyChallenges({ type: 'convert_to_range', tableName: tbl.name });
  }

  getHiddenRowsSet(sheet) {
    const hidden = new Set();
    if (sheet?.datasetId === FIXA8_DATASET_ID) return hidden; // Virtual view filtra diretamente!
    for (const tbl of sheet?.tables || []) {
      const filters = tbl.filters || {};
      const numFilters = tbl.numFilters || {};
      const activeCols = Object.keys(filters).filter((k) => Array.isArray(filters[k]));
      const activeNumCols = Object.keys(numFilters).filter((k) => numFilters[k] && typeof numFilters[k].value === 'number');
      if (activeCols.length === 0 && activeNumCols.length === 0) continue;
      const b = this.parseTableBounds(tbl);
      if (!b) continue;
      for (let r = b.minR + 1; r <= b.maxR; r++) {
        let hide = false;
        for (const colKey of activeCols) {
          const colIdx = parseInt(colKey, 10);
          const allowedNorm = new Set(filters[colKey].map((v) => normalizeName(v)));
          const id = `${colIndexToLetter(colIdx)}${r}`;
          const ev = evaluateCell(id, sheet);
          const cellVal = ev.ok ? String(ev.value ?? '') : String(sheet.cells?.[id] ?? '');
          if (!allowedNorm.has(normalizeName(cellVal))) {
            hide = true;
            break;
          }
        }
        if (!hide) {
          for (const colKey of activeNumCols) {
            const colIdx = parseInt(colKey, 10);
            const id = `${colIndexToLetter(colIdx)}${r}`;
            const ev = evaluateCell(id, sheet);
            const numVal = ev.ok
              ? (typeof ev.value === 'number' ? ev.value : parsePtBrNumber(ev.value))
              : NaN;
            if (!matchesNumericFilter(numVal, numFilters[colKey])) {
              hide = true;
              break;
            }
          }
        }
        if (hide) hidden.add(r);
      }
    }
    return hidden;
  }

  clearTableFilters(tableId) {
    const sheet = this.getActiveSheet();
    const tbl = (sheet?.tables || []).find((t) => t.id === tableId);
    if (!tbl) return;
    this.pushUndo();
    tbl.filters = {};
    tbl.numFilters = {};
    this.isDirty = true;
    this.renderAll();
    this.showToast('Filtros da tabela limpos.');
    this.notifyChallenges({ type: 'table_filter', tableName: tbl.name, cleared: true });
  }

  /* ========================================================================
     V3: LARGURA DA COLUNA & AUTOAJUSTE
     ======================================================================== */
  getTargetColumnsForWidth() {
    if (this.selection.type === 'all') {
      return { isAll: true, cols: [] };
    }
    if (this.selection.type === 'cols' && this.selection.cols.length > 0) {
      return { isAll: false, cols: [...this.selection.cols] };
    }
    if (this.selection.type === 'range' && this.selection.rangeStart && this.selection.rangeEnd) {
      const a = parseCellRef(this.selection.rangeStart);
      const b = parseCellRef(this.selection.rangeEnd);
      if (a && b) {
        const cols = [];
        for (let c = Math.min(a.col, b.col); c <= Math.max(a.col, b.col); c++) cols.push(c);
        return { isAll: false, cols };
      }
    }
    // Se estiver dentro de uma tabela sem selecionar coluna única, aplica a todas as colunas da tabela!
    const tbl = this.getActiveTable();
    if (tbl) {
      const b = this.parseTableBounds(tbl);
      if (b) {
        const cols = [];
        for (let c = b.minC; c <= b.maxC; c++) cols.push(c);
        return { isAll: false, cols };
      }
    }
    const ref = parseCellRef(this.activeCell);
    return { isAll: false, cols: [ref ? ref.col : 0] };
  }

  promptColumnWidth() {
    if (!this.workbook) return;
    const sheet = this.getActiveSheet();
    const { isAll, cols } = this.getTargetColumnsForWidth();
    const colLabels = isAll ? 'TODAS' : cols.map((c) => colIndexToLetter(c)).join(', ');
    const currentU = isAll
      ? (sheet.defaultColWidthUnits || 12)
      : (sheet.colWidthUnits?.[cols[0]] ?? Math.round((sheet.colWidths?.[cols[0]] || 88) / 7.5));

    this.openDialog({
      title: 'Largura da Coluna',
      label: isAll ? 'Nova largura para TODAS as colunas:' : `Largura da(s) coluna(s) ${colLabels}:`,
      initialValue: String(currentU),
      hint: 'Digite o valor exato (ex.: 22, 20 ou 10) no mini-teclado e clique em OK.',
      numericOnly: true,
      onConfirm: (val) => {
        const num = parseFloat(String(val).replace(',', '.'));
        if (Number.isNaN(num) || num < 3 || num > 60) {
          this.audio?.playError();
          this.showToast('Informe uma largura entre 3 e 60.');
          return;
        }
        this.pushUndo();
        const px = Math.max(38, Math.min(340, Math.round(num * 7.5)));
        if (isAll) {
          sheet.defaultColWidthUnits = num;
          for (let c = 0; c < COLS_COUNT; c++) {
            sheet.colWidths[c] = px;
            sheet.colWidthUnits[c] = num;
          }
        } else {
          for (const c of cols) {
            sheet.colWidths[c] = px;
            sheet.colWidthUnits[c] = num;
          }
        }
        this.isDirty = true;
        this.renderAll();
        this.showToast(`Largura da(s) coluna(s) ${colLabels} definida para ${num}.`);
        this.notifyChallenges({ type: 'col_width', cols, value: num, all: isAll });
      }
    });
  }

  autoFitSelectedColumns() {
    if (!this.workbook) return;
    const sheet = this.getActiveSheet();
    const { isAll, cols } = this.getTargetColumnsForWidth();
    const targetCols = isAll ? Array.from({ length: COLS_COUNT }, (_, i) => i) : cols;
    const { covered: mergeCovered } = this.buildMergeMaps(sheet);

    this.pushUndo();
    const autoSet = new Set(sheet.autoFittedCols || []);

    for (const c of targetCols) {
      let maxChars = 6;
      const colLetter = colIndexToLetter(c);
      for (let r = 1; r <= ROWS_COUNT; r++) {
        const id = `${colLetter}${r}`;
        if (mergeCovered.has(id)) continue;
        // Ignora células mescladas horizontalmente (como A1:G1) para não esticar coluna A!
        const m = this.getMergeAtCell(id);
        if (m && m.maxC > m.minC) continue;
        const ev = evaluateCell(id, sheet);
        if (!ev.ok || ev.value === '') continue;
        const style = sheet.styles?.[id] || {};
        let txt = String(ev.value);
        const parsedNum = typeof ev.value === 'number' ? ev.value : parsePtBrNumber(ev.value);
        if (!Number.isNaN(parsedNum) && !txt.includes('/')) {
          txt = style.currency ? formatPtBrNumber(parsedNum, { currency: true }) : formatPtBrNumber(parsedNum);
        }
        if (txt.length > maxChars) maxChars = txt.length;
      }
      const px = Math.max(54, Math.min(240, Math.round(maxChars * 7.6 + 22)));
      sheet.colWidths[c] = px;
      sheet.colWidthUnits[c] = Math.round(px / 7.5);
      autoSet.add(c);
    }

    sheet.autoFittedCols = [...autoSet];
    this.isDirty = true;
    this.renderAll();
    const labels = targetCols.map((c) => colIndexToLetter(c)).join(', ');
    this.showToast(`AutoAjuste aplicado nas colunas: ${labels}`);
    this.notifyChallenges({ type: 'autofit_cols', cols: targetCols });
  }

  /* ========================================================================
     V3: POPOVERS DA FAIXA DE OPÇÕES E FILTRO DE COLUNA DE TABELA
     ======================================================================== */
  showRibbonPopover(anchorEl, buildContent) {
    const pop = this.dom.ribbonPopover;
    if (!pop) return;
    pop.innerHTML = '';
    buildContent(pop);
    pop.classList.remove('hidden');

    const rect = anchorEl?.getBoundingClientRect?.() || { left: 100, bottom: 72 };
    const pw = pop.offsetWidth || 230;
    const ph = pop.offsetHeight || 200;
    const left = Math.max(8, Math.min(rect.left, window.innerWidth - pw - 8));
    const top = Math.max(36, Math.min(rect.bottom + 4, window.innerHeight - ph - 8));
    pop.style.left = `${Math.round(left)}px`;
    pop.style.top = `${Math.round(top)}px`;
  }

  closeRibbonPopover() {
    this.dom.ribbonPopover?.classList.add('hidden');
  }

  openFillColorPopover(anchorEl) {
    this.showRibbonPopover(anchorEl, (pop) => {
      pop.innerHTML = '<div class="rp-title">Cor de Preenchimento</div>';
      for (const item of NAMED_FILL_COLORS) {
        const btn = document.createElement('button');
        btn.type = 'button';
        btn.className = 'rp-item';
        btn.setAttribute('data-fill-name', item.name);
        btn.innerHTML = `
          <span class="rp-swatch" style="background:${item.bg || '#ffffff'}"></span>
          <span>${item.name}</span>
        `;
        btn.addEventListener('click', () => {
          this.audio?.playClick();
          this.closeRibbonPopover();
          this.applyNamedFillColor(item.bg, item.name);
        });
        pop.appendChild(btn);
      }
    });
  }

  openOrientationPopover(anchorEl) {
    const opts = [
      { id: '', label: 'Texto Padrão (0°)' },
      { id: 'up', label: 'Girar Texto Para Cima' },
      { id: 'down', label: 'Girar Texto Para Baixo' }
    ];
    this.showRibbonPopover(anchorEl, (pop) => {
      pop.innerHTML = '<div class="rp-title">Orientação do Texto</div>';
      for (const opt of opts) {
        const btn = document.createElement('button');
        btn.type = 'button';
        btn.className = 'rp-item';
        btn.setAttribute('data-rotate-opt', opt.id || 'none');
        btn.textContent = opt.label;
        btn.addEventListener('click', () => {
          this.audio?.playClick();
          this.closeRibbonPopover();
          this.setTextRotation(opt.id);
        });
        pop.appendChild(btn);
      }
    });
  }

  openTableStylePopover(anchorEl) {
    this.showRibbonPopover(anchorEl, (pop) => {
      pop.innerHTML = '<div class="rp-title">Formatar como Tabela</div>';
      for (const st of Object.values(TABLE_STYLES)) {
        const btn = document.createElement('button');
        btn.type = 'button';
        btn.className = 'rp-item';
        btn.setAttribute('data-table-style', st.id);
        btn.innerHTML = `
          <span class="rp-tbl-preview">
            <span style="background:${st.headerBg};border-bottom:2px solid ${st.headerBorder}"></span>
            <span style="background:${st.stripeBg}"></span>
            <span style="background:${st.baseBg}"></span>
          </span>
          <span>${st.name}</span>
        `;
        btn.addEventListener('click', () => {
          this.audio?.playClick();
          this.closeRibbonPopover();
          this.formatAsTable(st.id);
        });
        pop.appendChild(btn);
      }
    });
  }

  openFormatMenuPopover(anchorEl) {
    const items = [
      { id: 'row-height', label: '↕ Altura da Linha...', fn: () => this.promptRowHeight(false) },
      { id: 'row-height-all', label: '↕ Altura de TODAS as Linhas...', fn: () => this.promptRowHeight(true) },
      { id: 'col-width', label: '↔ Largura da Coluna...', fn: () => this.promptColumnWidth() },
      { id: 'col-autofit', label: '⇔ AutoAjuste da Largura da Coluna', fn: () => this.autoFitSelectedColumns() }
    ];
    this.showRibbonPopover(anchorEl, (pop) => {
      pop.innerHTML = '<div class="rp-title">Formatar · Tamanho da Célula</div>';
      for (const it of items) {
        const btn = document.createElement('button');
        btn.type = 'button';
        btn.className = 'rp-item';
        btn.setAttribute('data-format-opt', it.id);
        btn.textContent = it.label;
        btn.addEventListener('click', () => {
          this.audio?.playClick();
          this.closeRibbonPopover();
          it.fn();
        });
        pop.appendChild(btn);
      }
    });
  }

  openTableFilterPopover(tbl, colIdx, anchorEl) {
    const sheet = this.getActiveSheet();
    const b = this.parseTableBounds(tbl);
    if (!sheet || !b) return;

    const isVirtual = sheet.datasetId === FIXA8_DATASET_ID;
    const headerLabel = isVirtual
      ? getVirtualCellRaw(sheet, `${colIndexToLetter(colIdx)}1`)
      : (sheet.cells?.[`${colIndexToLetter(colIdx)}${b.minR}`] || colIndexToLetter(colIdx));

    let uniqueVals = [];
    let isNumericCol = false;

    if (isVirtual) {
      uniqueVals = getVirtualColumnUniqueValues(sheet, colIdx, 50);
      isNumericCol = colIdx === 2;
    } else {
      const seen = new Set();
      let numSample = 0;
      for (let r = b.minR + 1; r <= b.maxR; r++) {
        const id = `${colIndexToLetter(colIdx)}${r}`;
        const ev = evaluateCell(id, sheet);
        const val = ev.ok ? String(ev.value ?? '') : String(sheet.cells?.[id] ?? '');
        const key = normalizeName(val);
        if (!seen.has(key)) {
          seen.add(key);
          uniqueVals.push(val);
        }
        const n = parsePtBrNumber(val);
        if (!Number.isNaN(n)) numSample++;
      }
      const totalRows = Math.max(1, b.maxR - b.minR);
      isNumericCol = numSample / totalRows >= 0.6;
    }

    const currentAllowed = Array.isArray(tbl.filters?.[colIdx])
      ? new Set(tbl.filters[colIdx].map((v) => normalizeName(v)))
      : null;

    const selectedVals = new Set(
      uniqueVals.filter((v) => (!currentAllowed ? true : currentAllowed.has(normalizeName(v))))
    );

    const activeNumFilter = tbl.numFilters?.[colIdx] || null;

    this.showRibbonPopover(anchorEl, (pop) => {
      const title = document.createElement('div');
      title.className = 'rp-title';
      title.textContent = `Filtrar: ${headerLabel}`;
      pop.appendChild(title);

      // Seção Filtros de Número para colunas numéricas (ex.: Valor > 8.500.200,93)
      if (isNumericCol) {
        const nfBtn = document.createElement('button');
        nfBtn.type = 'button';
        nfBtn.className = `rp-num-filter-btn ${activeNumFilter ? 'active' : ''}`;
        nfBtn.setAttribute('data-open-num-filters', 'true');
        nfBtn.innerHTML = `<span>Filtros de Número${activeNumFilter ? ` (${activeNumFilter.op === 'gt' ? '>' : activeNumFilter.op === 'lt' ? '<' : '='} ${activeNumFilter.raw})` : ''}</span><span>▸</span>`;
        pop.appendChild(nfBtn);

        const nfPanel = document.createElement('div');
        nfPanel.className = 'rp-num-panel hidden';
        const ops = [
          { op: 'gt', label: 'É Maior do que...' },
          { op: 'gte', label: 'É Maior ou Igual a...' },
          { op: 'lt', label: 'É Menor do que...' },
          { op: 'eq', label: 'É Igual a...' }
        ];
        for (const item of ops) {
          const ob = document.createElement('button');
          ob.type = 'button';
          ob.className = 'rp-item';
          ob.setAttribute('data-num-filter-op', item.op);
          ob.textContent = item.label;
          ob.addEventListener('click', () => {
            this.audio?.playClick();
            this.closeRibbonPopover();
            this.promptNumericFilter(tbl, colIdx, headerLabel, item.op, item.label);
          });
          nfPanel.appendChild(ob);
        }
        if (activeNumFilter) {
          const clrNf = document.createElement('button');
          clrNf.type = 'button';
          clrNf.className = 'rp-item';
          clrNf.textContent = '✕ Limpar Filtro Numérico';
          clrNf.addEventListener('click', () => {
            this.audio?.playClick();
            this.pushUndo();
            delete tbl.numFilters[colIdx];
            this.closeRibbonPopover();
            this.isDirty = true;
            this.renderAll();
            this.notifyChallenges({ type: 'table_filter', tableName: tbl.name, col: colIdx, numFilter: null });
          });
          nfPanel.appendChild(clrNf);
        }
        pop.appendChild(nfPanel);

        nfBtn.addEventListener('click', (e) => {
          e.stopPropagation();
          this.audio?.playClick();
          nfPanel.classList.toggle('hidden');
        });
      }

      const list = document.createElement('div');
      list.className = 'rp-filter-list';

      const checkboxes = [];
      const allRow = document.createElement('label');
      allRow.className = 'rp-filter-row';
      const allCb = document.createElement('input');
      allCb.type = 'checkbox';
      allCb.checked = selectedVals.size === uniqueVals.length;
      allCb.setAttribute('data-filter-select-all', 'true');
      allRow.appendChild(allCb);
      const allSpan = document.createElement('span');
      allSpan.innerHTML = '<strong>(Selecionar Tudo)</strong>';
      allRow.appendChild(allSpan);
      list.appendChild(allRow);

      allCb.addEventListener('change', () => {
        selectedVals.clear();
        if (allCb.checked) uniqueVals.forEach((v) => selectedVals.add(v));
        checkboxes.forEach((cb) => { cb.checked = allCb.checked; });
      });

      for (const val of uniqueVals) {
        const row = document.createElement('label');
        row.className = 'rp-filter-row';
        const cb = document.createElement('input');
        cb.type = 'checkbox';
        cb.checked = selectedVals.has(val);
        cb.setAttribute('data-filter-val', val);
        cb.addEventListener('change', () => {
          if (cb.checked) selectedVals.add(val);
          else selectedVals.delete(val);
          allCb.checked = selectedVals.size === uniqueVals.length;
        });
        checkboxes.push(cb);
        row.appendChild(cb);
        const sp = document.createElement('span');
        sp.textContent = val || '(Vazias)';
        row.appendChild(sp);
        list.appendChild(row);
      }
      pop.appendChild(list);

      const actions = document.createElement('div');
      actions.className = 'rp-filter-actions';

      const btnClear = document.createElement('button');
      btnClear.type = 'button';
      btnClear.className = 'excel-secondary-btn';
      btnClear.textContent = 'Limpar';
      btnClear.addEventListener('click', () => {
        this.audio?.playClick();
        this.pushUndo();
        if (tbl.filters) delete tbl.filters[colIdx];
        if (tbl.numFilters) delete tbl.numFilters[colIdx];
        this.closeRibbonPopover();
        this.isDirty = true;
        if (this.dom.gridViewport) this.dom.gridViewport.scrollTop = 0;
        this.renderAll();
        this.notifyChallenges({ type: 'table_filter', tableName: tbl.name, col: colIdx, values: null });
      });

      const btnOk = document.createElement('button');
      btnOk.type = 'button';
      btnOk.className = 'excel-primary-btn';
      btnOk.setAttribute('data-filter-apply', 'true');
      btnOk.textContent = 'OK';
      btnOk.addEventListener('click', () => {
        this.audio?.playClick();
        this.pushUndo();
        if (!tbl.filters) tbl.filters = {};
        if (selectedVals.size === uniqueVals.length || selectedVals.size === 0) {
          delete tbl.filters[colIdx];
        } else {
          tbl.filters[colIdx] = [...selectedVals];
        }
        this.closeRibbonPopover();
        this.isDirty = true;
        if (this.dom.gridViewport) this.dom.gridViewport.scrollTop = 0;
        this.renderAll();
        const chosen = tbl.filters[colIdx] ? tbl.filters[colIdx].join(', ') : 'Todos';
        this.showToast(`Filtro "${headerLabel}": ${chosen}`);
        this.notifyChallenges({ type: 'table_filter', tableName: tbl.name, col: colIdx, values: tbl.filters[colIdx] || null });
      });

      actions.appendChild(btnClear);
      actions.appendChild(btnOk);
      pop.appendChild(actions);
    });
  }

  promptNumericFilter(tbl, colIdx, headerLabel, op, opLabel) {
    const existing = tbl.numFilters?.[colIdx];
    this.openDialog({
      title: `Filtro de Número — ${opLabel}`,
      label: `Mostrar linhas onde "${headerLabel}" ${opLabel.toLowerCase()}`,
      initialValue: existing?.op === op ? existing.raw : '',
      hint: 'Digite no mini-teclado em formato PT-BR (ex.: 8.500.200,93) e pressione ENTER.',
      numericOnly: true,
      onConfirm: (val) => {
        const parsed = parsePtBrNumber(val);
        if (Number.isNaN(parsed)) {
          this.audio?.playError();
          this.showToast('Informe um número válido (ex.: 8.500.200,93).');
          return;
        }
        this.pushUndo();
        if (!tbl.numFilters) tbl.numFilters = {};
        tbl.numFilters[colIdx] = { op, value: parsed, raw: val.trim() };
        this.isDirty = true;
        if (this.dom.gridViewport) this.dom.gridViewport.scrollTop = 0;
        this.renderAll();
        this.showToast(`Filtro numérico aplicado: ${headerLabel} ${op === 'gt' ? '>' : op === 'lt' ? '<' : '='} ${val.trim()}`);
        this.notifyChallenges({ type: 'table_filter', tableName: tbl.name, col: colIdx, numFilter: tbl.numFilters[colIdx] });
      }
    });
  }

  /* ========================================================================
     V4: CLASSIFICAÇÃO EM MÚLTIPLOS NÍVEIS (MULTI-LEVEL SORT)
     ======================================================================== */
  openSortModal() {
    if (!this.workbook) return;
    const sheet = this.getActiveSheet();
    if (!sheet || sheet.type === 'chart') return;
    this.closeRibbonPopover();
    this.closeContextMenu();

    const cols = detectSheetColumns(sheet);
    if (!cols.length) {
      this.audio?.playError();
      this.showToast('Nenhum cabeçalho de coluna encontrado para classificar.');
      return;
    }

    const existing = Array.isArray(sheet.sortSpec) && sheet.sortSpec.length > 0
      ? sheet.sortSpec.map((l) => ({ col: Number(l.col), dir: l.dir === 'desc' ? 'desc' : 'asc' }))
      : [{ col: cols[0].colIdx, dir: 'asc' }];

    this.sortModalState = { columns: cols, levels: existing };
    this.dom.sortModal?.classList.remove('hidden');
    this.renderSortLevels();
  }

  closeSortModal() {
    this.sortModalState = null;
    this.dom.sortModal?.classList.add('hidden');
  }

  addSortLevel() {
    if (!this.sortModalState) return;
    const used = new Set(this.sortModalState.levels.map((l) => l.col));
    const nextCol =
      this.sortModalState.columns.find((c) => !used.has(c.colIdx) && c.isNumeric) ||
      this.sortModalState.columns.find((c) => !used.has(c.colIdx)) ||
      this.sortModalState.columns[0];
    this.sortModalState.levels.push({
      col: nextCol.colIdx,
      dir: nextCol.isNumeric ? 'desc' : 'asc'
    });
    this.renderSortLevels();
  }

  renderSortLevels() {
    const list = this.dom.sortLevelsList;
    if (!list || !this.sortModalState) return;
    list.innerHTML = '';

    const { columns, levels } = this.sortModalState;
    levels.forEach((lvl, idx) => {
      const row = document.createElement('div');
      row.className = 'sort-level-row';
      row.setAttribute('data-sort-level', String(idx));

      const lbl = document.createElement('span');
      lbl.className = 'sort-level-lbl';
      lbl.textContent = idx === 0 ? 'Classificar:' : 'E depois por:';

      const colSel = document.createElement('select');
      colSel.className = 'v4-select';
      colSel.setAttribute('data-sort-col', String(idx));
      for (const c of columns) {
        const opt = document.createElement('option');
        opt.value = String(c.colIdx);
        opt.textContent = c.label;
        if (c.colIdx === lvl.col) opt.selected = true;
        colSel.appendChild(opt);
      }

      const chosenCol = columns.find((c) => c.colIdx === lvl.col) || columns[0];
      const dirSel = document.createElement('select');
      dirSel.className = 'v4-select';
      dirSel.setAttribute('data-sort-dir', String(idx));
      const dirOpts = chosenCol.isNumeric
        ? [
            { val: 'asc', text: 'Menor para o Maior' },
            { val: 'desc', text: 'Maior para o Menor' }
          ]
        : [
            { val: 'asc', text: 'A a Z (Crescente)' },
            { val: 'desc', text: 'Z a A (Decrescente)' }
          ];
      for (const d of dirOpts) {
        const opt = document.createElement('option');
        opt.value = d.val;
        opt.textContent = d.text;
        if (d.val === lvl.dir) opt.selected = true;
        dirSel.appendChild(opt);
      }

      colSel.addEventListener('change', () => {
        lvl.col = parseInt(colSel.value, 10);
        this.renderSortLevels();
      });
      dirSel.addEventListener('change', () => {
        lvl.dir = dirSel.value;
      });

      const delBtn = document.createElement('button');
      delBtn.type = 'button';
      delBtn.className = 'sort-del-btn';
      delBtn.textContent = '×';
      delBtn.title = 'Remover nível';
      delBtn.disabled = levels.length <= 1;
      delBtn.style.opacity = levels.length <= 1 ? '0.35' : '1';
      delBtn.addEventListener('click', () => {
        if (levels.length <= 1) return;
        this.audio?.playClick();
        levels.splice(idx, 1);
        this.renderSortLevels();
      });

      row.appendChild(lbl);
      row.appendChild(colSel);
      row.appendChild(dirSel);
      row.appendChild(delBtn);
      list.appendChild(row);
    });
  }

  confirmSortModal() {
    if (!this.sortModalState) return;
    const levels = this.sortModalState.levels.map((l) => ({ col: Number(l.col), dir: l.dir }));
    const columns = this.sortModalState.columns;
    this.closeSortModal();
    this.applyMultiLevelSort(levels, columns);
  }

  applyMultiLevelSort(levels, columns = null) {
    const sheet = this.getActiveSheet();
    if (!sheet || !levels.length) return;

    this.pushUndo();
    sheet.sortSpec = deepClone(levels);

    // Se NÃO for virtualizada (Fixa8 reordena via computeVirtualSheetView em < 25ms!), reordena fisicamente as linhas!
    if (sheet.datasetId !== FIXA8_DATASET_ID) {
      const tbl = this.getActiveTable() || (sheet.tables || [])[0] || null;
      const b = tbl ? this.parseTableBounds(tbl) : null;
      const minC = b ? b.minC : 0;
      const maxC = b ? b.maxC : 10;
      const startRow = b ? b.minR + 1 : 2;
      let endRow = b ? b.maxR : 2;
      if (!b) {
        for (let r = 2; r <= ROWS_COUNT; r++) {
          let hasData = false;
          for (let c = minC; c <= maxC; c++) {
            if (String(sheet.cells?.[`${colIndexToLetter(c)}${r}`] ?? '').trim() !== '') {
              hasData = true;
              break;
            }
          }
          if (hasData) endRow = r;
        }
      }

      const rowObjs = [];
      for (let r = startRow; r <= endRow; r++) {
        const vals = {};
        const evalVals = {};
        const styles = {};
        for (let c = minC; c <= maxC; c++) {
          const id = `${colIndexToLetter(c)}${r}`;
          if (sheet.cells[id] !== undefined) {
            vals[c] = sheet.cells[id];
            const ev = evaluateCell(id, sheet, new Set(), this.workbook);
            evalVals[c] = ev.ok ? ev.value : ev.error;
          }
          if (sheet.styles[id] !== undefined) styles[c] = sheet.styles[id];
        }
        rowObjs.push({ origR: r, vals, evalVals, styles });
      }

      const colMeta = columns || detectSheetColumns(sheet, this.workbook);
      const isNumMap = new Map(colMeta.map((c) => [c.colIdx, c.isNumeric]));

      rowObjs.sort((a, bRow) => {
        for (const lvl of levels) {
          const dir = lvl.dir === 'desc' ? -1 : 1;
          const va = a.evalVals[lvl.col] ?? a.vals[lvl.col] ?? '';
          const vb = bRow.evalVals[lvl.col] ?? bRow.vals[lvl.col] ?? '';
          let cmp = 0;
          if (isNumMap.get(lvl.col)) {
            const na = typeof va === 'number' ? va : parsePtBrNumber(va);
            const nb = typeof vb === 'number' ? vb : parsePtBrNumber(vb);
            cmp = (Number.isNaN(na) ? -Infinity : na) - (Number.isNaN(nb) ? -Infinity : nb);
          } else {
            cmp = String(va).localeCompare(String(vb), 'pt-BR', { sensitivity: 'base' });
          }
          if (cmp !== 0) return cmp * dir;
        }
        return a.origR - bRow.origR;
      });

      rowObjs.forEach((rowObj, idx) => {
        const destR = startRow + idx;
        const dRow = destR - rowObj.origR;
        for (let c = minC; c <= maxC; c++) {
          const id = `${colIndexToLetter(c)}${destR}`;
          if (rowObj.vals[c] !== undefined) {
            const rawVal = String(rowObj.vals[c]);
            sheet.cells[id] = rawVal.trim().startsWith('=') && dRow !== 0
              ? shiftFormula(rawVal, 0, dRow)
              : rowObj.vals[c];
          } else {
            delete sheet.cells[id];
          }
          if (rowObj.styles[c] !== undefined) sheet.styles[id] = rowObj.styles[c];
          else delete sheet.styles[id];
        }
      });
    }

    this.isDirty = true;
    if (this.dom.gridViewport) this.dom.gridViewport.scrollTop = 0;
    this.renderAll();
    this.showToast(`Classificação aplicada (${levels.length} nível(is))!`);
    this.notifyChallenges({ type: 'sort', levels });
  }

  /* ========================================================================
     V4/V5: GRÁFICOS INTERATIVOS OFFLINE (SVG — COLUNAS, LINHAS E PIZZA)
     ======================================================================== */
  getSelectedChart() {
    const sheet = this.getActiveSheet();
    if (!sheet) return null;
    if (sheet.type === 'chart' && sheet.chart) return sheet.chart;
    if (!this.selectedChartId) return null;
    return (sheet.charts || []).find((c) => c.id === this.selectedChartId) || null;
  }

  findChartSourceSheet(chart) {
    if (!this.workbook || !chart) return this.getActiveSheet();
    return (
      this.workbook.sheets.find((s) => s.id === chart.sourceSheetId) ||
      this.workbook.sheets.find((s) => normalizeName(s.name) === normalizeName(chart.sourceSheetName || '')) ||
      this.getActiveSheet()
    );
  }

  insertClusteredColumnChart() {
    this.insertChart('column-clustered');
  }

  insertChart(type = 'column-clustered') {
    if (!this.workbook) return;
    const sheet = this.getActiveSheet();
    if (!sheet || sheet.type === 'chart') return;

    const defaults = pickDefaultChartColumns(sheet, type, this.workbook);
    const typeLabels = {
      'column-clustered': 'Colunas Agrupadas',
      line: 'Linhas',
      pie: 'Pizza'
    };
    const titlePrefix = type === 'line' ? 'Evolução: ' : '';
    this.pushUndo();
    const chart = {
      id: `chart_${Date.now()}`,
      type,
      title: `${titlePrefix}${defaults.valueLabel} por ${defaults.categoryLabel}`,
      sourceSheetId: sheet.id,
      sourceSheetName: sheet.name,
      categoryCol: defaults.categoryCol,
      categoryLabel: defaults.categoryLabel,
      valueCol: defaults.valueCol,
      valueLabel: defaults.valueLabel,
      headerRow: defaults.headerRow
    };
    if (!sheet.charts) sheet.charts = [];
    sheet.charts.push(chart);
    this.selectedChartId = chart.id;
    this.activeTab = 'chart-design';
    this.isDirty = true;
    this.renderAll();
    this.showToast(`Gráfico de ${typeLabels[type] || 'Colunas'} (${chart.valueLabel} × ${chart.categoryLabel}) inserido!`);
    this.notifyChallenges({ type: 'insert_chart', chart });
  }

  renderCharts() {
    const sheet = this.getActiveSheet();
    const layer = this.dom.chartLayer;
    const sheetView = this.dom.chartSheetView;
    if (!layer || !sheetView) return;

    layer.innerHTML = '';
    sheetView.innerHTML = '';

    if (!this.workbook || !sheet) return;

    if (sheet.type === 'chart' && sheet.chart) {
      const src = this.findChartSourceSheet(sheet.chart);
      const frame = document.createElement('div');
      frame.className = 'chart-sheet-frame';
      frame.innerHTML = renderChartSVG(sheet.chart, src, { width: 640, height: 270, workbook: this.workbook });
      frame.addEventListener('click', () => {
        this.selectedChartId = sheet.chart.id;
        this.setActiveTab('chart-design');
      });
      sheetView.appendChild(frame);
      return;
    }

    for (const chart of sheet.charts || []) {
      const card = document.createElement('div');
      card.className = `xl-chart-card ${chart.id === this.selectedChartId ? 'selected' : ''}`;
      card.setAttribute('data-xl-chart', chart.id);
      const src = this.findChartSourceSheet(chart);
      card.innerHTML = renderChartSVG(chart, src, { width: 420, height: 220, workbook: this.workbook });
      card.addEventListener('click', (e) => {
        e.stopPropagation();
        this.audio?.playClick();
        this.selectedChartId = chart.id;
        this.activeTab = 'chart-design';
        this.renderAll();
      });
      layer.appendChild(card);
    }
  }

  openChartDataModal() {
    const ch = this.getSelectedChart();
    if (!ch) return;
    const src = this.findChartSourceSheet(ch);
    const cols = detectSheetColumns(src);
    if (!cols.length) return;

    this.chartDataState = { chart: ch, columns: cols };
    const catSel = this.dom.cdCatSelect;
    const valSel = this.dom.cdValSelect;
    if (catSel && valSel) {
      catSel.innerHTML = '';
      valSel.innerHTML = '';
      for (const c of cols) {
        const o1 = document.createElement('option');
        o1.value = String(c.colIdx);
        o1.textContent = `${c.label} (Coluna ${c.letter})`;
        if (c.colIdx === ch.categoryCol) o1.selected = true;
        catSel.appendChild(o1);

        const o2 = document.createElement('option');
        o2.value = String(c.colIdx);
        o2.textContent = `${c.label} (Coluna ${c.letter})`;
        if (c.colIdx === ch.valueCol) o2.selected = true;
        valSel.appendChild(o2);
      }
    }
    this.dom.chartDataModal?.classList.remove('hidden');
  }

  closeChartDataModal() {
    this.chartDataState = null;
    this.dom.chartDataModal?.classList.add('hidden');
  }

  confirmChartDataModal() {
    if (!this.chartDataState) return;
    const { chart, columns } = this.chartDataState;
    const catIdx = parseInt(this.dom.cdCatSelect?.value || '0', 10);
    const valIdx = parseInt(this.dom.cdValSelect?.value || '1', 10);
    const catCol = columns.find((c) => c.colIdx === catIdx) || columns[0];
    const valCol = columns.find((c) => c.colIdx === valIdx) || columns[columns.length - 1];

    this.pushUndo();
    chart.categoryCol = catCol.colIdx;
    chart.categoryLabel = catCol.label;
    chart.valueCol = valCol.colIdx;
    chart.valueLabel = valCol.label;
    chart.title = `${valCol.label} por ${catCol.label}`;
    this.closeChartDataModal();
    this.isDirty = true;
    this.renderAll();
    this.showToast(`Dados do gráfico: ${valCol.label} × ${catCol.label}`);
    this.notifyChallenges({ type: 'chart_data', chart });
  }

  openMoveChartModal() {
    const ch = this.getSelectedChart();
    if (!ch || !this.workbook) return;

    const existingChartCount = this.workbook.sheets.filter((s) => s.type === 'chart').length;
    const defaultName = `Gráfico${existingChartCount + 1}`;
    const normalSheets = this.workbook.sheets.filter((s) => s.type !== 'chart');

    this.moveChartState = {
      chart: ch,
      dest: 'new',
      newName: defaultName,
      replaceOnFirst: true,
      targetSheetId: normalSheets[0]?.id || ''
    };

    if (this.dom.mcObjSelect) {
      this.dom.mcObjSelect.innerHTML = '';
      for (const s of normalSheets) {
        const opt = document.createElement('option');
        opt.value = s.id;
        opt.textContent = s.name;
        this.dom.mcObjSelect.appendChild(opt);
      }
    }
    this.dom.moveChartModal?.classList.remove('hidden');
    this.renderMoveChartModal();
  }

  renderMoveChartModal() {
    if (!this.moveChartState) return;
    const isNew = this.moveChartState.dest === 'new';
    if (this.dom.mcRadioNew) this.dom.mcRadioNew.checked = isNew;
    if (this.dom.mcRadioObj) this.dom.mcRadioObj.checked = !isNew;
    if (this.dom.mcNewNameValue) this.dom.mcNewNameValue.textContent = this.moveChartState.newName;
    this.dom.mcNewNameField?.classList.toggle('active', isNew);
    this.dom.mcNewNameCursor?.classList.toggle('hidden', !isNew);
  }

  closeMoveChartModal() {
    this.moveChartState = null;
    this.dom.moveChartModal?.classList.add('hidden');
  }

  confirmMoveChartModal() {
    if (!this.moveChartState || !this.workbook) return;
    const { chart, dest, newName } = this.moveChartState;
    const currentSheet = this.getActiveSheet();
    this.pushUndo();

    if (dest === 'new') {
      const sheetName = (newName || '').trim() || `Gráfico${this.workbook.sheets.length + 1}`;
      // Remove da planilha de origem
      if (currentSheet && currentSheet.type !== 'chart') {
        currentSheet.charts = (currentSheet.charts || []).filter((c) => c.id !== chart.id);
      } else if (currentSheet?.type === 'chart') {
        currentSheet.name = sheetName;
        this.closeMoveChartModal();
        this.isDirty = true;
        this.renderAll();
        this.notifyChallenges({ type: 'move_chart_new_sheet', sheetName });
        return;
      }

      const newChartSheet = {
        id: `chartsheet_${Date.now()}`,
        name: sheetName,
        type: 'chart',
        zoom: 100,
        orientation: currentSheet?.orientation || 'landscape',
        chart: deepClone(chart),
        cells: {},
        styles: {},
        merges: [],
        tables: [],
        charts: []
      };
      this.workbook.sheets.push(newChartSheet);
      this.workbook.activeSheetIndex = this.workbook.sheets.length - 1;
      this.selectedChartId = newChartSheet.chart.id;
      this.activeTab = 'chart-design';
      this.closeMoveChartModal();
      this.isDirty = true;
      this.renderAll();
      this.showToast(`Gráfico movido para nova planilha "${sheetName}"!`);
      this.notifyChallenges({ type: 'move_chart_new_sheet', sheetName });
    } else {
      const targetId = this.dom.mcObjSelect?.value;
      const targetSheet = this.workbook.sheets.find((s) => s.id === targetId && s.type !== 'chart');
      if (targetSheet) {
        if (currentSheet?.type === 'chart') {
          this.workbook.sheets = this.workbook.sheets.filter((s) => s.id !== currentSheet.id);
        } else if (currentSheet) {
          currentSheet.charts = (currentSheet.charts || []).filter((c) => c.id !== chart.id);
        }
        if (!targetSheet.charts) targetSheet.charts = [];
        targetSheet.charts.push(deepClone(chart));
        this.workbook.activeSheetIndex = this.workbook.sheets.indexOf(targetSheet);
        this.selectedChartId = chart.id;
      }
      this.closeMoveChartModal();
      this.isDirty = true;
      this.renderAll();
    }
  }

  deleteSelectedChart() {
    const ch = this.getSelectedChart();
    const sheet = this.getActiveSheet();
    if (!ch || !sheet) return;
    this.pushUndo();
    if (sheet.type === 'chart') {
      this.workbook.sheets.splice(this.workbook.activeSheetIndex, 1);
      this.workbook.activeSheetIndex = Math.max(0, this.workbook.activeSheetIndex - 1);
    } else {
      sheet.charts = (sheet.charts || []).filter((c) => c.id !== ch.id);
    }
    this.selectedChartId = null;
    this.isDirty = true;
    this.renderAll();
    this.showToast('Gráfico excluído.');
  }

  /* ========================================================================
     V4: LAYOUT DA PÁGINA (ORIENTAÇÃO) & VISUALIZAR IMPRESSÃO
     ======================================================================== */
  openPageOrientationPopover(anchorEl) {
    const sheet = this.getActiveSheet();
    const curr = sheet?.orientation || 'portrait';
    const opts = [
      { id: 'portrait', label: `📄 Retrato (Vertical)${curr === 'portrait' ? ' ✓' : ''}` },
      { id: 'landscape', label: `🖼️ Paisagem (Horizontal)${curr === 'landscape' ? ' ✓' : ''}` }
    ];
    this.showRibbonPopover(anchorEl, (pop) => {
      pop.innerHTML = '<div class="rp-title">Orientação da Página</div>';
      for (const opt of opts) {
        const btn = document.createElement('button');
        btn.type = 'button';
        btn.className = 'rp-item';
        btn.setAttribute('data-orient-opt', opt.id);
        btn.textContent = opt.label;
        btn.addEventListener('click', () => {
          this.audio?.playClick();
          this.closeRibbonPopover();
          this.setPageOrientation(opt.id);
        });
        pop.appendChild(btn);
      }
    });
  }

  setPageOrientation(orientation) {
    const sheet = this.getActiveSheet();
    if (!sheet) return;
    const norm = orientation === 'landscape' ? 'landscape' : 'portrait';
    sheet.orientation = norm;
    this.isDirty = true;
    this.renderRibbonBody();
    this.renderStatusBar();
    this.showToast(`Orientação da página: ${norm === 'landscape' ? 'Paisagem' : 'Retrato'}`);
    this.notifyChallenges({ type: 'page_orientation', orientation: norm });
  }

  openPrintPreview() {
    if (!this.workbook) return;
    this.closeRibbonPopover();
    this.closeContextMenu();
    this.printPreviewOpen = true;
    this.dom.printPreviewModal?.classList.remove('hidden');
    this.renderPrintPreview();
  }

  closePrintPreview() {
    this.printPreviewOpen = false;
    this.dom.printPreviewModal?.classList.add('hidden');
  }

  renderPrintPreview() {
    const sheet = this.getActiveSheet();
    const paper = this.dom.printPaper;
    if (!sheet || !paper) return;

    const orient = sheet.orientation === 'landscape' ? 'landscape' : 'portrait';
    paper.classList.toggle('is-landscape', orient === 'landscape');
    paper.classList.toggle('is-portrait', orient === 'portrait');
    if (this.dom.ppOrientBadge) {
      this.dom.ppOrientBadge.textContent = `Orientação: ${orient === 'landscape' ? 'Paisagem' : 'Retrato'}`;
    }
    this.dom.btnPpPortrait?.classList.toggle('is-active', orient === 'portrait');
    this.dom.btnPpLandscape?.classList.toggle('is-active', orient === 'landscape');

    // Prioriza gráfico selecionado, aba de gráfico ou primeiro gráfico da planilha
    const activeChart = this.getSelectedChart() || (sheet.charts || [])[0] || null;
    const hasChart = Boolean(activeChart);

    const headerHtml = `
      <div class="pp-sheet-header">
        <span>${this.workbook.name}.xlsx — ${sheet.name}</span>
        <span>${orient === 'landscape' ? 'A4 Paisagem (297×210 mm)' : 'A4 Retrato (210×297 mm)'}</span>
      </div>
    `;

    if (activeChart) {
      const src = this.findChartSourceSheet(activeChart);
      const w = orient === 'landscape' ? 520 : 230;
      const h = orient === 'landscape' ? 255 : 220;
      paper.innerHTML = `${headerHtml}<div style="flex:1;min-height:0;display:flex;align-items:center;justify-content:center">${renderChartSVG(activeChart, src, { width: w, height: h, printMode: true, workbook: this.workbook })}</div>`;
    } else {
      // Renderiza prévia limpa da tabela da planilha ativa
      const cols = Math.min(6, detectSheetColumns(sheet, this.workbook).length || 6);
      let rowsHtml = '';
      for (let r = 1; r <= 12; r++) {
        let cellsHtml = '';
        for (let c = 0; c < cols; c++) {
          const id = `${colIndexToLetter(c)}${r}`;
          const ev = evaluateCell(id, sheet, new Set(), this.workbook);
          const val = ev.ok ? String(ev.value ?? '') : ev.error;
          cellsHtml += r === 1 ? `<th>${val}</th>` : `<td>${val}</td>`;
        }
        rowsHtml += `<tr>${cellsHtml}</tr>`;
      }
      paper.innerHTML = `${headerHtml}<table class="pp-table">${rowsHtml}</table>`;
    }

    this.notifyChallenges({ type: 'print_preview', orientation: orient, hasChart, sheetName: sheet.name });
  }

  printCurrentSheetTo3D() {
    const sheet = this.getActiveSheet();
    const paper = this.dom.printPaper;
    if (!sheet || !this.workbook) return;

    const orient = sheet.orientation === 'landscape' ? 'landscape' : 'portrait';
    const activeChart = this.getSelectedChart() || (sheet.charts || [])[0] || null;
    const rowsSnapshot = [];
    if (!activeChart) {
      const cols = Math.min(6, detectSheetColumns(sheet, this.workbook).length || 6);
      for (let r = 1; r <= 12; r++) {
        const row = [];
        for (let c = 0; c < cols; c++) {
          const id = `${colIndexToLetter(c)}${r}`;
          const ev = evaluateCell(id, sheet, new Set(), this.workbook);
          row.push(ev.ok ? String(ev.value ?? '') : ev.error);
        }
        rowsSnapshot.push(row);
      }
    }

    const payload = {
      title: activeChart?.title || `${this.workbook.name}.xlsx — ${sheet.name}`,
      workbookName: this.workbook.name,
      sheetName: sheet.name,
      orientation: orient,
      isChart: Boolean(activeChart),
      chartType: activeChart?.type || 'column',
      rowsSnapshot,
      previewHtml: paper?.innerHTML || ''
    };

    if (this.onPrintTo3D) {
      this.onPrintTo3D(payload);
      this.showToast('🖨️ Documento enviado para a Impressora 3D no quarto!');
    }
  }

  /* ========================================================================
     V3: MODAL LOCALIZAR E SUBSTITUIR (Ctrl+U — 100% MINI-TECLADO PC)
     ======================================================================== */
  openFindReplace() {
    if (!this.workbook) return;
    this.closeRibbonPopover();
    this.closeContextMenu();
    if (this.isEditing) this.commitCellEditing();
    this.editingTableName = null;

    this.findReplace = {
      activeField: 'find',
      find: '',
      replace: '',
      formatBg: '',
      formatBgName: 'Sem preenchimento'
    };
    this.dom.findReplaceModal?.classList.remove('hidden');
    this.renderFindReplaceModal();
    this.inputOverlay?.showKeyboard();
  }

  closeFindReplace() {
    this.findReplace = null;
    this.dom.findReplaceModal?.classList.add('hidden');
  }

  renderFindReplaceModal() {
    if (!this.findReplace) return;
    const fr = this.findReplace;
    if (this.dom.frFindValue) this.dom.frFindValue.textContent = fr.find;
    if (this.dom.frReplaceValue) this.dom.frReplaceValue.textContent = fr.replace;

    const findActive = fr.activeField === 'find';
    this.dom.frFindField?.classList.toggle('active', findActive);
    this.dom.frFindCursor?.classList.toggle('hidden', !findActive);
    this.dom.frReplaceField?.classList.toggle('active', !findActive);
    this.dom.frReplaceCursor?.classList.toggle('hidden', findActive);

    if (this.dom.frFormatStatus) {
      this.dom.frFormatStatus.textContent = `Formato: ${fr.formatBgName}`;
    }

    const swContainer = this.dom.frFormatSwatches;
    if (swContainer) {
      swContainer.innerHTML = '';
      const quickColors = [
        { name: 'Sem preenchimento', bg: '' },
        { name: 'Azul Claro', bg: '#00b0f0' },
        { name: 'Azul 80%', fullName: 'Azul, Ênfase 1, Mais Claro 80%', bg: '#d9e1f2' },
        { name: 'Amarelo Claro', bg: '#fef08a' },
        { name: 'Verde Claro', bg: '#dcfce7' }
      ];
      for (const c of quickColors) {
        const realName = c.fullName || c.name;
        const btn = document.createElement('button');
        btn.type = 'button';
        btn.className = `fr-swatch-btn ${fr.formatBg === c.bg ? 'active' : ''}`;
        btn.setAttribute('data-fr-color', realName);
        btn.innerHTML = `<span class="fr-swatch-dot" style="background:${c.bg || '#ffffff'}"></span>${c.name}`;
        btn.addEventListener('click', () => {
          this.audio?.playClick();
          fr.formatBg = c.bg;
          fr.formatBgName = realName;
          this.renderFindReplaceModal();
        });
        swContainer.appendChild(btn);
      }
    }
  }

  executeReplaceAll() {
    if (!this.findReplace || !this.workbook) return;
    const sheet = this.getActiveSheet();
    const needle = this.findReplace.find.trim();
    const repl = this.findReplace.replace;
    const fmtBg = this.findReplace.formatBg;
    const fmtName = this.findReplace.formatBgName;

    if (!needle) {
      this.audio?.playError();
      this.showToast('Digite o texto em "Localizar" primeiro.');
      return;
    }

    const needleNorm = normalizeName(needle);
    const escapedNeedle = needle.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const exactCiRegex = new RegExp(escapedNeedle, 'gi');

    let replacedCount = 0;
    this.pushUndo();

    for (const [cellId, val] of Object.entries(sheet.cells || {})) {
      const str = String(val ?? '');
      if (!str) continue;
      let matched = false;
      let nextStr = str;

      if (exactCiRegex.test(str)) {
        exactCiRegex.lastIndex = 0;
        nextStr = str.replace(exactCiRegex, repl);
        matched = true;
      } else if (normalizeName(str) === needleNorm) {
        nextStr = repl;
        matched = true;
      } else if (normalizeName(str).includes(needleNorm)) {
        // Substituição preservando caso sem acento digitado
        const stripIdx = normalizeName(str).indexOf(needleNorm);
        nextStr = str.slice(0, stripIdx) + repl + str.slice(stripIdx + needle.length);
        matched = true;
      }

      if (matched) {
        sheet.cells[cellId] = nextStr;
        if (fmtBg) {
          sheet.styles[cellId] = {
            ...(sheet.styles[cellId] || {}),
            bg: fmtBg,
            bgName: fmtName
          };
        }
        replacedCount++;
      }
    }

    if (replacedCount > 0) {
      this.isDirty = true;
      this.closeFindReplace();
      this.renderAll();
      this.showToast(`${replacedCount} substituição(ões) concluída(s)!`);
      this.notifyChallenges({ type: 'replace_all', find: needle, replace: repl, count: replacedCount, formatBgName: fmtName });
    } else {
      this.undoStack.pop();
      this.audio?.playError();
      this.showToast(`Nenhuma ocorrência de "${needle}" encontrada.`);
    }
  }

  /* ========================================================================
     MENU DE CONTEXTO (CLIQUE DIREITO) E DIÁLOGO CUSTOMIZADO
     ======================================================================== */
  openContextMenuForSelection(x, y) {
    if (!this.workbook) return;
    const isColSel = this.selection.type === 'cols';
    const items = [
      ...(isColSel
        ? [
            { label: 'Largura da Coluna...', onClick: () => this.promptColumnWidth() },
            { label: 'AutoAjuste da Largura da Coluna', onClick: () => this.autoFitSelectedColumns() },
            { sep: true }
          ]
        : []),
      { label: 'Inserir Linha (Acima)', onClick: () => this.insertRowAtSelection('above') },
      { label: 'Inserir Linha (Abaixo)', onClick: () => this.insertRowAtSelection('below') },
      { label: 'Excluir Linha', onClick: () => this.deleteSelectedRow() },
      { sep: true },
      { label: 'Altura da Linha...', onClick: () => this.promptRowHeight(false) },
      { label: 'Altura de TODAS as Linhas...', onClick: () => this.promptRowHeight(true) },
      ...(!isColSel
        ? [
            { label: 'Largura da Coluna...', onClick: () => this.promptColumnWidth() },
            { label: 'AutoAjuste da Largura da Coluna', onClick: () => this.autoFitSelectedColumns() }
          ]
        : []),
      { sep: true },
      { label: 'Inserir Coluna', onClick: () => this.insertColAtSelection() },
      { label: 'Excluir Coluna', onClick: () => this.deleteSelectedCol() },
      { sep: true },
      { label: this.autoFillMode ? 'Desativar Modo AutoFill' : 'Ativar Modo AutoFill (Alça)', onClick: () => this.setAutoFillMode(!this.autoFillMode) },
      { label: 'Localizar e Substituir (Ctrl+U)', onClick: () => this.openFindReplace() },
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
     V5: FORMATAÇÃO CONDICIONAL, CONGELAR PAINÉIS & VALIDAÇÃO DE DADOS
     ======================================================================== */
  bindV5Modals() {
    // Modal Formatação Condicional
    document.getElementById('btn-cf-close')?.addEventListener('click', () => {
      this.audio?.playClick();
      this.closeCondFormatModal();
    });
    document.getElementById('btn-cf-cancel')?.addEventListener('click', () => {
      this.audio?.playClick();
      this.closeCondFormatModal();
    });
    document.getElementById('btn-cf-apply')?.addEventListener('click', () => {
      this.audio?.playClick();
      this.applyCondFormatFromModal();
    });
    document.getElementById('btn-cf-clear')?.addEventListener('click', () => {
      this.audio?.playClick();
      this.clearCondFormatOnSelection();
    });
    document.getElementById('cf-rule-type')?.addEventListener('change', (e) => {
      if (!this.condFormatModal) return;
      this.condFormatModal.type = e.target.value;
      this.renderCondFormatModal();
    });
    document.getElementById('cf-preset-select')?.addEventListener('change', (e) => {
      if (!this.condFormatModal) return;
      this.condFormatModal.preset = e.target.value;
    });
    document.getElementById('cf-value-field')?.addEventListener('click', () => {
      if (!this.condFormatModal) return;
      this.audio?.playClick();
      this.inputOverlay?.showKeyboard();
    });

    // Modal Validação de Dados (Lista Suspensa)
    document.getElementById('btn-dv-close')?.addEventListener('click', () => {
      this.audio?.playClick();
      this.closeValidationModal();
    });
    document.getElementById('btn-dv-cancel')?.addEventListener('click', () => {
      this.audio?.playClick();
      this.closeValidationModal();
    });
    document.getElementById('btn-dv-ok')?.addEventListener('click', () => {
      this.audio?.playClick();
      this.confirmValidationModal();
    });
    document.getElementById('btn-dv-remove')?.addEventListener('click', () => {
      this.audio?.playClick();
      this.removeValidationOnSelection();
    });
    document.getElementById('dv-list-field')?.addEventListener('click', () => {
      if (!this.validationModal) return;
      this.audio?.playClick();
      this.inputOverlay?.showKeyboard();
    });
  }

  getSelectionRangeString() {
    if (this.selection.type === 'range' && this.selection.rangeStart && this.selection.rangeEnd) {
      return `${this.selection.rangeStart}:${this.selection.rangeEnd}`;
    }
    const cells = this.getTargetCellIds();
    if (cells.length <= 1) return this.activeCell || 'A1';
    let minC = 99;
    let maxC = -1;
    let minR = 99999;
    let maxR = -1;
    for (const id of cells) {
      const ref = parseCellRef(id);
      if (!ref) continue;
      minC = Math.min(minC, ref.col);
      maxC = Math.max(maxC, ref.col);
      minR = Math.min(minR, ref.row);
      maxR = Math.max(maxR, ref.row);
    }
    if (maxC < 0) return this.activeCell || 'A1';
    return `${colIndexToLetter(minC)}${minR}:${colIndexToLetter(maxC)}${maxR}`;
  }

  openCondFormatModal() {
    if (!this.workbook) return;
    const sheet = this.getActiveSheet();
    if (!sheet || sheet.type === 'chart') return;
    if (this.isEditing) this.commitCellEditing();
    this.closeRibbonPopover();
    this.closeContextMenu();

    const rangeStr = this.getSelectionRangeString();
    this.condFormatModal = {
      range: rangeStr,
      type: 'contains',
      value: '',
      preset: 'green'
    };

    const typeSel = document.getElementById('cf-rule-type');
    const presetSel = document.getElementById('cf-preset-select');
    if (typeSel) typeSel.value = 'contains';
    if (presetSel) presetSel.value = 'green';

    document.getElementById('cond-format-modal')?.classList.remove('hidden');
    this.renderCondFormatModal();
    this.inputOverlay?.showKeyboard();
  }

  closeCondFormatModal() {
    this.condFormatModal = null;
    document.getElementById('cond-format-modal')?.classList.add('hidden');
  }

  renderCondFormatModal() {
    if (!this.condFormatModal) return;
    const sheet = this.getActiveSheet();
    const cf = this.condFormatModal;
    const badge = document.getElementById('cf-range-badge');
    const valRow = document.getElementById('cf-value-row');
    const presetRow = document.getElementById('cf-preset-row');
    const valText = document.getElementById('cf-value-text');
    const rulesEl = document.getElementById('cf-existing-rules');

    if (badge) badge.textContent = cf.range;
    if (valText) valText.textContent = cf.value;
    const isScale = cf.type === 'color-scale';
    valRow?.classList.toggle('hidden', isScale);
    presetRow?.classList.toggle('hidden', isScale);

    if (rulesEl) {
      const rules = sheet?.condFormats || [];
      if (!rules.length) {
        rulesEl.innerHTML = '<span style="font-size:10px;color:#64748b">Nenhuma regra aplicada nesta aba ainda.</span>';
      } else {
        const typeLbl = { contains: 'Contém', gt: '>', lt: '<', 'color-scale': 'Escala de Cor' };
        rulesEl.innerHTML = rules
          .map((r) => {
            const cls = r.type === 'color-scale' ? 'scale' : (r.preset || 'green');
            const detail = r.type === 'color-scale' ? 'Escala' : `${typeLbl[r.type] || r.type} "${r.value}"`;
            return `<span class="v5-cf-chip ${cls}">${r.range}: ${detail}</span>`;
          })
          .join('');
      }
    }
  }

  applyCondFormatFromModal() {
    if (!this.condFormatModal) return;
    const sheet = this.getActiveSheet();
    if (!sheet) return;
    const { range, type, value, preset } = this.condFormatModal;
    if (type !== 'color-scale' && !String(value).trim()) {
      this.showToast('Digite um valor ou texto para a regra.');
      return;
    }

    this.pushUndo();
    if (!sheet.condFormats) sheet.condFormats = [];
    sheet.condFormats.push({
      id: `cf_${Date.now()}`,
      range,
      type,
      value: String(value).trim(),
      preset
    });
    this.isDirty = true;
    // Limpa campo para facilitar adicionar uma 2ª regra (ex.: "Bateu" Verde e depois "Abaixo" Vermelho)
    this.condFormatModal.value = '';
    this.renderCondFormatModal();
    this.renderAll();
    this.showToast(`Regra de Formatação Condicional aplicada em ${range}!`);
    this.notifyChallenges({ type: 'cond_format', range, ruleType: type, value, preset });
  }

  clearCondFormatOnSelection() {
    const sheet = this.getActiveSheet();
    if (!sheet) return;
    this.pushUndo();
    sheet.condFormats = [];
    this.isDirty = true;
    this.renderCondFormatModal();
    this.renderAll();
    this.showToast('Regras de Formatação Condicional removidas.');
  }

  evaluateConditionalStyle(cellId, ev, sheet) {
    const rules = sheet?.condFormats;
    if (!Array.isArray(rules) || rules.length === 0) return null;
    if (!ev || !ev.ok || ev.value === '' || ev.value === null || ev.value === undefined) return null;

    const PRESETS = {
      green: { bg: '#c6efce', color: '#006100' },
      red: { bg: '#ffc7ce', color: '#9c0006' },
      yellow: { bg: '#ffeb9c', color: '#9c6500' }
    };

    const ref = parseCellRef(cellId);
    if (!ref) return null;

    let applied = null;
    for (const rule of rules) {
      const parts = String(rule.range || '').split(':');
      const a = parseCellRef(parts[0]);
      const b = parseCellRef(parts[1] || parts[0]);
      if (!a || !b) continue;
      const inRange =
        ref.col >= Math.min(a.col, b.col) &&
        ref.col <= Math.max(a.col, b.col) &&
        ref.row >= Math.min(a.row, b.row) &&
        ref.row <= Math.max(a.row, b.row);
      if (!inRange) continue;

      if (rule.type === 'contains') {
        if (normalizeName(ev.value).includes(normalizeName(rule.value))) {
          applied = PRESETS[rule.preset] || PRESETS.green;
        }
      } else if (rule.type === 'gt' || rule.type === 'lt') {
        const cellNum = typeof ev.value === 'number' ? ev.value : parsePtBrNumber(ev.value);
        const targetNum = parsePtBrNumber(rule.value);
        if (!Number.isNaN(cellNum) && !Number.isNaN(targetNum)) {
          if (rule.type === 'gt' && cellNum > targetNum) applied = PRESETS[rule.preset] || PRESETS.green;
          if (rule.type === 'lt' && cellNum < targetNum) applied = PRESETS[rule.preset] || PRESETS.red;
        }
      } else if (rule.type === 'color-scale') {
        const cellNum = typeof ev.value === 'number' ? ev.value : parsePtBrNumber(ev.value);
        if (!Number.isNaN(cellNum)) {
          const allIds = expandRange(`${parts[0]}:${parts[1] || parts[0]}`);
          const nums = [];
          for (const id of allIds) {
            const oEv = evaluateCell(id, sheet, new Set(), this.workbook);
            if (oEv.ok && oEv.value !== '') {
              const n = typeof oEv.value === 'number' ? oEv.value : parsePtBrNumber(oEv.value);
              if (!Number.isNaN(n)) nums.push(n);
            }
          }
          if (nums.length >= 2) {
            const minV = Math.min(...nums);
            const maxV = Math.max(...nums);
            const t = maxV === minV ? 0.5 : (cellNum - minV) / (maxV - minV);
            const hue = Math.round(t * 120); // 0=vermelho -> 60=amarelo -> 120=verde
            applied = { bg: `hsl(${hue}, 82%, 86%)`, color: '#0f172a' };
          }
        }
      }
    }
    return applied;
  }

  /* ---- CONGELAR PAINÉIS (EXIBIR -> CONGELAR PAINÉIS) ---- */
  openFreezePanesPopover(anchorBtn) {
    const sheet = this.getActiveSheet();
    if (!sheet || sheet.type === 'chart') return;
    const f = sheet.freeze || { rows: 0, cols: 0 };
    const items = [
      {
        label: `${f.rows === 1 && f.cols === 0 ? '✓ ' : ''}Congelar Linha Superior`,
        action: () => this.setFreezePanes(1, 0),
        dataAttr: 'freeze-top-row'
      },
      {
        label: `${f.rows === 0 && f.cols === 1 ? '✓ ' : ''}Congelar Primeira Coluna`,
        action: () => this.setFreezePanes(0, 1),
        dataAttr: 'freeze-first-col'
      },
      {
        label: `${f.rows === 1 && f.cols === 1 ? '✓ ' : ''}Congelar Linha Superior e 1ª Coluna`,
        action: () => this.setFreezePanes(1, 1),
        dataAttr: 'freeze-both'
      },
      {
        label: 'Descongelar Painéis',
        action: () => this.setFreezePanes(0, 0),
        dataAttr: 'unfreeze'
      }
    ];
    this.showRibbonPopover(anchorBtn, (pop) => {
      pop.innerHTML = '<div class="rp-title">Congelar Painéis</div>';
      for (const it of items) {
        const b = document.createElement('button');
        b.type = 'button';
        b.className = 'rp-item';
        b.setAttribute('data-freeze-opt', it.dataAttr);
        b.textContent = it.label;
        b.addEventListener('click', () => {
          this.audio?.playClick();
          this.closeRibbonPopover();
          it.action();
        });
        pop.appendChild(b);
      }
    });
  }

  setFreezePanes(rows = 0, cols = 0) {
    const sheet = this.getActiveSheet();
    if (!sheet) return;
    this.pushUndo();
    sheet.freeze = { rows, cols };
    this.isDirty = true;
    this.renderAll();
    const msg =
      rows === 0 && cols === 0
        ? 'Painéis descongelados.'
        : rows >= 1 && cols >= 1
          ? 'Linha Superior e 1ª Coluna congeladas!'
          : rows >= 1
            ? 'Linha Superior congelada!'
            : 'Primeira Coluna congelada!';
    this.showToast(msg);
    this.notifyChallenges({ type: 'freeze_panes', rows, cols });
  }

  /* ---- VALIDAÇÃO DE DADOS — LISTA SUSPENSA (DADOS -> VALIDAÇÃO DE DADOS) ---- */
  openValidationModal() {
    if (!this.workbook) return;
    const sheet = this.getActiveSheet();
    if (!sheet || sheet.type === 'chart') return;
    if (this.isEditing) this.commitCellEditing();
    this.closeRibbonPopover();
    this.closeContextMenu();

    const rangeStr = this.getSelectionRangeString();
    const existing = sheet.validations?.[this.activeCell];
    this.validationModal = {
      range: rangeStr,
      cells: this.getTargetCellIds(),
      value: existing?.items ? existing.items.join(';') : ''
    };
    document.getElementById('validation-modal')?.classList.remove('hidden');
    this.renderValidationModal();
    this.inputOverlay?.showKeyboard();
  }

  closeValidationModal() {
    this.validationModal = null;
    document.getElementById('validation-modal')?.classList.add('hidden');
  }

  renderValidationModal() {
    if (!this.validationModal) return;
    const badge = document.getElementById('dv-range-badge');
    const valEl = document.getElementById('dv-list-value');
    if (badge) badge.textContent = this.validationModal.range;
    if (valEl) valEl.textContent = this.validationModal.value;
  }

  confirmValidationModal() {
    if (!this.validationModal) return;
    const sheet = this.getActiveSheet();
    if (!sheet) return;
    const items = this.validationModal.value
      .split(';')
      .map((s) => s.trim())
      .filter(Boolean);
    if (!items.length) {
      this.showToast('Digite pelo menos um item separado por ponto e vírgula (;).');
      return;
    }
    this.pushUndo();
    if (!sheet.validations) sheet.validations = {};
    for (const id of this.validationModal.cells) {
      sheet.validations[id] = { type: 'list', items };
    }
    const rangeStr = this.validationModal.range;
    this.closeValidationModal();
    this.isDirty = true;
    this.renderAll();
    this.showToast(`Lista suspensa aplicada em ${rangeStr} (${items.length} opções)!`);
    this.notifyChallenges({ type: 'data_validation', range: rangeStr, items });
  }

  removeValidationOnSelection() {
    const sheet = this.getActiveSheet();
    if (!sheet || !this.validationModal) return;
    this.pushUndo();
    for (const id of this.validationModal.cells) {
      delete sheet.validations?.[id];
    }
    this.closeValidationModal();
    this.isDirty = true;
    this.renderAll();
    this.showToast('Validação de Dados removida da seleção.');
  }

  openCellValidationPicker(cellId, items, anchorBtn) {
    this.showRibbonPopover(anchorBtn, (pop) => {
      pop.innerHTML = `<div class="rp-title">Lista (${cellId})</div>`;
      for (const item of items) {
        const b = document.createElement('button');
        b.type = 'button';
        b.className = 'rp-item';
        b.setAttribute('data-val-option', item);
        b.textContent = item;
        b.addEventListener('click', () => {
          this.audio?.playClick();
          this.closeRibbonPopover();
          const sheet = this.getActiveSheet();
          if (!sheet) return;
          this.pushUndo();
          sheet.cells[cellId] = item;
          this.isDirty = true;
          this.renderAll();
          this.notifyChallenges({ type: 'cell_edit', cellId, value: item });
        });
        pop.appendChild(b);
      }
    });
  }

  /* ========================================================================
     NOTIFICAÇÃO PARA OS DESAFIOS & TOAST
     ======================================================================== */
  getChallengeSnapshot() {
    const selectedRange =
      this.selection.type === 'range' && this.selection.rangeStart && this.selection.rangeEnd
        ? `${this.selection.rangeStart}:${this.selection.rangeEnd}`
        : null;
    return {
      workbook: this.workbook,
      ribbonMode: this.ribbonMode,
      selectedRows: this.selection.type === 'rows' ? this.selection.rows : [],
      selectedCols: this.selection.type === 'cols' ? this.selection.cols : [],
      selectedRange,
      selectedCells: this.selection.cells || []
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
