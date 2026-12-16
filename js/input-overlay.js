/**
 * input-overlay.js — Mouse Híbrido (Toque Direto + Trackpad Virtual) + Mini-Teclado QWERTY de PC Retrátil
 *
 * - NUNCA abre o teclado nativo do celular.
 * - Teclas modificadoras sticky (CTRL, SHIFT, ALT): 1 toque arma, 2 toques trava continuamente.
 * - Suporte a acentos PT-BR (~, ´, ^) e Ç para digitar VendasPorRegião, Irecê, etc.
 * - Atalhos reais PT-BR: Ctrl+C/V/X/Z/Y/B/S/N, Alt+Enter, F2, Ctrl+Setas, Ctrl+Home/End, Ctrl+Clique.
 */

const DEAD_KEY_MAP = {
  '~': { a: 'ã', o: 'õ', A: 'Ã', O: 'Õ' },
  '´': { a: 'á', e: 'é', i: 'í', o: 'ó', u: 'ú', A: 'Á', E: 'É', I: 'Í', O: 'Ó', U: 'Ú' },
  '^': { a: 'â', e: 'ê', o: 'ô', A: 'Â', E: 'Ê', O: 'Ô' }
};

const PTBR_FORMULA_SUGGESTIONS = [
  'SOMA(',
  'MÉDIA(',
  'MÁXIMO(',
  'MÍNIMO(',
  'SE(',
  'PROCV(',
  'SOMASE(',
  'MÉDIASE(',
  'CONT.SE(',
  'CONT.VALORES(',
  'CONT.NÚM(',
  'E(',
  'OU(',
  'MAIOR(',
  'MENOR(',
  'ARRED(',
  'CONCATENAR(',
  'HOJE()'
];

function stripAccentsUpper(str) {
  return String(str ?? '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toUpperCase();
}

export class InputOverlay {
  constructor({ excel, audio, challenges = null }) {
    this.excel = excel;
    this.audio = audio;
    this.challenges = challenges;

    // Estado do Mini-Teclado PC
    this.keyboardVisible = false;
    // Modificadores: 'off' | 'armed' | 'locked'
    this.mods = { ctrl: 'off', shift: 'off', alt: 'off' };
    this.lastModTapTime = { ctrl: 0, shift: 0, alt: 0 };
    this.pendingDeadKey = null; // '~' | '´' | '^' | null
    this.autocompleteMatches = [];
    this.externalKeyHandler = null;

    // Estado do Trackpad Virtual
    this.trackpadActive = false;
    this.cursorPos = { x: 240, y: 180 };
    this.tpPointerId = null;
    this.tpLast = { x: 0, y: 0 };

    this.dom = {
      kbEl: document.getElementById('pc-keyboard'),
      btnToggleKb: document.getElementById('btn-toggle-keyboard'),
      btnToggleTp: document.getElementById('btn-toggle-trackpad'),
      tpWidget: document.getElementById('trackpad-widget'),
      tpSurface: document.getElementById('trackpad-surface'),
      btnCloseTp: document.getElementById('btn-close-trackpad'),
      btnTpLeft: document.getElementById('btn-tp-left'),
      btnTpRight: document.getElementById('btn-tp-right'),
      cursorEl: document.getElementById('virtual-cursor')
    };

    this.renderKeyboard();
    this.bindControls();
    this.bindPhysicalKeyboard();
  }

  isCtrlActive() {
    return this.mods.ctrl !== 'off';
  }

  isShiftActive() {
    return this.mods.shift !== 'off';
  }

  isAltActive() {
    return this.mods.alt !== 'off';
  }

  /** Consome modificadores em estado 'armed' após uso (mantém os que estão 'locked') */
  consumeArmedModifiers() {
    let changed = false;
    for (const k of ['ctrl', 'shift', 'alt']) {
      if (this.mods[k] === 'armed') {
        this.mods[k] = 'off';
        changed = true;
      }
    }
    if (changed) this.renderKeyboard();
  }

  showKeyboard() {
    this.keyboardVisible = true;
    this.dom.kbEl?.classList.remove('hidden');
    this.dom.btnToggleKb?.setAttribute('aria-pressed', 'true');
    // Post-it Inteligente: recolhe para pílula compacta quando teclado abre
    this.challenges?.setPostitCollapsed(true);
  }

  hideKeyboard() {
    this.keyboardVisible = false;
    this.dom.kbEl?.classList.add('hidden');
    this.dom.btnToggleKb?.setAttribute('aria-pressed', 'false');
  }

  toggleKeyboard() {
    this.audio?.playClick();
    if (this.keyboardVisible) this.hideKeyboard();
    else this.showKeyboard();
  }

  setTrackpadActive(flag) {
    this.trackpadActive = Boolean(flag);
    this.dom.tpWidget?.classList.toggle('hidden', !this.trackpadActive);
    this.dom.cursorEl?.classList.toggle('hidden', !this.trackpadActive);
    this.dom.btnToggleTp?.setAttribute('aria-pressed', String(this.trackpadActive));
    if (this.trackpadActive) {
      this.challenges?.setPostitCollapsed(true);
      this.cursorPos = { x: window.innerWidth * 0.42, y: window.innerHeight * 0.45 };
      this.updateCursorEl();
    }
  }

  /** Atualiza a faixa de autocomplete de fórmulas PT-BR + nomes de Tabelas quando o usuário digita '=' */
  updateFormulaAutocomplete(editBuffer = '', isEditing = false) {
    const trimmed = String(editBuffer ?? '').trim();
    if (!isEditing || !trimmed.startsWith('=')) {
      if (this.autocompleteMatches.length > 0) {
        this.autocompleteMatches = [];
        this.renderAutocompleteStrip();
      }
      return;
    }

    const tailMatch = /(?:^=|[+\-*/(;:\s])([A-Za-zÀ-ÿ0-9_.]*)$/.exec(trimmed);
    const prefix = tailMatch ? stripAccentsUpper(tailMatch[1]) : '';
    const insideParens = trimmed.includes('(');

    const tableNames = (this.excel?.getActiveSheetTableNames?.() || []).map((name) => ({
      token: name,
      isTable: true
    }));
    const fnItems = PTBR_FORMULA_SUGGESTIONS.map((fn) => ({ token: fn, isTable: false }));

    // Dentro de parênteses (ex.: "=SOMA("), prioriza nomes de Tabelas na frente!
    const pool = insideParens ? [...tableNames, ...fnItems] : [...fnItems, ...tableNames];
    this.autocompleteMatches = prefix
      ? pool.filter((item) => stripAccentsUpper(item.token).startsWith(prefix))
      : pool;

    this.renderAutocompleteStrip();
  }

  renderAutocompleteStrip() {
    const kb = this.dom.kbEl;
    if (!kb) return;
    let strip = kb.querySelector('#pc-kb-autocomplete');
    if (this.autocompleteMatches.length === 0) {
      strip?.remove();
      return;
    }

    if (!strip) {
      strip = document.createElement('div');
      strip.id = 'pc-kb-autocomplete';
      strip.className = 'pc-kb-autocomplete';
      kb.prepend(strip);
    }

    strip.innerHTML = '<span class="ac-label">fx</span>';
    for (const item of this.autocompleteMatches) {
      const chip = document.createElement('button');
      chip.type = 'button';
      chip.className = `ac-chip ${item.isTable ? 'ac-table' : ''}`;
      chip.textContent = item.isTable ? `⊞ ${item.token}` : item.token;
      chip.setAttribute('data-ac-fn', item.token);
      chip.addEventListener('click', (e) => {
        e.stopPropagation();
        this.audio?.playKey();
        this.excel.applyFormulaSuggestion(item.token);
      });
      strip.appendChild(chip);
    }
  }

  updateCursorEl() {
    if (!this.dom.cursorEl) return;
    this.dom.cursorEl.style.left = `${Math.round(this.cursorPos.x)}px`;
    this.dom.cursorEl.style.top = `${Math.round(this.cursorPos.y)}px`;
  }

  bindControls() {
    this.dom.btnToggleKb?.addEventListener('click', () => this.toggleKeyboard());

    this.dom.btnToggleTp?.addEventListener('click', () => {
      this.audio?.playClick();
      this.setTrackpadActive(!this.trackpadActive);
    });

    this.dom.btnCloseTp?.addEventListener('click', () => {
      this.audio?.playClick();
      this.setTrackpadActive(false);
    });

    // Arrastar no Trackpad Virtual move o cursor de setinha
    this.dom.tpSurface?.addEventListener('pointerdown', (e) => {
      this.tpPointerId = e.pointerId;
      this.tpLast = { x: e.clientX, y: e.clientY };
      this.dom.tpSurface.setPointerCapture?.(e.pointerId);
    });

    this.dom.tpSurface?.addEventListener('pointermove', (e) => {
      if (e.pointerId !== this.tpPointerId) return;
      const dx = (e.clientX - this.tpLast.x) * 2.1;
      const dy = (e.clientY - this.tpLast.y) * 2.1;
      this.tpLast = { x: e.clientX, y: e.clientY };
      this.cursorPos.x = Math.max(4, Math.min(window.innerWidth - 4, this.cursorPos.x + dx));
      this.cursorPos.y = Math.max(4, Math.min(window.innerHeight - 4, this.cursorPos.y + dy));
      this.updateCursorEl();
    });

    const endTp = (e) => {
      if (e.pointerId === this.tpPointerId) this.tpPointerId = null;
    };
    this.dom.tpSurface?.addEventListener('pointerup', endTp);
    this.dom.tpSurface?.addEventListener('pointercancel', endTp);

    // Botão Esquerdo do Trackpad
    this.dom.btnTpLeft?.addEventListener('click', () => {
      this.audio?.playClick();
      const target = this.elementUnderCursor();
      if (target) {
        target.dispatchEvent(new MouseEvent('click', {
          bubbles: true,
          cancelable: true,
          clientX: this.cursorPos.x,
          clientY: this.cursorPos.y,
          ctrlKey: this.isCtrlActive(),
          shiftKey: this.isShiftActive(),
          altKey: this.isAltActive()
        }));
      }
    });

    // Botão Direito do Trackpad
    this.dom.btnTpRight?.addEventListener('click', () => {
      this.audio?.playClick();
      const target = this.elementUnderCursor();
      if (target) {
        target.dispatchEvent(new MouseEvent('contextmenu', {
          bubbles: true,
          cancelable: true,
          clientX: this.cursorPos.x,
          clientY: this.cursorPos.y
        }));
      } else {
        this.excel.openContextMenuForSelection(this.cursorPos.x, this.cursorPos.y);
      }
    });
  }

  elementUnderCursor() {
    // Oculta temporariamente cursor para não interceptar hit-test
    this.dom.cursorEl?.classList.add('hidden');
    const el = document.elementFromPoint(this.cursorPos.x, this.cursorPos.y);
    if (this.trackpadActive) this.dom.cursorEl?.classList.remove('hidden');
    return el;
  }

  /* ========================================================================
     MINI-TECLADO QWERTY DE PC (RENDERIZAÇÃO + LÓGICA STICKY/ACENTOS)
     ======================================================================== */
  renderKeyboard() {
    const kb = this.dom.kbEl;
    if (!kb) return;
    kb.innerHTML = '';

    const upper = this.isShiftActive();
    const fmt = (ch) => (upper ? ch.toUpperCase() : ch.toLowerCase());

    const modClass = (m) => {
      if (this.mods[m] === 'locked') return 'k-mod locked';
      if (this.mods[m] === 'armed') return 'k-mod armed';
      return 'k-mod';
    };

    const modLabel = (name, m) => {
      if (this.mods[m] === 'locked') return `${name}🔒`;
      return name;
    };

    // Faixa compacta de símbolos de fórmula V5 (F4, $, ", <, >, !, &, %)
    const symBar = document.createElement('div');
    symBar.className = 'pc-kb-symbar';
    const symSpecs = [
      { label: 'F4 ($)', key: 'F4', cls: 'k-sym k-f4', title: 'Travar referência absoluta ($G$1)' },
      { label: '$', key: '$', cls: 'k-sym' },
      { label: '"', key: '"', cls: 'k-sym' },
      { label: '<', key: '<', cls: 'k-sym' },
      { label: '>', key: '>', cls: 'k-sym' },
      { label: '!', key: '!', cls: 'k-sym', title: 'Separador de aba (ex.: Produtos!A2:D9)' },
      { label: '&', key: '&', cls: 'k-sym' },
      { label: '%', key: '%', cls: 'k-sym' },
      { label: '[', key: '[', cls: 'k-sym' },
      { label: ']', key: ']', cls: 'k-sym' }
    ];
    for (const sp of symSpecs) {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = `pc-key ${sp.cls}`;
      btn.textContent = sp.label;
      if (sp.title) btn.title = sp.title;
      btn.setAttribute('data-pc-key', sp.key);
      btn.addEventListener('click', (e) => {
        e.stopPropagation();
        this.handleVirtualKeyPress(sp.key);
      });
      symBar.appendChild(btn);
    }
    kb.appendChild(symBar);

    const rows = [
      [
        { label: 'ESC', key: 'Escape', cls: 'k-fn' },
        { label: 'F2', key: 'F2', cls: 'k-fn' },
        ...'1234567890'.split('').map((d) => ({ label: d, key: d })),
        { label: '=', key: '=', cls: 'k-op' },
        { label: ';', key: ';', cls: 'k-op' },
        { label: ':', key: ':', cls: 'k-op' },
        { label: '⌫', key: 'Backspace', cls: 'k-fn k-wide' }
      ],
      [
        { label: 'TAB', key: 'Tab', cls: 'k-fn' },
        ...'QWERTYUIOP'.split('').map((ch) => ({ label: fmt(ch), key: ch })),
        { label: '/', key: '/', cls: 'k-op' },
        { label: '*', key: '*', cls: 'k-op' },
        { label: '_', key: '_', cls: 'k-op' },
        { label: 'DEL', key: 'Delete', cls: 'k-fn' }
      ],
      [
        { label: modLabel('SHIFT', 'shift'), mod: 'shift', cls: modClass('shift') },
        ...'ASDFGHJKL'.split('').map((ch) => ({ label: fmt(ch), key: ch })),
        { label: fmt('Ç'), key: 'Ç' },
        { label: '+', key: '+', cls: 'k-op' },
        { label: upper ? '_' : '-', key: '-', cls: 'k-op' },
        { label: 'ENTER', key: 'Enter', cls: 'k-enter' }
      ],
      [
        { label: modLabel('CTRL', 'ctrl'), mod: 'ctrl', cls: modClass('ctrl') },
        { label: modLabel('ALT', 'alt'), mod: 'alt', cls: modClass('alt') },
        ...'ZXCVBNM'.split('').map((ch) => ({ label: fmt(ch), key: ch })),
        { label: ',', key: ',', cls: 'k-op' },
        { label: '.', key: '.', cls: 'k-op' },
        { label: '(', key: '(', cls: 'k-op' },
        { label: ')', key: ')', cls: 'k-op' },
        { label: '↑', key: 'ArrowUp', cls: 'k-fn' }
      ],
      [
        { label: '~', dead: '~', cls: `k-fn ${this.pendingDeadKey === '~' ? 'armed k-mod' : ''}` },
        { label: '´', dead: '´', cls: `k-fn ${this.pendingDeadKey === '´' ? 'armed k-mod' : ''}` },
        { label: '^', dead: '^', cls: `k-fn ${this.pendingDeadKey === '^' ? 'armed k-mod' : ''}` },
        { label: 'Home', key: 'Home', cls: 'k-fn' },
        { label: 'Espaço', key: ' ', cls: 'k-space' },
        { label: 'End', key: 'End', cls: 'k-fn' },
        { label: '←', key: 'ArrowLeft', cls: 'k-fn' },
        { label: '↓', key: 'ArrowDown', cls: 'k-fn' },
        { label: '→', key: 'ArrowRight', cls: 'k-fn' },
        { label: '⬇', action: 'hide', cls: 'k-hide' }
      ]
    ];

    for (const row of rows) {
      const rowEl = document.createElement('div');
      rowEl.className = 'pc-kb-row';
      for (const spec of row) {
        const btn = document.createElement('button');
        btn.type = 'button';
        btn.className = `pc-key ${spec.cls || ''}`;
        btn.textContent = spec.label;

        const attr = spec.mod ? `mod-${spec.mod}` : (spec.dead ? `dead-${spec.dead}` : (spec.action || spec.key));
        btn.setAttribute('data-pc-key', attr);

        btn.addEventListener('click', (e) => {
          e.stopPropagation();
          if (spec.action === 'hide') {
            this.audio?.playClick();
            this.hideKeyboard();
            return;
          }
          if (spec.mod) {
            this.handleModifierTap(spec.mod);
            return;
          }
          if (spec.dead) {
            this.audio?.playKey();
            this.pendingDeadKey = this.pendingDeadKey === spec.dead ? null : spec.dead;
            this.renderKeyboard();
            return;
          }
          this.handleVirtualKeyPress(spec.key);
        });
        rowEl.appendChild(btn);
      }
      kb.appendChild(rowEl);
    }
    this.renderAutocompleteStrip();
  }

  setExternalKeyHandler(fn) {
    this.externalKeyHandler = typeof fn === 'function' ? fn : null;
  }

  handleModifierTap(mod) {
    this.audio?.playKey();
    const now = performance.now();
    const isDoubleTap = now - this.lastModTapTime[mod] < 420;
    this.lastModTapTime[mod] = now;

    if (this.mods[mod] === 'off') {
      this.mods[mod] = 'armed';
    } else if (this.mods[mod] === 'armed') {
      this.mods[mod] = isDoubleTap ? 'locked' : 'off';
    } else {
      this.mods[mod] = 'off';
    }
    this.renderKeyboard();
  }

  handleVirtualKeyPress(rawKey) {
    this.audio?.playKey();
    const ctrl = this.isCtrlActive();
    const shift = this.isShiftActive();
    const alt = this.isAltActive();

    let keyToSend = rawKey;
    if (!ctrl && !alt && rawKey === '-' && shift) {
      keyToSend = '_';
    } else if (!ctrl && !alt && rawKey.length === 1 && /[A-ZÇ]/.test(rawKey)) {
      keyToSend = shift ? rawKey.toUpperCase() : rawKey.toLowerCase();
      if (this.pendingDeadKey) {
        const mapped = DEAD_KEY_MAP[this.pendingDeadKey]?.[keyToSend];
        if (mapped) keyToSend = mapped;
        this.pendingDeadKey = null;
      }
    } else if (this.pendingDeadKey && rawKey === ' ') {
      keyToSend = this.pendingDeadKey;
      this.pendingDeadKey = null;
    }

    if (this.externalKeyHandler) {
      const handled = this.externalKeyHandler({ key: keyToSend, ctrl, shift, alt });
      if (handled) {
        this.consumeArmedModifiers();
        return;
      }
    }

    this.excel.handleKeyInput({ key: keyToSend, ctrl, shift, alt });
    this.consumeArmedModifiers();
  }

  /* ========================================================================
     SUPORTE A TECLADO FÍSICO (DESKTOP / ACESSIBILIDADE)
     ======================================================================== */
  bindPhysicalKeyboard() {
    window.addEventListener('keydown', (e) => {
      const excelView = document.getElementById('excel-view');
      const excelOpen = Boolean(excelView && !excelView.classList.contains('hidden'));
      if (!excelOpen && !this.externalKeyHandler) return;
      // Não interceptar se modal do caderno/bloquinho estiver aberto
      if (!document.getElementById('shortcuts-modal')?.classList.contains('hidden')) return;
      if (!document.getElementById('challenges-modal')?.classList.contains('hidden')) return;
      // Não interceptar range sliders nem selects nativos focados
      if (e.target?.tagName === 'INPUT' && e.target.type === 'range') return;
      if (e.target?.tagName === 'SELECT') return;

      const ctrl = e.ctrlKey || e.metaKey || this.isCtrlActive();
      const shift = e.shiftKey || this.isShiftActive();
      const alt = e.altKey || this.isAltActive();

      if (['Control', 'Shift', 'Alt', 'Meta', 'Dead'].includes(e.key)) return;

      if (ctrl && ['b', 's', 'c', 'v', 'x', 'z', 'y', 'n', 'i', 'u', 'h', 'l', 'p', 'f1'].includes(e.key.toLowerCase())) {
        e.preventDefault();
      }
      if (['Tab', 'F2', 'F4', 'ArrowUp', 'ArrowDown', 'ArrowLeft', 'ArrowRight', 'Backspace'].includes(e.key)) {
        e.preventDefault();
      }

      if (this.externalKeyHandler) {
        const handled = this.externalKeyHandler({ key: e.key, ctrl, shift, alt });
        if (handled) return;
      }
      if (excelOpen) {
        this.excel.handleKeyInput({ key: e.key, ctrl, shift, alt });
      }
    });
  }
}
