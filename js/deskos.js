/**
 * deskos.js — Simulação de Sistema Operacional no PC (DeskOS)
 *
 * Área de trabalho limpa e responsiva (844×390 landscape):
 * - Apenas 2 ícones principais: Excel e Meus Arquivos (Explorador)
 * - Barra de tarefas inferior com botão Iniciar (Excel, Meus Arquivos, Levantar do PC),
 *   relógio/data ao vivo e utilitários rápidos (Pomodoro, Áudio, Caderno, Bloquinho)
 * - Explorador de Arquivos com 3 pastas simuladas:
 *   Exercícios do Curso/, Desafios Extras/ e Documentos/
 * - Criação, renomeação e exclusão de arquivos do usuário 100% pelo mini-teclado customizado (zero teclado nativo)
 */

const DESKOS_FOLDERS = [
  { id: 'Exercícios do Curso', icon: '📘', label: 'Exercícios do Curso' },
  { id: 'Desafios Extras', icon: '⭐', label: 'Desafios Extras' },
  { id: 'Documentos', icon: '📄', label: 'Documentos' }
];

export class DeskOSApp {
  constructor({ excel, audio, challenges, book, onOpenExcel, onStandUp, onStateChanged } = {}) {
    this.excel = excel;
    this.audio = audio;
    this.challenges = challenges;
    this.book = book;
    this.onOpenExcel = onOpenExcel;
    this.onStandUp = onStandUp;
    this.onStateChanged = onStateChanged;
    this.input = null;

    this.visible = false;
    this.explorerOpen = false;
    this.startMenuOpen = false;
    this.activeFolder = 'Desafios Extras';
    this.selectedFileKey = null;
    this.lastTapKey = null;
    this.lastTapTime = 0;
    this.clockTimer = null;

    // Estado do diálogo customizado (Renomear / Novo .xlsx sem teclado nativo)
    this.promptState = null;

    this.dom = {
      root: document.getElementById('deskos-view'),
      iconExcel: document.getElementById('deskos-icon-excel'),
      iconFiles: document.getElementById('deskos-icon-files'),
      explorer: document.getElementById('deskos-explorer'),
      explorerClose: document.getElementById('deskos-explorer-close'),
      folderList: document.getElementById('deskos-folder-list'),
      fileList: document.getElementById('deskos-file-list'),
      pathLabel: document.getElementById('deskos-path-label'),
      btnOpen: document.getElementById('deskos-btn-open'),
      btnNew: document.getElementById('deskos-btn-new'),
      btnRename: document.getElementById('deskos-btn-rename'),
      btnDelete: document.getElementById('deskos-btn-delete'),
      startBtn: document.getElementById('deskos-start-btn'),
      startMenu: document.getElementById('deskos-start-menu'),
      taskExcel: document.getElementById('deskos-task-excel'),
      taskFiles: document.getElementById('deskos-task-files'),
      clock: document.getElementById('deskos-clock'),
      date: document.getElementById('deskos-date'),
      toast: document.getElementById('deskos-toast'),
      challengePill: document.getElementById('deskos-challenge-pill'),
      // Modal customizado de texto (renomear / novo arquivo)
      promptModal: document.getElementById('deskos-prompt-modal'),
      promptTitle: document.getElementById('deskos-prompt-title'),
      promptLabel: document.getElementById('deskos-prompt-label'),
      promptValue: document.getElementById('deskos-prompt-value'),
      promptOk: document.getElementById('deskos-prompt-ok'),
      promptCancel: document.getElementById('deskos-prompt-cancel'),
      promptClose: document.getElementById('deskos-prompt-close')
    };

    this.toastTimer = null;
    this.bindEvents();
    this.updateClock();
  }

  attachInputOverlay(input) {
    this.input = input;
  }

  bindEvents() {
    // Ícones da Área de Trabalho
    this.dom.iconExcel?.addEventListener('click', () => {
      this.audio?.playClick();
      this.closeStartMenu();
      this.launchExcel();
    });

    this.dom.iconFiles?.addEventListener('click', () => {
      this.audio?.playClick();
      this.closeStartMenu();
      this.openExplorer();
    });

    // Barra de Tarefas — Botão Iniciar
    this.dom.startBtn?.addEventListener('click', (e) => {
      e.stopPropagation();
      this.audio?.playClick();
      this.toggleStartMenu();
    });

    // Opções do Menu Iniciar (apenas Excel, Meus Arquivos e Levantar do PC)
    document.getElementById('deskos-start-excel')?.addEventListener('click', () => {
      this.audio?.playClick();
      this.closeStartMenu();
      this.launchExcel();
    });

    document.getElementById('deskos-start-files')?.addEventListener('click', () => {
      this.audio?.playClick();
      this.closeStartMenu();
      this.openExplorer();
    });

    document.getElementById('deskos-start-standup')?.addEventListener('click', () => {
      this.audio?.playClick();
      this.closeStartMenu();
      this.closePrompt();
      this.onStandUp?.('deskos');
    });

    // Atalhos na barra de tarefas
    this.dom.taskExcel?.addEventListener('click', () => {
      this.audio?.playClick();
      this.closeStartMenu();
      this.launchExcel();
    });

    this.dom.taskFiles?.addEventListener('click', () => {
      this.audio?.playClick();
      this.closeStartMenu();
      if (this.explorerOpen) this.closeExplorer();
      else this.openExplorer();
    });

    document.getElementById('btn-deskos-book')?.addEventListener('click', () => {
      this.closeStartMenu();
      this.book?.open();
    });

    document.getElementById('btn-deskos-audio')?.addEventListener('click', (e) => {
      e.stopPropagation();
      this.audio?.playClick();
      this.closeStartMenu();
      document.getElementById('audio-popover')?.classList.toggle('hidden');
    });

    document.getElementById('btn-deskos-pomodoro')?.addEventListener('click', (e) => {
      e.stopPropagation();
      this.audio?.playClick();
      this.closeStartMenu();
      document.getElementById('pomodoro-popover')?.classList.toggle('hidden');
    });

    this.dom.challengePill?.addEventListener('click', () => {
      this.challenges?.openModal();
    });

    // Explorador de Arquivos
    this.dom.explorerClose?.addEventListener('click', () => {
      this.audio?.playClick();
      this.closeExplorer();
    });

    this.dom.btnOpen?.addEventListener('click', () => {
      if (!this.selectedFileKey) return;
      this.audio?.playClick();
      this.openFileInExcel(this.selectedFileKey);
    });

    this.dom.btnNew?.addEventListener('click', () => {
      this.audio?.playClick();
      this.openPrompt({
        title: 'Nova Pasta de Trabalho',
        label: 'Nome do novo arquivo (.xlsx) em Documentos:',
        initialValue: `Planilha_${Object.keys(this.excel?.files || {}).length + 1}`,
        onConfirm: (name) => {
          const createdKey = this.excel?.createNewWorkbookInDocumentos(name);
          if (createdKey) {
            this.activeFolder = 'Documentos';
            this.selectedFileKey = createdKey;
            this.renderExplorer();
            this.openFileInExcel(createdKey);
          }
        }
      });
    });

    this.dom.btnRename?.addEventListener('click', () => {
      if (!this.selectedFileKey) return;
      const meta = this.getSelectedFileMeta();
      if (!meta || meta.isSystem) {
        this.showToast('Arquivos de exercícios do curso são protegidos.');
        return;
      }
      this.audio?.playClick();
      this.openPrompt({
        title: 'Renomear Arquivo',
        label: 'Novo nome do arquivo (sem .xlsx):',
        initialValue: meta.key,
        onConfirm: (newName) => {
          const nextKey = this.excel?.renameUserFile(meta.key, newName);
          if (nextKey) {
            this.selectedFileKey = nextKey;
            this.renderExplorer();
            this.showToast(`Arquivo renomeado para ${nextKey}.xlsx`);
          }
        }
      });
    });

    this.dom.btnDelete?.addEventListener('click', () => {
      if (!this.selectedFileKey) return;
      const meta = this.getSelectedFileMeta();
      if (!meta || meta.isSystem) {
        this.showToast('Arquivos de exercícios do curso não podem ser excluídos.');
        return;
      }
      this.audio?.playClick();
      if (this.excel?.deleteUserFile(meta.key)) {
        this.selectedFileKey = null;
        this.renderExplorer();
        this.showToast(`"${meta.key}.xlsx" excluído de Documentos.`);
      }
    });

    // Modal customizado de texto do DeskOS (zero teclado nativo)
    this.dom.promptOk?.addEventListener('click', () => this.confirmPrompt());
    this.dom.promptCancel?.addEventListener('click', () => this.closePrompt());
    this.dom.promptClose?.addEventListener('click', () => this.closePrompt());

    // Fecha Menu Iniciar ao clicar no papel de parede
    this.dom.root?.addEventListener('click', (e) => {
      if (this.startMenuOpen && !e.target.closest('#deskos-start-menu') && !e.target.closest('#deskos-start-btn')) {
        this.closeStartMenu();
      }
    });
  }

  show({ openExplorer = false, folder = null } = {}) {
    this.visible = true;
    this.dom.root?.classList.remove('hidden');
    this.closeStartMenu();
    if (folder) this.activeFolder = folder;
    if (openExplorer) {
      this.openExplorer();
    } else {
      this.renderExplorer();
    }
    this.updateTaskbarIndicators();
    this.updateClock();
    clearInterval(this.clockTimer);
    this.clockTimer = setInterval(() => this.updateClock(), 1000);
    this.challenges?.renderPostit();
    this.onStateChanged?.('deskos');
  }

  hide() {
    this.visible = false;
    this.closeStartMenu();
    this.closePrompt();
    this.dom.root?.classList.add('hidden');
    clearInterval(this.clockTimer);
    this.clockTimer = null;
  }

  updateTaskbarIndicators() {
    if (this.dom.taskExcel) {
      const hasWb = Boolean(this.excel?.workbook);
      this.dom.taskExcel.classList.toggle('has-window', hasWb);
      this.dom.taskExcel.title = hasWb
        ? `Restaurar Excel (${this.excel.workbook.name}.xlsx)`
        : 'Abrir Excel Desktop PT-BR';
    }
    if (this.dom.taskFiles) {
      this.dom.taskFiles.classList.toggle('active', this.explorerOpen);
    }
  }

  updateClock() {
    const now = new Date();
    if (this.dom.clock) {
      const hh = String(now.getHours()).padStart(2, '0');
      const mm = String(now.getMinutes()).padStart(2, '0');
      this.dom.clock.textContent = `${hh}:${mm}`;
    }
    if (this.dom.date) {
      const dd = String(now.getDate()).padStart(2, '0');
      const mo = String(now.getMonth() + 1).padStart(2, '0');
      const yy = now.getFullYear();
      this.dom.date.textContent = `${dd}/${mo}/${yy}`;
    }
  }

  toggleStartMenu() {
    this.startMenuOpen = !this.startMenuOpen;
    this.dom.startMenu?.classList.toggle('hidden', !this.startMenuOpen);
    this.dom.startBtn?.setAttribute('aria-expanded', String(this.startMenuOpen));
  }

  closeStartMenu() {
    this.startMenuOpen = false;
    this.dom.startMenu?.classList.add('hidden');
    this.dom.startBtn?.setAttribute('aria-expanded', 'false');
  }

  openExplorer(folder = null) {
    if (folder) this.activeFolder = folder;
    this.explorerOpen = true;
    this.dom.explorer?.classList.remove('hidden');
    this.renderExplorer();
    this.updateTaskbarIndicators();
  }

  closeExplorer() {
    this.explorerOpen = false;
    this.dom.explorer?.classList.add('hidden');
    this.updateTaskbarIndicators();
  }

  launchExcel() {
    this.hide();
    this.onOpenExcel?.();
  }

  openFileInExcel(fileKey) {
    this.hide();
    this.onOpenExcel?.();
    this.excel?.openWorkbookByName(fileKey, true, 'deskos');
  }

  getSelectedFileMeta() {
    if (!this.selectedFileKey) return null;
    const all = this.excel?.listFilesForDeskOS?.() || [];
    return all.find((f) => f.key === this.selectedFileKey) || null;
  }

  renderExplorer() {
    if (!this.dom.folderList || !this.dom.fileList) return;
    const allFiles = this.excel?.listFilesForDeskOS?.() || [];

    // Sidebar de pastas
    this.dom.folderList.innerHTML = '';
    for (const folder of DESKOS_FOLDERS) {
      const count = allFiles.filter((f) => f.folder === folder.id).length;
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = `deskos-folder-btn ${this.activeFolder === folder.id ? 'active' : ''}`;
      btn.setAttribute('data-deskos-folder', folder.id);
      btn.innerHTML = `<span class="df-icon">${folder.icon}</span><span class="df-name">${folder.label}</span><span class="df-count">${count}</span>`;
      btn.addEventListener('click', () => {
        this.audio?.playClick();
        this.activeFolder = folder.id;
        this.selectedFileKey = null;
        this.renderExplorer();
      });
      this.dom.folderList.appendChild(btn);
    }

    if (this.dom.pathLabel) {
      this.dom.pathLabel.textContent = `Este Computador › ${this.activeFolder}`;
    }

    const folderFiles = allFiles.filter((f) => f.folder === this.activeFolder);
    this.dom.fileList.innerHTML = '';

    if (folderFiles.length === 0) {
      const empty = document.createElement('div');
      empty.className = 'deskos-empty-folder';
      empty.textContent = 'Nenhum arquivo nesta pasta ainda. Clique em "+ Novo .xlsx" para criar uma planilha.';
      this.dom.fileList.appendChild(empty);
    } else {
      for (const file of folderFiles) {
        const isSel = this.selectedFileKey === file.key;
        const row = document.createElement('button');
        row.type = 'button';
        row.className = `deskos-file-item ${isSel ? 'selected' : ''}`;
        row.setAttribute('data-deskos-file', file.key);
        row.innerHTML = `
          <span class="deskos-file-badge">X</span>
          <span class="deskos-file-info">
            <span class="deskos-file-name">${file.key}.xlsx</span>
            <span class="deskos-file-meta">${file.sheetsCount} aba(s) · ${file.isSystem ? 'Arquivo do Curso' : 'Arquivo do Usuário'}</span>
          </span>
        `;

        row.addEventListener('click', () => {
          this.audio?.playClick();
          const now = performance.now();
          if (this.lastTapKey === file.key && now - this.lastTapTime < 450) {
            this.lastTapKey = null;
            this.openFileInExcel(file.key);
            return;
          }
          this.lastTapKey = file.key;
          this.lastTapTime = now;
          this.selectedFileKey = file.key;
          this.renderExplorer();
        });

        row.addEventListener('dblclick', () => {
          this.audio?.playClick();
          this.openFileInExcel(file.key);
        });

        this.dom.fileList.appendChild(row);
      }
    }

    // Habilita/desabilita botões de ação conforme seleção
    const selMeta = this.getSelectedFileMeta();
    const canModify = Boolean(selMeta && !selMeta.isSystem);
    if (this.dom.btnOpen) this.dom.btnOpen.disabled = !selMeta;
    if (this.dom.btnRename) this.dom.btnRename.disabled = !canModify;
    if (this.dom.btnDelete) this.dom.btnDelete.disabled = !canModify;
  }

  /* ========================================================================
     DIÁLOGO CUSTOMIZADO (RENOMEAR / NOVO ARQUIVO VIA MINI-TECLADO PC)
     ======================================================================== */
  openPrompt({ title, label, initialValue = '', onConfirm }) {
    this.promptState = {
      value: String(initialValue),
      onConfirm
    };
    if (this.dom.promptTitle) this.dom.promptTitle.textContent = title;
    if (this.dom.promptLabel) this.dom.promptLabel.textContent = label;
    if (this.dom.promptValue) this.dom.promptValue.textContent = this.promptState.value;
    this.dom.promptModal?.classList.remove('hidden');
    this.input?.setExternalKeyHandler((ev) => this.handlePromptKey(ev));
    this.input?.showKeyboard();
  }

  closePrompt() {
    this.promptState = null;
    this.dom.promptModal?.classList.add('hidden');
    this.input?.setExternalKeyHandler(null);
    if (this.visible) {
      this.input?.hideKeyboard();
    }
  }

  confirmPrompt() {
    if (!this.promptState) return;
    const val = this.promptState.value.trim();
    const cb = this.promptState.onConfirm;
    this.closePrompt();
    if (val && typeof cb === 'function') {
      cb(val);
    }
  }

  handlePromptKey({ key }) {
    if (!this.promptState) return false;
    if (key === 'Escape') {
      this.closePrompt();
      return true;
    }
    if (key === 'Enter') {
      this.confirmPrompt();
      return true;
    }
    if (key === 'Backspace') {
      this.promptState.value = this.promptState.value.slice(0, -1);
    } else if (key === 'Delete') {
      this.promptState.value = '';
    } else if (key.length === 1 && this.promptState.value.length < 36) {
      this.promptState.value += key;
    }
    if (this.dom.promptValue) {
      this.dom.promptValue.textContent = this.promptState.value;
    }
    return true;
  }

  showToast(msg) {
    if (!this.dom.toast) return;
    this.dom.toast.textContent = msg;
    this.dom.toast.classList.remove('hidden');
    clearTimeout(this.toastTimer);
    this.toastTimer = setTimeout(() => this.dom.toast?.classList.add('hidden'), 2600);
  }
}
