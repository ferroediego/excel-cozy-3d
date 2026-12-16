/**
 * trophies3d.js (V6) — Estante de Troféus 3D, Quadro de Certificado na Parede & Galeria Personalizável
 *
 * Conecta diretamente ao objeto `achievements` salvo pela V5 em localStorage:
 *  - mod1_2          -> Troféu Bronze (Módulos 1–2)
 *  - mod3            -> Troféu Prata (Módulo 3)
 *  - official_course -> Certificado Emoldurado na Parede 3D + Tela Cheia
 *  - formula_master  -> Troféu Esmeralda Excel (Desafios 10–12)
 *  - excel_master    -> Troféu Ouro Supremo (Todos os 15 Desafios)
 */

import * as THREE from 'three';
import { ACHIEVEMENTS_DEF, CHALLENGES_DEF } from './challenges.js';

const STUDENT_NAME_KEY = 'excelCozy3d_student_name_v6';
const DEFAULT_STUDENT_NAME = 'Estudante Excel Master';

export class TrophyShelf3D {
  constructor({ pbr, audio, challenges, input = null }) {
    this.pbr = pbr;
    this.audio = audio;
    this.challenges = challenges;
    this.input = input;

    this.studentName = this.loadStudentName();
    this.trophySlots = {}; // id -> { group, unlockedMeshes, lockedMeshes, spinner }
    this.certCanvas = null;
    this.certCtx = null;
    this.certTexture = null;
    this.certFrameMat = null;
    this.editingName = false;
    this.nameBuffer = this.studentName;

    this.dom = {
      modal: document.getElementById('trophies-modal'),
      progressBar: document.getElementById('trophies-progress-fill'),
      progressText: document.getElementById('trophies-progress-text'),
      grid: document.getElementById('trophies-grid'),
      certStage: document.getElementById('cert-fullscreen-stage'),
      certNameDisplay: document.getElementById('cert-student-name'),
      certDateDisplay: document.getElementById('cert-issue-date'),
      certStatusBadge: document.getElementById('cert-status-badge'),
      certLockOverlay: document.getElementById('cert-lock-overlay'),
      btnShowCert: document.getElementById('btn-view-certificate'),
      btnBackGallery: document.getElementById('btn-cert-back'),
      btnEditName: document.getElementById('btn-edit-cert-name'),
      nameEditorRow: document.getElementById('cert-name-editor-row'),
      nameFieldVal: document.getElementById('cert-name-field-val'),
      btnSaveName: document.getElementById('btn-save-cert-name'),
      btnCancelName: document.getElementById('btn-cancel-cert-name'),
      galleryBody: document.getElementById('trophies-gallery-body')
    };

    this.bindModalEvents();
  }

  attachInputOverlay(input) {
    this.input = input;
  }

  loadStudentName() {
    try {
      const saved = localStorage.getItem(STUDENT_NAME_KEY);
      return saved && saved.trim() ? saved.trim() : DEFAULT_STUDENT_NAME;
    } catch {
      return DEFAULT_STUDENT_NAME;
    }
  }

  saveStudentName(name) {
    const clean = String(name ?? '').trim() || DEFAULT_STUDENT_NAME;
    this.studentName = clean;
    try {
      localStorage.setItem(STUDENT_NAME_KEY, clean);
    } catch {
      // ignora
    }
    this.redrawWallCertificate();
    this.renderModal();
  }

  /* ========================================================================
     CONSTRUÇÃO 3D DA ESTANTE DE TROFÉUS + QUADRO DE CERTIFICADO NA PAREDE
     ======================================================================== */
  buildIntoGroup(parentGroup, registerInteractable, addCollider) {
    const shelfGroup = new THREE.Group();
    const woodDark = this.pbr.makeWood({ color: 0x9b6d49, repeat: [1, 2], roughness: 0.62 });
    const woodBack = this.pbr.makeWood({ color: 0x6f4a2e, repeat: [1, 2], roughness: 0.78 });

    // Corpo estrutural com nichos e laterais chanfradas (X = 3.36, Z = 0.25)
    const sx = 3.38;
    const sz = 0.25;
    const wDepth = 0.44;
    const wSpan = 1.48;

    const backPanel = new THREE.Mesh(new THREE.BoxGeometry(0.04, 2.08, wSpan), woodBack);
    backPanel.position.set(sx + wDepth / 2 - 0.02, 1.04, sz);
    backPanel.receiveShadow = true;
    shelfGroup.add(backPanel);

    // Laterais esquerda e direita
    for (const side of [-wSpan / 2 + 0.03, wSpan / 2 - 0.03]) {
      const plank = new THREE.Mesh(new THREE.BoxGeometry(wDepth, 2.08, 0.06), woodDark);
      plank.position.set(sx, 1.04, sz + side);
      plank.castShadow = true;
      plank.receiveShadow = true;
      shelfGroup.add(plank);
    }

    // 5 prateleiras horizontais (base + 3 intermediárias + topo)
    const shelfYs = [0.05, 0.56, 1.06, 1.56, 2.04];
    for (const sy of shelfYs) {
      const board = new THREE.Mesh(new THREE.BoxGeometry(wDepth + 0.02, 0.045, wSpan + 0.02), woodDark);
      board.position.set(sx - 0.01, sy, sz);
      board.castShadow = true;
      board.receiveShadow = true;
      shelfGroup.add(board);
    }

    // Livros coloridos na prateleira inferior (Y = 0.58)
    const bookColors = [0x217346, 0x2563eb, 0xd97706, 0xbe123c, 0x7c3aed, 0x0f766e, 0x1e40af];
    for (let b = 0; b < 7; b++) {
      const bh = 0.24 + (b % 3) * 0.045;
      const book = new THREE.Mesh(
        new THREE.BoxGeometry(0.22, bh, 0.075),
        this.pbr.makeFabric({ color: bookColors[b], repeat: [1, 1], roughness: 0.78 })
      );
      book.position.set(sx - 0.03, 0.585 + bh / 2, sz - 0.52 + b * 0.13);
      book.rotation.x = b === 6 ? 0.14 : 0;
      book.castShadow = true;
      shelfGroup.add(book);
    }

    // Plantinha detalhada no topo da estante (Y = 2.06)
    const pot = new THREE.Mesh(
      new THREE.CylinderGeometry(0.11, 0.08, 0.16, 14),
      this.pbr.makeCeramic({ color: 0xd97757, roughness: 0.32 })
    );
    pot.position.set(sx - 0.02, 2.14, sz + 0.44);
    pot.castShadow = true;
    shelfGroup.add(pot);

    const leafMat = new THREE.MeshStandardMaterial({ color: 0x2e8b57, roughness: 0.62, metalness: 0.04 });
    for (let i = 0; i < 7; i++) {
      const ang = (i / 7) * Math.PI * 2;
      const leaf = new THREE.Mesh(new THREE.ConeGeometry(0.065, 0.24, 6), leafMat);
      leaf.position.set(sx - 0.02 + Math.cos(ang) * 0.07, 2.28 + (i % 2) * 0.04, sz + 0.44 + Math.sin(ang) * 0.07);
      leaf.rotation.z = Math.cos(ang) * 0.52;
      leaf.rotation.x = Math.sin(ang) * 0.52;
      leaf.castShadow = true;
      shelfGroup.add(leaf);
    }

    // 4 Nichos de Troféus PBR (prateleiras Y = 1.085 e Y = 1.585)
    this.buildTrophySlot(shelfGroup, 'mod1_2', { x: sx - 0.04, y: 1.085, z: sz - 0.34 }, 'bronze');
    this.buildTrophySlot(shelfGroup, 'mod3', { x: sx - 0.04, y: 1.085, z: sz + 0.34 }, 'silver');
    this.buildTrophySlot(shelfGroup, 'formula_master', { x: sx - 0.04, y: 1.585, z: sz - 0.34 }, 'emerald');
    this.buildTrophySlot(shelfGroup, 'excel_master', { x: sx - 0.04, y: 1.585, z: sz + 0.34 }, 'gold');

    // Hitbox invisível ampla para facilitar o raycast da Estante de Troféus
    const shelfHit = new THREE.Mesh(
      new THREE.BoxGeometry(0.55, 2.15, 1.55),
      new THREE.MeshBasicMaterial({ visible: false })
    );
    shelfHit.position.set(sx, 1.08, sz);
    shelfGroup.add(shelfHit);

    parentGroup.add(shelfGroup);
    registerInteractable(shelfGroup, 'trophies');
    addCollider(3.05, 3.7, -0.55, 1.05);

    // Quadro de Certificado Emoldurado na Parede Direita (X = 3.66, Y = 1.84, Z = -1.25)
    this.buildWallCertificate(parentGroup, registerInteractable);

    this.syncFromAchievements();
  }

  buildTrophySlot(parent, achId, pos, style) {
    const slot = new THREE.Group();
    slot.position.set(pos.x, pos.y, pos.z);

    // Pedestal escuro fixo (sempre visível)
    const baseMat = this.pbr.makeMetal({ color: 0x1e293b, roughness: 0.38, metalness: 0.65 });
    const pedestal = new THREE.Mesh(new THREE.CylinderGeometry(0.11, 0.13, 0.05, 16), baseMat);
    pedestal.position.y = 0.025;
    pedestal.castShadow = true;
    slot.add(pedestal);

    // Silhueta translúcida quando bloqueado
    const ghostMat = new THREE.MeshStandardMaterial({
      color: 0x94a3b8,
      transparent: true,
      opacity: 0.22,
      roughness: 0.5,
      metalness: 0.2
    });
    const ghostGroup = new THREE.Group();
    const gStem = new THREE.Mesh(new THREE.CylinderGeometry(0.03, 0.045, 0.14, 12), ghostMat);
    gStem.position.y = 0.12;
    const gCup = new THREE.Mesh(new THREE.CylinderGeometry(0.09, 0.04, 0.14, 14), ghostMat);
    gCup.position.y = 0.25;
    ghostGroup.add(gStem, gCup);
    slot.add(ghostGroup);

    // Troféu PBR brilhante quando desbloqueado
    const realGroup = new THREE.Group();
    let spinner = null;

    if (style === 'emerald') {
      // Troféu Esmeralda Excel — Prisma Cristal PhysicalMaterial!
      const crystalMat = new THREE.MeshPhysicalMaterial({
        color: 0x10b981,
        emissive: 0x065f46,
        emissiveIntensity: 0.45,
        roughness: 0.08,
        metalness: 0.15,
        clearcoat: 1.0,
        clearcoatRoughness: 0.06,
        envMapIntensity: 1.3
      });
      const collar = new THREE.Mesh(
        new THREE.CylinderGeometry(0.055, 0.075, 0.08, 12),
        this.pbr.makeMetal({ color: 0xd1fae5, roughness: 0.22, metalness: 0.9 })
      );
      collar.position.y = 0.09;
      const gem = new THREE.Mesh(new THREE.OctahedronGeometry(0.11, 0), crystalMat);
      gem.position.y = 0.24;
      gem.scale.set(0.85, 1.25, 0.85);
      gem.castShadow = true;
      realGroup.add(collar, gem);
      spinner = gem;
    } else {
      const palette = {
        bronze: { color: 0xcd7f32, emissive: 0x451a03, rough: 0.32, metal: 0.88 },
        silver: { color: 0xe2e8f0, emissive: 0x1e293b, rough: 0.22, metal: 0.94 },
        gold: { color: 0xfbbf24, emissive: 0x78350f, rough: 0.18, metal: 0.96 }
      }[style];

      const mat = this.pbr.makeMetal({
        color: palette.color,
        roughness: palette.rough,
        metalness: palette.metal,
        envMapIntensity: 1.35
      });
      mat.emissive = new THREE.Color(palette.emissive);
      mat.emissiveIntensity = style === 'gold' ? 0.35 : 0.15;

      const stem = new THREE.Mesh(new THREE.CylinderGeometry(0.024, 0.05, 0.12, 14), mat);
      stem.position.y = 0.11;
      const cup = new THREE.Mesh(new THREE.CylinderGeometry(0.095, 0.042, 0.15, 16), mat);
      cup.position.y = 0.23;
      cup.castShadow = true;
      realGroup.add(stem, cup);

      // Alças laterais da taça
      for (const s of [-1, 1]) {
        const handle = new THREE.Mesh(new THREE.TorusGeometry(0.048, 0.011, 8, 14), mat);
        handle.position.set(0, 0.235, s * 0.092);
        handle.rotation.y = Math.PI / 2;
        realGroup.add(handle);
      }

      if (style === 'gold') {
        // Estrela/Coroa no topo do Troféu Ouro Supremo
        const crown = new THREE.Mesh(new THREE.OctahedronGeometry(0.055, 0), mat);
        crown.position.y = 0.355;
        realGroup.add(crown);
        spinner = crown;
      }
    }

    realGroup.visible = false;
    slot.add(realGroup);
    parent.add(slot);

    this.trophySlots[achId] = { group: slot, realGroup, ghostGroup, spinner };
  }

  buildWallCertificate(parentGroup, registerInteractable) {
    const certGroup = new THREE.Group();
    certGroup.position.set(3.65, 1.84, -1.25);
    certGroup.rotation.y = -Math.PI / 2;

    this.certCanvas = document.createElement('canvas');
    this.certCanvas.width = 512;
    this.certCanvas.height = 360;
    this.certCtx = this.certCanvas.getContext('2d');
    this.certTexture = new THREE.CanvasTexture(this.certCanvas);
    this.certTexture.colorSpace = THREE.SRGBColorSpace;

    this.certFrameMat = this.pbr.makeMetal({ color: 0x64748b, roughness: 0.35, metalness: 0.8 });
    const frame = new THREE.Mesh(new THREE.BoxGeometry(0.92, 0.66, 0.04), this.certFrameMat);
    frame.castShadow = true;
    certGroup.add(frame);

    const paper = new THREE.Mesh(
      new THREE.PlaneGeometry(0.82, 0.56),
      new THREE.MeshStandardMaterial({ map: this.certTexture, roughness: 0.42, metalness: 0.05 })
    );
    paper.position.z = 0.022;
    certGroup.add(paper);

    parentGroup.add(certGroup);
    registerInteractable(certGroup, 'trophies');
  }

  isCertificateUnlocked() {
    return Boolean(this.challenges?.state?.achievements?.official_course?.unlocked);
  }

  redrawWallCertificate() {
    const ctx = this.certCtx;
    if (!ctx) return;
    const unlocked = this.isCertificateUnlocked();

    if (this.certFrameMat) {
      this.certFrameMat.color.setHex(unlocked ? 0xd97706 : 0x64748b);
      this.certFrameMat.emissive = new THREE.Color(unlocked ? 0x78350f : 0x000000);
      this.certFrameMat.emissiveIntensity = unlocked ? 0.25 : 0;
    }

    if (!unlocked) {
      ctx.fillStyle = '#e2e8f0';
      ctx.fillRect(0, 0, 512, 360);
      ctx.strokeStyle = '#94a3b8';
      ctx.lineWidth = 8;
      ctx.setLineDash([12, 8]);
      ctx.strokeRect(20, 20, 472, 320);
      ctx.setLineDash([]);

      ctx.fillStyle = '#475569';
      ctx.textAlign = 'center';
      ctx.font = 'bold 26px sans-serif';
      ctx.fillText('🎓 CERTIFICADO BLOQUEADO', 256, 155);
      ctx.font = '18px sans-serif';
      ctx.fillText('Conclua os Desafios 1 a 9 (Módulos 1–5)', 256, 198);
      ctx.fillText('para emoldurar seu Certificado Oficial!', 256, 226);
    } else {
      const grad = ctx.createLinearGradient(0, 0, 512, 360);
      grad.addColorStop(0, '#fffdf5');
      grad.addColorStop(1, '#fef3c7');
      ctx.fillStyle = grad;
      ctx.fillRect(0, 0, 512, 360);

      ctx.strokeStyle = '#b45309';
      ctx.lineWidth = 10;
      ctx.strokeRect(16, 16, 480, 328);
      ctx.strokeStyle = '#217346';
      ctx.lineWidth = 3;
      ctx.strokeRect(28, 28, 456, 304);

      ctx.textAlign = 'center';
      ctx.fillStyle = '#217346';
      ctx.font = 'bold 18px sans-serif';
      ctx.fillText('EXCEL COZY 3D · CURSO OFICIAL PT-BR', 256, 72);

      ctx.fillStyle = '#78350f';
      ctx.font = 'bold 30px serif';
      ctx.fillText('CERTIFICADO DE CONCLUSÃO', 256, 118);

      ctx.fillStyle = '#334155';
      ctx.font = '16px sans-serif';
      ctx.fillText('Certificamos com distinção que', 256, 156);

      ctx.fillStyle = '#0f172a';
      ctx.font = 'bold 30px serif';
      ctx.fillText(this.studentName.slice(0, 28), 256, 206);

      ctx.strokeStyle = '#d97706';
      ctx.lineWidth = 2;
      ctx.beginPath();
      ctx.moveTo(96, 218);
      ctx.lineTo(416, 218);
      ctx.stroke();

      ctx.fillStyle = '#334155';
      ctx.font = '15px sans-serif';
      ctx.fillText('concluiu os Módulos 1 a 5 de Excel Desktop PT-BR', 256, 250);
      ctx.fillText('com 100% de prática aplicada em planilhas reais.', 256, 274);

      // Selo dourado
      ctx.fillStyle = '#f59e0b';
      ctx.beginPath();
      ctx.arc(426, 294, 28, 0, Math.PI * 2);
      ctx.fill();
      ctx.fillStyle = '#ffffff';
      ctx.font = 'bold 20px sans-serif';
      ctx.fillText('★', 426, 301);
    }

    this.certTexture.needsUpdate = true;
  }

  syncFromAchievements(achievementsMap = null) {
    const map = achievementsMap || this.challenges?.state?.achievements || {};
    for (const [achId, slot] of Object.entries(this.trophySlots)) {
      const unlocked = Boolean(map[achId]?.unlocked);
      slot.realGroup.visible = unlocked;
      slot.ghostGroup.visible = !unlocked;
    }
    this.redrawWallCertificate();
  }

  animate(dt) {
    for (const slot of Object.values(this.trophySlots)) {
      if (slot.realGroup.visible && slot.spinner) {
        slot.spinner.rotation.y += dt * 1.1;
      }
    }
  }

  /* ========================================================================
     MODAL GALERIA DE CONQUISTAS & CERTIFICADO EM TELA CHEIA
     ======================================================================== */
  bindModalEvents() {
    document.getElementById('btn-hud-trophies')?.addEventListener('click', () => this.openModal());

    document.querySelectorAll('[data-close-overlay="trophies-modal"]').forEach((el) => {
      el.addEventListener('click', () => this.closeModal());
    });

    this.dom.btnShowCert?.addEventListener('click', () => {
      this.audio?.playClick();
      this.showCertificateView(true);
    });

    this.dom.btnBackGallery?.addEventListener('click', () => {
      this.audio?.playClick();
      this.stopEditingName();
      this.showCertificateView(false);
    });

    this.dom.btnEditName?.addEventListener('click', () => {
      this.audio?.playClick();
      this.startEditingName();
    });

    this.dom.btnSaveName?.addEventListener('click', () => {
      this.audio?.playClick();
      this.confirmNameEdit();
    });

    this.dom.btnCancelName?.addEventListener('click', () => {
      this.audio?.playClick();
      this.stopEditingName();
    });
  }

  openModal() {
    this.audio?.playPageFlip();
    this.syncFromAchievements();
    this.showCertificateView(false);
    this.renderModal();
    this.dom.modal?.classList.remove('hidden');
  }

  closeModal() {
    this.audio?.playClick();
    this.stopEditingName();
    this.dom.modal?.classList.add('hidden');
  }

  showCertificateView(showCert) {
    this.dom.galleryBody?.classList.toggle('hidden', showCert);
    this.dom.certStage?.classList.toggle('hidden', !showCert);
    this.renderCertificateCard();
  }

  renderModal() {
    const completed = this.challenges?.state?.completedChallenges || {};
    const achMap = this.challenges?.state?.achievements || {};
    const doneCount = CHALLENGES_DEF.filter((c) => Boolean(completed[c.id])).length;
    const totalCount = CHALLENGES_DEF.length;
    const pct = Math.round((doneCount / totalCount) * 100);

    if (this.dom.progressText) {
      this.dom.progressText.textContent = `${doneCount} de ${totalCount} desafios concluídos (${pct}%)`;
    }
    if (this.dom.progressBar) {
      this.dom.progressBar.style.width = `${pct}%`;
    }

    if (this.dom.grid) {
      this.dom.grid.innerHTML = '';
      for (const ach of ACHIEVEMENTS_DEF) {
        const st = achMap[ach.id] || { unlocked: false, unlockedAt: null };
        const dateStr = st.unlockedAt
          ? new Date(st.unlockedAt).toLocaleDateString('pt-BR')
          : 'Bloqueada';
        const card = document.createElement('div');
        card.className = `trophy-card ${st.unlocked ? 'unlocked' : 'locked'}`;
        card.setAttribute('data-trophy-id', ach.id);
        card.innerHTML = `
          <div class="trophy-card-icon">${st.unlocked ? ach.icon : '🔒'}</div>
          <div class="trophy-card-copy">
            <strong>${ach.title}</strong>
            <span>${ach.desc}</span>
            <small>${st.unlocked ? `✓ Desbloqueada em ${dateStr}` : 'Silhueta na Estante 3D'}</small>
          </div>
        `;
        this.dom.grid.appendChild(card);
      }
    }

    this.renderCertificateCard();
  }

  renderCertificateCard() {
    const unlocked = this.isCertificateUnlocked();
    const st = this.challenges?.state?.achievements?.official_course;
    if (this.dom.certNameDisplay) {
      this.dom.certNameDisplay.textContent = this.studentName;
    }
    if (this.dom.certDateDisplay) {
      const dt = st?.unlockedAt ? new Date(st.unlockedAt) : new Date();
      this.dom.certDateDisplay.textContent = dt.toLocaleDateString('pt-BR');
    }
    if (this.dom.certStatusBadge) {
      this.dom.certStatusBadge.textContent = unlocked ? '✓ Certificado Oficial Desbloqueado' : '🔒 Prévia — Conclua Desafios 1 a 9';
      this.dom.certStatusBadge.classList.toggle('unlocked', unlocked);
    }
    this.dom.certLockOverlay?.classList.toggle('hidden', unlocked);
  }

  startEditingName() {
    this.editingName = true;
    this.nameBuffer = this.studentName;
    this.dom.nameEditorRow?.classList.remove('hidden');
    if (this.dom.nameFieldVal) this.dom.nameFieldVal.textContent = this.nameBuffer;
    this.input?.setExternalKeyHandler((ev) => this.handleNameKey(ev));
    this.input?.showKeyboard();
  }

  stopEditingName() {
    if (!this.editingName) return;
    this.editingName = false;
    this.dom.nameEditorRow?.classList.add('hidden');
    this.input?.setExternalKeyHandler(null);
    this.input?.hideKeyboard();
  }

  confirmNameEdit() {
    const val = this.nameBuffer.trim() || DEFAULT_STUDENT_NAME;
    this.stopEditingName();
    this.saveStudentName(val);
  }

  handleNameKey({ key }) {
    if (!this.editingName) return false;
    if (key === 'Escape') {
      this.stopEditingName();
      return true;
    }
    if (key === 'Enter') {
      this.confirmNameEdit();
      return true;
    }
    if (key === 'Backspace') {
      this.nameBuffer = this.nameBuffer.slice(0, -1);
    } else if (key === 'Delete') {
      this.nameBuffer = '';
    } else if (key.length === 1 && this.nameBuffer.length < 32) {
      this.nameBuffer += key;
    }
    if (this.dom.nameFieldVal) {
      this.dom.nameFieldVal.textContent = this.nameBuffer;
    }
    return true;
  }
}
