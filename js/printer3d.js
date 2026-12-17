/**
 * printer3d.js (V7) — Impressora 3D Funcional & Folhas Impressas Interativas
 *
 * - Mesinha auxiliar + Impressora Multifuncional PBR ao lado da escrivaninha (X = 1.92, Z = -2.42)
 * - Recebe snapshots reais do Excel (planilha ou gráfico SVG) via "🖨️ Imprimir na Impressora 3D"
 * - Gera até 5 folhas físicas 3D com miniatura real (512×360 CanvasTexture) saindo da bandeja
 * - Cada folha é um item portátil (Inventory3DManager): pode ser pega, colocada em qualquer
 *   mesa/bancada, lida em tela cheia no modal #printed-sheet-modal ou descartada.
 */

import * as THREE from 'three';

const PRINTS_STORAGE_KEY = 'excelCozy3d_v7_prints';
const MAX_PRINTS = 5;

function createPrintedSheetCanvasTexture(doc) {
  const c = document.createElement('canvas');
  c.width = 512;
  c.height = 360;
  const ctx = c.getContext('2d');

  // Papel branco nítido com borda suave
  ctx.fillStyle = '#ffffff';
  ctx.fillRect(0, 0, 512, 360);
  ctx.strokeStyle = '#cbd5e1';
  ctx.lineWidth = 4;
  ctx.strokeRect(4, 4, 504, 352);

  // Cabeçalho verde Excel
  ctx.fillStyle = '#217346';
  ctx.fillRect(14, 14, 484, 34);
  ctx.fillStyle = '#ffffff';
  ctx.font = 'bold 16px sans-serif';
  ctx.textAlign = 'left';
  const hdr = `${doc.workbookName || 'Planilha'}.xlsx — ${doc.sheetName || 'Plan1'}`;
  ctx.fillText(hdr.slice(0, 44), 24, 36);

  ctx.font = '11px sans-serif';
  ctx.fillStyle = '#475569';
  ctx.fillText(`Impresso em ${doc.createdAt || ''} · ${doc.orientation === 'landscape' ? 'Paisagem' : 'Retrato'}`, 18, 64);

  if (doc.isChart) {
    // Miniatura de gráfico no papel 3D
    ctx.fillStyle = '#f8fafc';
    ctx.fillRect(18, 76, 476, 250);
    ctx.strokeStyle = '#e2e8f0';
    ctx.lineWidth = 2;
    ctx.strokeRect(18, 76, 476, 250);

    ctx.fillStyle = '#0f172a';
    ctx.font = 'bold 15px sans-serif';
    ctx.textAlign = 'center';
    ctx.fillText((doc.title || 'Gráfico Excel').slice(0, 40), 256, 102);

    if (doc.chartType === 'pie') {
      const colors = ['#4472c4', '#ed7d31', '#10b981', '#f59e0b', '#8b5cf6'];
      const fracs = [0.34, 0.24, 0.16, 0.14, 0.12];
      let ang = -Math.PI / 2;
      fracs.forEach((f, i) => {
        ctx.beginPath();
        ctx.moveTo(256, 215);
        ctx.arc(256, 215, 86, ang, ang + f * Math.PI * 2);
        ctx.closePath();
        ctx.fillStyle = colors[i];
        ctx.fill();
        ang += f * Math.PI * 2;
      });
    } else if (doc.chartType === 'line') {
      const pts = [285, 272, 240, 255, 224, 200, 218, 186, 174, 152, 140, 126];
      ctx.strokeStyle = '#2563eb';
      ctx.lineWidth = 4;
      ctx.beginPath();
      pts.forEach((y, i) => {
        const x = 52 + i * 37;
        if (i === 0) ctx.moveTo(x, y);
        else ctx.lineTo(x, y);
      });
      ctx.stroke();
    } else {
      const bars = [110, 165, 138, 92, 145, 104, 128, 156];
      bars.forEach((h, i) => {
        ctx.fillStyle = '#4472c4';
        ctx.fillRect(54 + i * 50, 300 - h, 30, h);
      });
    }
    ctx.strokeStyle = '#94a3b8';
    ctx.lineWidth = 2;
    ctx.beginPath();
    ctx.moveTo(42, 300);
    ctx.lineTo(470, 300);
    ctx.stroke();
  } else {
    // Miniatura real das primeiras linhas e colunas da planilha
    const rows = Array.isArray(doc.rowsSnapshot) ? doc.rowsSnapshot : [];
    const maxCols = Math.min(6, Math.max(3, ...rows.map((r) => r.length)));
    const startX = 18;
    const startY = 76;
    const colW = Math.floor(476 / maxCols);
    const rowH = 26;

    for (let r = 0; r < Math.min(10, rows.length); r++) {
      const y = startY + r * rowH;
      for (let c = 0; c < maxCols; c++) {
        const x = startX + c * colW;
        if (r === 0) {
          ctx.fillStyle = '#e2f2e9';
          ctx.fillRect(x, y, colW, rowH);
        } else if (r % 2 === 0) {
          ctx.fillStyle = '#f8fafc';
          ctx.fillRect(x, y, colW, rowH);
        }
        ctx.strokeStyle = '#cbd5e1';
        ctx.lineWidth = 1;
        ctx.strokeRect(x, y, colW, rowH);

        const val = String(rows[r]?.[c] ?? '');
        if (val) {
          ctx.fillStyle = r === 0 ? '#14532d' : '#1e293b';
          ctx.font = r === 0 ? 'bold 11px sans-serif' : '11px sans-serif';
          ctx.textAlign = 'left';
          ctx.fillText(val.slice(0, 12), x + 5, y + 17);
        }
      }
    }
  }

  ctx.fillStyle = '#94a3b8';
  ctx.font = '10px sans-serif';
  ctx.textAlign = 'right';
  ctx.fillText('Excel Cozy 3D · Documento Impresso', 494, 344);

  const tex = new THREE.CanvasTexture(c);
  tex.colorSpace = THREE.SRGBColorSpace;
  return tex;
}

export class Printer3DManager {
  constructor({ pbr, audio, inventory, onToast }) {
    this.pbr = pbr;
    this.audio = audio;
    this.inventory = inventory;
    this.onToast = onToast;

    this.docs = []; // lista de docs impressos (até 5)
    this.activeReaderDocId = null;
    this.printerLedMat = null;
    this.printLedTimer = 0;
    this.ejectAnims = []; // { mesh, startZ, targetZ, elapsed, duration }
    this.trayAnchor = { x: 1.92, y: 0.848, z: -2.18 };

    this.dom = {
      modal: document.getElementById('printed-sheet-modal'),
      title: document.getElementById('printed-sheet-title'),
      meta: document.getElementById('printed-sheet-meta'),
      paper: document.getElementById('printed-sheet-paper'),
      btnDiscard: document.getElementById('btn-discard-sheet')
    };

    this.bindModalEvents();
  }

  bindModalEvents() {
    document.querySelectorAll('[data-close-overlay="printed-sheet-modal"]').forEach((el) => {
      el.addEventListener('click', () => this.closeSheetReader());
    });
    this.dom.btnDiscard?.addEventListener('click', () => {
      if (!this.activeReaderDocId) return;
      this.discardSheet(this.activeReaderDocId);
    });
  }

  buildIntoBedroom(bedroomGroup, registerInteractable, addCollider, addPlaceSurface) {
    const woodMat = this.pbr.makeWood({ color: 0xa2744e, repeat: [1, 1], roughness: 0.62 });
    const lightWoodMat = this.pbr.makeWood({ color: 0xc99c72, repeat: [1, 1], roughness: 0.56 });
    const bodyMat = this.pbr.makeCeramic({ color: 0xf1f5f9, roughness: 0.24 });
    const darkMetal = this.pbr.makeMetal({ color: 0x1e293b, roughness: 0.34, metalness: 0.8 });

    const px = 1.92;
    const pz = -2.42;

    // 1) Mesinha auxiliar ao lado direito da escrivaninha
    const standGroup = new THREE.Group();
    const standTop = new THREE.Mesh(new THREE.BoxGeometry(0.68, 0.055, 0.64), lightWoodMat);
    standTop.position.set(px, 0.72, pz);
    standTop.castShadow = true;
    standTop.receiveShadow = true;
    standGroup.add(standTop);
    addPlaceSurface(standTop);

    // Prateleira inferior de resma de papel
    const lowerShelf = new THREE.Mesh(new THREE.BoxGeometry(0.6, 0.035, 0.54), woodMat);
    lowerShelf.position.set(px, 0.26, pz);
    standGroup.add(lowerShelf);

    const paperReam = new THREE.Mesh(
      new THREE.BoxGeometry(0.24, 0.075, 0.31),
      new THREE.MeshStandardMaterial({ color: 0xffffff, roughness: 0.85 })
    );
    paperReam.position.set(px, 0.315, pz);
    standGroup.add(paperReam);

    for (const [lx, lz] of [[px - 0.29, pz - 0.27], [px + 0.29, pz - 0.27], [px - 0.29, pz + 0.27], [px + 0.29, pz + 0.27]]) {
      const leg = new THREE.Mesh(new THREE.BoxGeometry(0.055, 0.7, 0.055), woodMat);
      leg.position.set(lx, 0.35, lz);
      leg.castShadow = true;
      standGroup.add(leg);
    }
    bedroomGroup.add(standGroup);
    addCollider(1.52, 2.32, -2.84, -2.0);

    // 2) Impressora Multifuncional PBR (X = 1.92, Y = 0.75, Z = -2.44)
    const printerGroup = new THREE.Group();
    printerGroup.position.set(px, 0.75, pz - 0.04);

    const base = new THREE.Mesh(new THREE.BoxGeometry(0.46, 0.16, 0.38), bodyMat);
    base.position.y = 0.08;
    base.castShadow = true;
    base.receiveShadow = true;
    printerGroup.add(base);

    const scannerLid = new THREE.Mesh(new THREE.BoxGeometry(0.44, 0.035, 0.35), darkMetal);
    scannerLid.position.set(0, 0.175, -0.01);
    scannerLid.castShadow = true;
    printerGroup.add(scannerLid);

    // Bandeja traseira com folhas em branco
    const backFlap = new THREE.Mesh(new THREE.BoxGeometry(0.28, 0.18, 0.02), darkMetal);
    backFlap.position.set(0, 0.23, -0.17);
    backFlap.rotation.x = -0.25;
    printerGroup.add(backFlap);

    const blankStack = new THREE.Mesh(
      new THREE.BoxGeometry(0.23, 0.15, 0.015),
      new THREE.MeshStandardMaterial({ color: 0xf8fafc, roughness: 0.85 })
    );
    blankStack.position.set(0, 0.22, -0.155);
    blankStack.rotation.x = -0.25;
    printerGroup.add(blankStack);

    // Bandeja frontal de saída
    const outTray = new THREE.Mesh(new THREE.BoxGeometry(0.3, 0.015, 0.2), darkMetal);
    outTray.position.set(0, 0.082, 0.26);
    printerGroup.add(outTray);

    // Painel frontal + LED indicador
    const panel = new THREE.Mesh(new THREE.BoxGeometry(0.14, 0.05, 0.018), darkMetal);
    panel.position.set(0.14, 0.125, 0.19);
    printerGroup.add(panel);

    this.printerLedMat = new THREE.MeshStandardMaterial({
      color: 0x22c55e,
      emissive: 0x22c55e,
      emissiveIntensity: 0.95
    });
    const led = new THREE.Mesh(new THREE.SphereGeometry(0.01, 8, 8), this.printerLedMat);
    led.position.set(0.18, 0.128, 0.202);
    printerGroup.add(led);

    bedroomGroup.add(printerGroup);
    registerInteractable(printerGroup, 'printer');

    this.restoreSavedDocs();
  }

  createSheetMesh(doc) {
    const group = new THREE.Group();
    const tex = createPrintedSheetCanvasTexture(doc);
    const paperMat = new THREE.MeshStandardMaterial({
      map: tex,
      roughness: 0.62,
      metalness: 0.02
    });
    const backMat = new THREE.MeshStandardMaterial({ color: 0xf8fafc, roughness: 0.85 });

    const paper = new THREE.Mesh(
      new THREE.BoxGeometry(0.26, 0.004, 0.2),
      [backMat, backMat, paperMat, backMat, backMat, backMat]
    );
    paper.position.y = 0.003;
    paper.castShadow = true;
    paper.receiveShadow = true;
    group.add(paper);

    // Hitbox levemente mais alta para mira super confortável no celular
    const hit = new THREE.Mesh(
      new THREE.BoxGeometry(0.28, 0.045, 0.22),
      new THREE.MeshBasicMaterial({ visible: false })
    );
    hit.position.y = 0.02;
    group.add(hit);

    return group;
  }

  printDocument(payload) {
    // Mantém até MAX_PRINTS (5) folhas impressas; remove a mais antiga se exceder
    while (this.docs.length >= MAX_PRINTS) {
      const oldest = this.docs.shift();
      if (oldest) {
        this.inventory.unregisterItem(oldest.id);
      }
    }

    const id = `printed_sheet_${Date.now()}_${Math.random().toString(36).slice(2, 5)}`;
    const now = new Date();
    const createdAt = `${now.toLocaleDateString('pt-BR')} ${String(now.getHours()).padStart(2, '0')}:${String(now.getMinutes()).padStart(2, '0')}`;

    const doc = {
      id,
      title: payload.title || `${payload.workbookName || 'Planilha'} · ${payload.sheetName || 'Plan1'}`,
      workbookName: payload.workbookName || 'Planilha',
      sheetName: payload.sheetName || 'Plan1',
      orientation: payload.orientation || 'landscape',
      isChart: Boolean(payload.isChart),
      chartType: payload.chartType || 'column',
      rowsSnapshot: payload.rowsSnapshot || [],
      previewHtml: payload.previewHtml || '',
      createdAt
    };

    this.docs.push(doc);
    this.saveDocs();

    const stackOffset = (this.docs.length - 1) * 0.006;
    const spawnPos = {
      x: this.trayAnchor.x,
      y: this.trayAnchor.y + stackOffset,
      z: this.trayAnchor.z + 0.04
    };

    const mesh = this.createSheetMesh(doc);
    const item = this.inventory.registerPortableItem({
      id: doc.id,
      name: `Folha: ${doc.sheetName}`,
      icon: '📄',
      category: 'sheet',
      mesh,
      room: 'bedroom',
      pos: spawnPos,
      rotY: 0,
      bottomOffset: 0.003,
      heldScale: 0.9,
      heldOffset: [-0.02, -0.02, 0.04],
      ghostSize: [0.26, 0.03, 0.2],
      useLabel: '📄 Ler',
      onInspect: () => this.openSheetReader(doc.id)
    });

    this.inventory.attachMeshToRoom(item, 'bedroom', { ...spawnPos, z: spawnPos.z - 0.16 }, 0);
    this.ejectAnims.push({
      mesh,
      startZ: spawnPos.z - 0.16,
      targetZ: spawnPos.z,
      elapsed: 0,
      duration: 0.65
    });
    this.printLedTimer = 2.4;
    this.audio?.playPrinterJob();
    this.inventory.saveState();
    return doc;
  }

  getDoc(id) {
    return this.docs.find((d) => d.id === id) || null;
  }

  handlePrinterInteract() {
    if (this.docs.length === 0) {
      this.audio?.playClick();
      this.onToast?.('🖨️ Impressora 3D pronta! No Excel, use Arquivo → Imprimir → "Imprimir na Impressora 3D".');
      return;
    }
    const latest = this.docs[this.docs.length - 1];
    this.openSheetReader(latest.id);
  }

  openSheetReader(docId) {
    const doc = this.getDoc(docId);
    if (!doc) return;
    this.activeReaderDocId = doc.id;
    this.audio?.playPageFlip();

    if (this.dom.title) {
      this.dom.title.textContent = `📄 ${doc.workbookName}.xlsx — ${doc.sheetName}`;
    }
    if (this.dom.meta) {
      this.dom.meta.textContent = `Impresso em ${doc.createdAt} · ${doc.orientation === 'landscape' ? 'Paisagem' : 'Retrato'}`;
    }
    if (this.dom.paper) {
      this.dom.paper.classList.toggle('is-landscape', doc.orientation === 'landscape');
      this.dom.paper.classList.toggle('is-portrait', doc.orientation !== 'landscape');
      this.dom.paper.innerHTML = doc.previewHtml || `<p style="padding:12px;">${doc.title}</p>`;
    }
    this.dom.modal?.classList.remove('hidden');
  }

  closeSheetReader() {
    this.audio?.playClick();
    this.activeReaderDocId = null;
    this.dom.modal?.classList.add('hidden');
  }

  discardSheet(docId) {
    const idx = this.docs.findIndex((d) => d.id === docId);
    if (idx >= 0) this.docs.splice(idx, 1);
    this.inventory.unregisterItem(docId);
    this.saveDocs();
    this.closeSheetReader();
    this.onToast?.('🗑️ Folha impressa descartada.');
  }

  animate(dt) {
    if (this.printLedTimer > 0) {
      this.printLedTimer = Math.max(0, this.printLedTimer - dt);
      const blink = Math.sin(performance.now() * 0.025) > 0;
      if (this.printerLedMat) {
        const col = this.printLedTimer > 0 ? (blink ? 0x38bdf8 : 0x0ea5e9) : 0x22c55e;
        this.printerLedMat.color.setHex(col);
        this.printerLedMat.emissive.setHex(col);
        this.printerLedMat.emissiveIntensity = this.printLedTimer > 0 ? 1.5 : 0.9;
      }
    }

    for (let i = this.ejectAnims.length - 1; i >= 0; i--) {
      const a = this.ejectAnims[i];
      a.elapsed = Math.min(a.duration, a.elapsed + dt);
      const t = 1 - Math.pow(1 - a.elapsed / a.duration, 3);
      a.mesh.position.z = a.startZ + (a.targetZ - a.startZ) * t;
      if (a.elapsed >= a.duration) {
        this.ejectAnims.splice(i, 1);
        this.inventory.saveState();
      }
    }
  }

  saveDocs() {
    try {
      localStorage.setItem(PRINTS_STORAGE_KEY, JSON.stringify(this.docs));
    } catch {
      // ignora
    }
  }

  restoreSavedDocs() {
    try {
      const raw = localStorage.getItem(PRINTS_STORAGE_KEY);
      if (!raw) return;
      const list = JSON.parse(raw);
      if (!Array.isArray(list)) return;

      this.docs = list.slice(-MAX_PRINTS);
      this.docs.forEach((doc, idx) => {
        const spawnPos = {
          x: this.trayAnchor.x,
          y: this.trayAnchor.y + idx * 0.006,
          z: this.trayAnchor.z + 0.04
        };
        const mesh = this.createSheetMesh(doc);
        const item = this.inventory.registerPortableItem({
          id: doc.id,
          name: `Folha: ${doc.sheetName}`,
          icon: '📄',
          category: 'sheet',
          mesh,
          room: 'bedroom',
          pos: spawnPos,
          rotY: 0,
          bottomOffset: 0.003,
          heldScale: 0.9,
          heldOffset: [-0.02, -0.02, 0.04],
          ghostSize: [0.26, 0.03, 0.2],
          useLabel: '📄 Ler',
          onInspect: () => this.openSheetReader(doc.id)
        });
        this.inventory.attachMeshToRoom(item, 'bedroom', spawnPos, 0);
      });
    } catch {
      this.docs = [];
    }
  }
}
