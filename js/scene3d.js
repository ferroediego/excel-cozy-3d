/**
 * scene3d.js (V6) — Quarto 3D PBR Cozy + Estante de Troféus 3D + Quarto Vivo + Sala e Cozinha
 *
 * Novidades V6:
 * - Materiais PBR reais (Albedo + Normal + Roughness 512×512 PNG offline) + PMREMGenerator Dia/Noite
 * - Seletor de Qualidade Gráfica em 3 níveis (Econômico / Alto / Ultra) + contador opcional de FPS
 * - Estante de Troféus 3D + Quadro de Certificado personalizável sincronizados com as 5 conquistas V5
 * - Quarto Vivo: Caixa de Som clicável (BGM), Relógio de Parede 3D funcional, PC com ventoinha/LED,
 *   Suporte com Fone de Ouvido, livros empilhados e pôsteres 512×640 nítidos
 * - Transição segura com fade (350ms) para Sala de Estar + Cozinha Integrada mantendo apenas 1 cômodo na GPU
 * - Regressão zero no DeskOS, Excel Desktop, 15 Desafios, Pomodoro, Clima e pausa total do WebGL no PC
 */

import * as THREE from 'three';
import { CozyAudioManager } from './audio.js';
import { FirstPersonControls3D } from './controls3d.js?v=71';
import { ShortcutsBook } from './shortcuts-book.js';
import { ChallengesManager } from './challenges.js';
import { ExcelDesktopApp } from './excel-app.js';
import { DeskOSApp } from './deskos.js';
import { InputOverlay } from './input-overlay.js';
import { PBRTextureLibrary } from './textures-pbr.js?v=71';
import { TrophyShelf3D } from './trophies3d.js?v=71';
import { LivingKitchenRoom } from './rooms/living-kitchen.js?v=71';
import { Inventory3DManager } from './inventory3d.js?v=71';
import { Printer3DManager } from './printer3d.js';
import { evaluateCell, formatPtBrNumber, parsePtBrNumber } from './formula-engine.js';

const ECO_STORAGE_KEY = 'excelCozy3d_eco_v2';
const QUALITY_STORAGE_KEY = 'excelCozy3d_quality_v6';
const FPS_STORAGE_KEY = 'excelCozy3d_fps_v6';

const QUALITY_CONFIG = {
  eco: {
    label: 'Eco',
    icon: '🔋',
    maxDpr: 0.78,
    shadows: false,
    shadowSize: 512,
    anisotropy: 1,
    trilinear: false,
    lightShaft: false,
    dustCount: 0,
    exposure: 1.04,
    toast: 'Qualidade Econômica · 60 FPS máximo (sem sombras dinâmicas) 🔋'
  },
  high: {
    label: 'Alto',
    icon: '⚡',
    maxDpr: 1.0,
    shadows: true,
    shadowSize: 1024,
    anisotropy: 2,
    trilinear: false,
    lightShaft: true,
    dustCount: 12,
    exposure: 1.08,
    toast: 'Qualidade Alta · PBR completo + sombras estáticas 1024px ⚡'
  },
  ultra: {
    label: 'Ultra',
    icon: '✨',
    maxDpr: 1.28,
    shadows: true,
    shadowSize: 2048,
    anisotropy: 4,
    trilinear: true,
    lightShaft: true,
    dustCount: 24,
    exposure: 1.12,
    toast: 'Qualidade Ultra · PBR nítido + sombras 2048px e reflexos ✨'
  }
};

function createContactShadowTexture() {
  const c = document.createElement('canvas');
  c.width = 128;
  c.height = 128;
  const ctx = c.getContext('2d');
  const grad = ctx.createRadialGradient(64, 64, 14, 64, 64, 62);
  grad.addColorStop(0, 'rgba(15, 10, 6, 0.58)');
  grad.addColorStop(0.55, 'rgba(15, 10, 6, 0.24)');
  grad.addColorStop(1, 'rgba(15, 10, 6, 0.0)');
  ctx.fillStyle = grad;
  ctx.fillRect(0, 0, 128, 128);
  const tex = new THREE.CanvasTexture(c);
  tex.colorSpace = THREE.SRGBColorSpace;
  return tex;
}

function createLightShaftTexture() {
  const c = document.createElement('canvas');
  c.width = 128;
  c.height = 256;
  const ctx = c.getContext('2d');
  const grad = ctx.createLinearGradient(0, 0, 0, 256);
  grad.addColorStop(0, 'rgba(255, 240, 195, 0.30)');
  grad.addColorStop(0.55, 'rgba(255, 236, 180, 0.12)');
  grad.addColorStop(1, 'rgba(255, 236, 180, 0.0)');
  ctx.fillStyle = grad;
  ctx.fillRect(0, 0, 128, 256);
  return new THREE.CanvasTexture(c);
}

function createPosterTexture(bg, accent, line1, line2, extraLines = []) {
  const c = document.createElement('canvas');
  c.width = 512;
  c.height = 640;
  const ctx = c.getContext('2d');

  // Fundo + moldura interna editorial
  ctx.fillStyle = bg;
  ctx.fillRect(0, 0, 512, 640);
  ctx.strokeStyle = accent;
  ctx.lineWidth = 10;
  ctx.strokeRect(22, 22, 468, 596);

  // Ilustração geométrica minimalista
  ctx.fillStyle = accent;
  ctx.beginPath();
  ctx.arc(256, 200, 96, 0, Math.PI * 2);
  ctx.fill();

  ctx.fillStyle = '#1e293b';
  ctx.beginPath();
  ctx.moveTo(46, 390);
  ctx.lineTo(200, 224);
  ctx.lineTo(354, 390);
  ctx.closePath();
  ctx.fill();

  ctx.fillStyle = '#334155';
  ctx.beginPath();
  ctx.moveTo(186, 390);
  ctx.lineTo(342, 246);
  ctx.lineTo(466, 390);
  ctx.closePath();
  ctx.fill();

  ctx.fillStyle = '#0f172a';
  ctx.font = 'bold 42px sans-serif';
  ctx.textAlign = 'center';
  ctx.fillText(line1, 256, 462);

  ctx.font = 'bold 26px monospace';
  ctx.fillStyle = '#334155';
  ctx.fillText(line2, 256, 510);

  if (extraLines.length) {
    ctx.font = '20px monospace';
    ctx.fillStyle = '#475569';
    extraLines.forEach((txt, idx) => {
      ctx.fillText(txt, 256, 548 + idx * 28);
    });
  }

  const tex = new THREE.CanvasTexture(c);
  tex.colorSpace = THREE.SRGBColorSpace;
  return tex;
}

function createWallClockFaceTexture() {
  const c = document.createElement('canvas');
  c.width = 256;
  c.height = 256;
  const ctx = c.getContext('2d');
  ctx.fillStyle = '#fdf8ef';
  ctx.beginPath();
  ctx.arc(128, 128, 122, 0, Math.PI * 2);
  ctx.fill();

  ctx.strokeStyle = '#334155';
  ctx.lineWidth = 4;
  ctx.stroke();

  // Marcações das 12 horas
  for (let i = 0; i < 12; i++) {
    const a = (i / 12) * Math.PI * 2 - Math.PI / 2;
    const inner = i % 3 === 0 ? 92 : 102;
    const outer = 114;
    ctx.strokeStyle = i % 3 === 0 ? '#0f172a' : '#64748b';
    ctx.lineWidth = i % 3 === 0 ? 5 : 2.5;
    ctx.beginPath();
    ctx.moveTo(128 + Math.cos(a) * inner, 128 + Math.sin(a) * inner);
    ctx.lineTo(128 + Math.cos(a) * outer, 128 + Math.sin(a) * outer);
    ctx.stroke();
  }

  ctx.fillStyle = '#1e293b';
  ctx.font = 'bold 22px sans-serif';
  ctx.textAlign = 'center';
  ctx.textBaseline = 'middle';
  ctx.fillText('12', 128, 52);
  ctx.fillText('3', 204, 128);
  ctx.fillText('6', 128, 204);
  ctx.fillText('9', 52, 128);

  const tex = new THREE.CanvasTexture(c);
  tex.colorSpace = THREE.SRGBColorSpace;
  return tex;
}

function createWindowSkyTexture(isNight, isRainy) {
  const c = document.createElement('canvas');
  c.width = 256;
  c.height = 192;
  const ctx = c.getContext('2d');

  const grad = ctx.createLinearGradient(0, 0, 0, 192);
  if (isNight && isRainy) {
    grad.addColorStop(0, '#0a1020');
    grad.addColorStop(0.65, '#1b263b');
    grad.addColorStop(1, '#2a374f');
  } else if (isNight) {
    grad.addColorStop(0, '#0b122b');
    grad.addColorStop(0.65, '#1d2d5c');
    grad.addColorStop(1, '#2b3a67');
  } else if (isRainy) {
    grad.addColorStop(0, '#64748b');
    grad.addColorStop(0.6, '#94a3b8');
    grad.addColorStop(1, '#cbd5e1');
  } else {
    grad.addColorStop(0, '#60a5fa');
    grad.addColorStop(0.65, '#bae6fd');
    grad.addColorStop(1, '#fde68a');
  }
  ctx.fillStyle = grad;
  ctx.fillRect(0, 0, 256, 192);

  if (!isRainy && isNight) {
    ctx.fillStyle = '#fef3c7';
    ctx.beginPath();
    ctx.arc(195, 48, 18, 0, Math.PI * 2);
    ctx.fill();
    ctx.fillStyle = '#162348';
    ctx.beginPath();
    ctx.arc(202, 44, 15, 0, Math.PI * 2);
    ctx.fill();

    ctx.fillStyle = '#ffffff';
    const stars = [[34, 28], [76, 46], [120, 22], [150, 62], [44, 84], [220, 92], [94, 78], [166, 30]];
    for (const [sx, sy] of stars) ctx.fillRect(sx, sy, 2.5, 2.5);
  } else if (!isRainy && !isNight) {
    ctx.fillStyle = '#fef08a';
    ctx.beginPath();
    ctx.arc(196, 52, 22, 0, Math.PI * 2);
    ctx.fill();
  }

  ctx.fillStyle = isRainy
    ? (isNight ? 'rgba(51, 65, 85, 0.85)' : 'rgba(100, 116, 139, 0.72)')
    : 'rgba(255,255,255,0.78)';
  const drawCloud = (x, y, s) => {
    ctx.beginPath();
    ctx.arc(x, y, 14 * s, 0, Math.PI * 2);
    ctx.arc(x + 15 * s, y - 4 * s, 17 * s, 0, Math.PI * 2);
    ctx.arc(x + 32 * s, y, 13 * s, 0, Math.PI * 2);
    ctx.fill();
  };
  drawCloud(28, 52, 1.05);
  drawCloud(112, 74, 0.9);
  if (isRainy) drawCloud(182, 46, 1.15);

  ctx.fillStyle = isNight ? '#111827' : (isRainy ? '#475569' : '#65a30d');
  ctx.beginPath();
  ctx.moveTo(0, 192);
  ctx.quadraticCurveTo(64, 136, 136, 162);
  ctx.quadraticCurveTo(200, 140, 256, 158);
  ctx.lineTo(256, 192);
  ctx.closePath();
  ctx.fill();

  const tex = new THREE.CanvasTexture(c);
  tex.colorSpace = THREE.SRGBColorSpace;
  return tex;
}

export class CozyRoomScene {
  constructor() {
    this.canvas = document.getElementById('webgl-canvas');
    this.isNight = false;
    this.isRaining = false;
    this.lampOn = true;
    this.bedroomLightOn = true;
    this.bedroomCeilingLight = null;
    this.bedroomCeilingBulbMat = null;
    this.bedroomSwitches = [];
    this.quality = this.loadQualityPref();
    this.ecoMode = this.quality === 'eco';
    this.showFps = this.loadFpsPref();
    this.isPaused = false;
    this.rafId = null;
    this.lastTime = 0;

    // Estado multi-cômodo (apenas 1 cômodo visível na GPU por vez)
    this.activeRoom = 'bedroom'; // 'bedroom' | 'living-kitchen'
    this.isTransitioningRoom = false;
    this.isSleeping = false;
    this.coffeeFresh = false;
    this.bedroomGroup = new THREE.Group();
    this.bedroomBounds = { minX: -3.1, maxX: 3.1, minZ: -2.65, maxZ: 2.65 };
    this.bedroomPlaceSurfaces = [];
    this.bedroomPortableSpecs = [];

    // Estado salvo da câmera antes de sentar no PC
    this.standingPose = { pos: new THREE.Vector3(0, 1.54, -0.35), yaw: 0, pitch: -0.15 };

    // Estado Pomodoro (25 min foco / 5 min pausa)
    this.pomodoro = {
      mode: 'focus',
      remaining: 25 * 60,
      running: false,
      intervalId: null
    };

    // Contador FPS discreto
    this.fpsTracker = { frames: 0, lastSample: performance.now(), value: 60 };

    this.interactables = [];
    this.colliders = [];
    this.steamParticles = [];
    this.dustParticles = [];
    this.rainDrops = [];
    this.rainTickAccum = 0;
    this.toastTimer = null;

    // Referências Quarto Vivo
    this.clockHands = null;
    this.pcFanMesh = null;
    this.speakerLedMat = null;

    this.scene = new THREE.Scene();
    this.camera = new THREE.PerspectiveCamera(62, window.innerWidth / window.innerHeight, 0.1, 40);
    this.camera.position.copy(this.standingPose.pos);
    // Adiciona câmera à cena para renderizar o objeto segurado na mão em 1ª pessoa
    this.scene.add(this.camera);

    this.initRenderer();
    this.pbr = new PBRTextureLibrary(this.renderer);
    this.initLights();

    // Módulos integrados (inicializados antes dos cômodos para conectar TrophyShelf3D ao vivo)
    this.monitorMode = 'deskos';
    this.audio = new CozyAudioManager();
    this.audio.onTrackChanged = () => this.updateSpeakerLed();
    this.book = new ShortcutsBook(this.audio);
    this.challenges = new ChallengesManager(this.audio, {
      onEnterPc: () => this.enterPcMode(true, { target: 'excel' }),
      onOpenDeskOS: () => this.enterPcMode(true, { target: 'deskos', openExplorer: true, folder: 'Desafios Extras' }),
      onAchievementsChanged: (ach) => this.trophyShelf?.syncFromAchievements(ach)
    });
    this.excel = new ExcelDesktopApp({
      audio: this.audio,
      challenges: this.challenges,
      onStandUp: () => this.exitPcMode('excel'),
      onMinimizeToDeskOS: () => this.switchPcToDeskOS(),
      onWorkbookChanged: (wb) => this.updateMonitorFromExcel(wb, this.monitorMode),
      onPrintTo3D: (payload) => this.printer?.printDocument(payload)
    });
    this.challenges.attachExcel(this.excel);
    this.deskos = new DeskOSApp({
      excel: this.excel,
      audio: this.audio,
      challenges: this.challenges,
      book: this.book,
      onOpenExcel: () => this.switchPcToExcel(),
      onStandUp: () => this.exitPcMode('deskos'),
      onStateChanged: (mode) => {
        this.monitorMode = mode;
        this.updateMonitorFromExcel(this.excel.workbook, mode);
      }
    });
    this.input = new InputOverlay({
      excel: this.excel,
      audio: this.audio,
      challenges: this.challenges
    });
    this.excel.attachInputOverlay(this.input);
    this.deskos.attachInputOverlay(this.input);

    // Estante de Troféus 3D + Certificado na parede
    this.trophyShelf = new TrophyShelf3D({
      pbr: this.pbr,
      audio: this.audio,
      challenges: this.challenges,
      input: this.input
    });

    // Constrói Quarto PBR (em this.bedroomGroup) + Sala e Cozinha (isolada e oculta inicialmente)
    this.buildCozyRoom();
    this.scene.add(this.bedroomGroup);

    this.livingKitchen = new LivingKitchenRoom({
      pbr: this.pbr,
      skyTextures: this.skyTextures,
      rainTexture: this.rainTexture
    });
    this.scene.add(this.livingKitchen.group);

    this.controls = new FirstPersonControls3D({
      camera: this.camera,
      interactables: this.interactables,
      colliders: this.colliders,
      bounds: this.bedroomBounds,
      onInteract: (id) => this.handleObjectInteract(id),
      onPickup: (id) => this.inventory?.pickupItem(id),
      canPickup: (id) => this.inventory?.isPortable(id),
      getLabel: (id) => this.getDynamicInteractLabel(id)
    });

    // Sistema V7 de Inventário 3D (Hotbar 5 slots + Pegar/Colocar/Girar entre cômodos)
    this.inventory = new Inventory3DManager({
      scene: this.scene,
      camera: this.camera,
      audio: this.audio,
      controls: this.controls,
      getActiveRoom: () => this.activeRoom,
      getRoomContainer: (roomName) => (
        roomName === 'living-kitchen'
          ? {
            group: this.livingKitchen.group,
            interactables: this.livingKitchen.interactables,
            placeSurfaces: this.livingKitchen.placeSurfaces
          }
          : {
            group: this.bedroomGroup,
            interactables: this.interactables,
            placeSurfaces: this.bedroomPlaceSurfaces
          }
      ),
      onToast: (msg) => this.showRoomToast(msg),
      onSceneChanged: () => this.requestShadowBake()
    });

    for (const spec of this.bedroomPortableSpecs) {
      this.inventory.registerPortableItem(spec);
    }
    this.livingKitchen.registerFridgeFoods(this.inventory);

    // Impressora 3D Funcional ao lado direito da escrivaninha + Folhas impressas salvas
    this.printer = new Printer3DManager({
      pbr: this.pbr,
      audio: this.audio,
      inventory: this.inventory,
      onToast: (msg) => this.showRoomToast(msg)
    });
    this.printer.buildIntoBedroom(
      this.bedroomGroup,
      (obj, id) => this.registerBedroomInteractable(obj, id),
      (minX, maxX, minZ, maxZ) => this.addBedroomCollider(minX, maxX, minZ, maxZ),
      (mesh) => this.addBedroomPlaceSurface(mesh)
    );

    // Restaura posições salvas dos objetos, alimentos consumidos e hotbar do localStorage
    this.inventory.restoreState();

    // Sombras de contato baked (custo ~0ms na GPU — dá profundidade mesmo no modo Eco)
    this.addAllContactShadows();

    // Congela matrizes de objetos puramente estáticos (economiza CPU por frame no Snapdragon 680)
    this.freezeStaticRoomMatrices();

    this.lastClockSec = -1;
    this.applyLightingAndWeather();
    this.applyQuality(this.quality, false);
    this.applyFpsBadgeVisibility();
    this.updateMonitorFromExcel(this.excel.workbook, 'deskos');
    this.updateWallClock();
    this.updateSpeakerLed();
    this.redrawPomodoroClock();
    this.bindRoomHud();
    this.bindPomodoroUi();
    this.bindResize();
    this.startLoop();

    window.__cozyApp = {
      scene3d: this,
      controls: this.controls,
      audio: this.audio,
      book: this.book,
      challenges: this.challenges,
      excel: this.excel,
      deskos: this.deskos,
      input: this.input,
      pbr: this.pbr,
      trophyShelf: this.trophyShelf,
      livingKitchen: this.livingKitchen,
      inventory: this.inventory,
      printer: this.printer
    };
  }

  loadQualityPref() {
    try {
      const saved = localStorage.getItem(QUALITY_STORAGE_KEY);
      if (saved && QUALITY_CONFIG[saved]) return saved;
      if (localStorage.getItem(ECO_STORAGE_KEY) === '1') return 'eco';
      return 'high';
    } catch {
      return 'high';
    }
  }

  loadFpsPref() {
    try {
      return localStorage.getItem(FPS_STORAGE_KEY) === '1';
    } catch {
      return false;
    }
  }

  initRenderer() {
    try {
      const isMobile = (navigator.maxTouchPoints > 0) || Boolean(window.matchMedia?.('(pointer: coarse)')?.matches);
      this.isMobileGpu = isMobile;
      this.renderer = new THREE.WebGLRenderer({
        canvas: this.canvas,
        antialias: !isMobile,
        precision: isMobile ? 'mediump' : 'highp',
        stencil: false,
        preserveDrawingBuffer: false,
        powerPreference: 'high-performance'
      });
      const cfg = QUALITY_CONFIG[this.quality] || QUALITY_CONFIG.high;
      this.renderer.setPixelRatio(Math.min(window.devicePixelRatio || 1, cfg.maxDpr));
      this.renderer.setSize(window.innerWidth, window.innerHeight, false);
      this.renderer.shadowMap.enabled = Boolean(cfg.shadows);
      this.renderer.shadowMap.type = THREE.PCFSoftShadowMap;
      // Sombras estáticas on-demand (baked sob demanda: 0ms/frame andando pelo quarto!)
      this.renderer.shadowMap.autoUpdate = false;
      this.renderer.shadowMap.needsUpdate = true;
      this.renderer.outputColorSpace = THREE.SRGBColorSpace;
      this.renderer.toneMapping = THREE.ACESFilmicToneMapping;
      this.renderer.toneMappingExposure = cfg.exposure;
    } catch {
      this.renderer = null;
    }
  }

  requestShadowBake() {
    if (this.renderer?.shadowMap?.enabled) {
      this.renderer.shadowMap.needsUpdate = true;
    }
  }

  addAllContactShadows() {
    const tex = createContactShadowTexture();
    const mat = new THREE.MeshBasicMaterial({
      map: tex,
      transparent: true,
      opacity: 0.42,
      depthWrite: false
    });
    const addQuad = (parent, x, z, w, d) => {
      const m = new THREE.Mesh(new THREE.PlaneGeometry(w, d), mat);
      m.rotation.x = -Math.PI / 2;
      m.position.set(x, 0.004, z);
      parent.add(m);
    };

    // Quarto: escrivaninha, cama, cadeira, estante de troféus, mesa da impressora
    addQuad(this.bedroomGroup, 0, -2.42, 2.85, 1.25);
    addQuad(this.bedroomGroup, -2.82, 0.6, 1.85, 2.5);
    addQuad(this.bedroomGroup, 0.85, -1.5, 0.85, 0.85);
    addQuad(this.bedroomGroup, 3.35, 0.25, 0.72, 1.72);
    addQuad(this.bedroomGroup, 2.02, -2.52, 0.92, 0.82);

    // Sala & Cozinha: sofá, mesa de centro, rack TV, geladeira, mesa bistrô
    addQuad(this.livingKitchen.group, -2.0, 0.95, 2.65, 1.22);
    addQuad(this.livingKitchen.group, -2.0, -0.45, 1.42, 0.9);
    addQuad(this.livingKitchen.group, -2.0, -3.05, 2.35, 0.75);
    addQuad(this.livingKitchen.group, 1.35, -2.96, 1.08, 0.98);
    addQuad(this.livingKitchen.group, 2.15, 1.35, 1.15, 1.15);
  }

  freezeStaticRoomMatrices() {
    const dynamicRoots = new Set();
    const addDyn = (obj) => { if (obj) dynamicRoots.add(obj); };

    addDyn(this.pcFanMesh);
    if (this.clockHands) {
      addDyn(this.clockHands.hour);
      addDyn(this.clockHands.minute);
      addDyn(this.clockHands.second);
    }
    for (const p of this.steamParticles) addDyn(p);
    for (const p of this.dustParticles) addDyn(p);
    for (const sw of this.bedroomSwitches) addDyn(sw.rocker);
    if (this.trophyShelf?.trophySlots) {
      for (const slot of Object.values(this.trophyShelf.trophySlots)) {
        addDyn(slot.group);
      }
    }
    if (this.printer?.group) addDyn(this.printer.group);
    if (this.livingKitchen) {
      addDyn(this.livingKitchen.fridgeDoorPivot);
      for (const p of this.livingKitchen.brewSteam) addDyn(p);
      for (const sw of this.livingKitchen.livingSwitches) addDyn(sw.rocker);
      for (const sw of this.livingKitchen.kitchenSwitches) addDyn(sw.rocker);
    }
    if (this.inventory) {
      for (const item of this.inventory.items.values()) addDyn(item.mesh);
    }

    const walkFreeze = (node, isRoot) => {
      if (dynamicRoots.has(node)) return;
      node.updateMatrix();
      if (!isRoot && !node.isLight) {
        node.matrixAutoUpdate = false;
      }
      for (const child of node.children) {
        walkFreeze(child, false);
      }
    };

    this.bedroomGroup.updateMatrixWorld(true);
    this.livingKitchen.group.updateMatrixWorld(true);
    walkFreeze(this.bedroomGroup, true);
    walkFreeze(this.livingKitchen.group, true);
  }

  initLights() {
    this.hemiLight = new THREE.HemisphereLight(0xfff4e0, 0x5c4738, 0.85);
    this.scene.add(this.hemiLight);

    this.sunLight = new THREE.DirectionalLight(0xffe9c2, 1.15);
    this.sunLight.position.set(1.6, 3.6, -4.5);
    this.sunLight.castShadow = true;
    this.sunLight.shadow.mapSize.set(1024, 1024);
    this.sunLight.shadow.bias = -0.0005;
    this.sunLight.shadow.camera.near = 0.5;
    this.sunLight.shadow.camera.far = 16;
    this.sunLight.shadow.camera.left = -5;
    this.sunLight.shadow.camera.right = 5;
    this.sunLight.shadow.camera.top = 5;
    this.sunLight.shadow.camera.bottom = -5;
    this.scene.add(this.sunLight);

    // Luzes dedicadas do Quarto (posicionada em Y=2.68 para não granular o teto e sem cubemap shadow 6-pass!)
    this.bedroomCeilingLight = new THREE.PointLight(0xfff1d6, 1.45, 12.5, 1.08);
    this.bedroomCeilingLight.position.set(0, 2.68, -0.2);
    this.bedroomCeilingLight.castShadow = false;
    this.bedroomGroup.add(this.bedroomCeilingLight);

    this.lampLight = new THREE.PointLight(0xffb454, 0.78, 6.2, 1.5);
    this.lampLight.position.set(-0.98, 1.32, -2.35);
    this.bedroomGroup.add(this.lampLight);

    this.screenLight = new THREE.PointLight(0x86efac, 0.28, 2.5, 2);
    this.screenLight.position.set(0.06, 1.18, -2.18);
    this.bedroomGroup.add(this.screenLight);
  }

  registerBedroomInteractable(obj, id) {
    obj.userData.interactId = id;
    obj.traverse((child) => {
      if (child.isMesh) {
        child.userData.interactId = id;
      }
    });
    this.interactables.push(obj);
  }

  addBedroomCollider(minX, maxX, minZ, maxZ) {
    this.colliders.push({ minX, maxX, minZ, maxZ });
  }

  addBedroomPlaceSurface(mesh) {
    mesh.userData.placeSurface = true;
    this.bedroomPlaceSurfaces.push(mesh);
  }

  buildCozyRoom() {
    const g = this.bedroomGroup;
    const pbr = this.pbr;

    const wallMat = pbr.makePlaster({ color: 0xf4eadc, repeat: [3.5, 1.8], roughness: 0.92 });
    const accentWallMat = pbr.makePlaster({ color: 0xe6d5c1, repeat: [3.5, 1.8], roughness: 0.9 });
    const woodMat = pbr.makeWood({ color: 0xa2744e, repeat: [1.5, 1.5], roughness: 0.62 });
    const lightWoodMat = pbr.makeWood({ color: 0xc99c72, repeat: [2, 1], roughness: 0.56 });
    const darkMetalMat = pbr.makeMetal({ color: 0x222c38, roughness: 0.34, metalness: 0.84 });
    const silverMetalMat = pbr.makeMetal({ color: 0xd0d8e2, roughness: 0.26, metalness: 0.9 });

    // Chão de madeira PBR 512x512 (Albedo + Normal + Roughness)
    const floor = new THREE.Mesh(
      new THREE.PlaneGeometry(7.4, 6.4),
      pbr.makeWood({ color: 0xead8c3, repeat: [4, 4], roughness: 0.68, normalScale: 0.85 })
    );
    floor.rotation.x = -Math.PI / 2;
    floor.receiveShadow = true;
    g.add(floor);
    this.addBedroomPlaceSurface(floor);

    // Teto (sem normalMap para eliminar ruído escuro em ângulo rasante da luminária)
    const ceiling = new THREE.Mesh(
      new THREE.PlaneGeometry(7.4, 6.4),
      pbr.makePlaster({ color: 0xfdf8f0, repeat: [4, 3], roughness: 0.96, useNormal: false })
    );
    ceiling.rotation.x = Math.PI / 2;
    ceiling.position.y = 3.1;
    g.add(ceiling);

    // 4 Paredes em Reboco PBR
    const backWall = new THREE.Mesh(new THREE.PlaneGeometry(7.4, 3.1), accentWallMat);
    backWall.position.set(0, 1.55, -3.2);
    backWall.receiveShadow = true;
    g.add(backWall);

    const frontWall = new THREE.Mesh(new THREE.PlaneGeometry(7.4, 3.1), wallMat);
    frontWall.rotation.y = Math.PI;
    frontWall.position.set(0, 1.55, 3.2);
    frontWall.receiveShadow = true;
    g.add(frontWall);

    const leftWall = new THREE.Mesh(new THREE.PlaneGeometry(6.4, 3.1), wallMat);
    leftWall.rotation.y = Math.PI / 2;
    leftWall.position.set(-3.7, 1.55, 0);
    leftWall.receiveShadow = true;
    g.add(leftWall);

    const rightWall = new THREE.Mesh(new THREE.PlaneGeometry(6.4, 3.1), wallMat);
    rightWall.rotation.y = -Math.PI / 2;
    rightWall.position.set(3.7, 1.55, 0);
    rightWall.receiveShadow = true;
    g.add(rightWall);

    // Rodapés de madeira PBR
    const baseboardMat = pbr.makeWood({ color: 0x6f4a2e, repeat: [4, 1], roughness: 0.65 });
    const bbBack = new THREE.Mesh(new THREE.BoxGeometry(7.4, 0.1, 0.03), baseboardMat);
    bbBack.position.set(0, 0.05, -3.18);
    g.add(bbBack);
    const bbFront = new THREE.Mesh(new THREE.BoxGeometry(7.4, 0.1, 0.03), baseboardMat);
    bbFront.position.set(0, 0.05, 3.18);
    g.add(bbFront);

    // Tapete de tecido tramado PBR com borda
    const rugOuter = new THREE.Mesh(
      new THREE.BoxGeometry(3.48, 0.018, 2.58),
      pbr.makeFabric({ color: 0xc26d4e, repeat: [4, 3], roughness: 0.96 })
    );
    rugOuter.position.set(0, 0.009, -0.5);
    rugOuter.receiveShadow = true;
    g.add(rugOuter);

    const rugInner = new THREE.Mesh(
      new THREE.BoxGeometry(3.04, 0.022, 2.16),
      pbr.makeFabric({ color: 0xe6c7a8, repeat: [4, 3], roughness: 0.95 })
    );
    rugInner.position.set(0, 0.012, -0.5);
    rugInner.receiveShadow = true;
    g.add(rugInner);
    this.addBedroomPlaceSurface(rugInner);

    // =========================================================================
    // JANELA INTERATIVA (DIA/NOITE + CHUVA ANIMADA + FEIXE DE LUZ + POEIRA)
    // =========================================================================
    this.skyTextures = {
      dayClear: createWindowSkyTexture(false, false),
      dayRain: createWindowSkyTexture(false, true),
      nightClear: createWindowSkyTexture(true, false),
      nightRain: createWindowSkyTexture(true, true)
    };

    const windowGroup = new THREE.Group();
    this.windowPaneMat = new THREE.MeshBasicMaterial({ map: this.skyTextures.dayClear });
    const windowGlass = new THREE.Mesh(new THREE.PlaneGeometry(2.3, 1.45), this.windowPaneMat);
    windowGlass.position.set(0, 1.88, -3.17);
    windowGroup.add(windowGlass);

    // Reflexo sutil do vidro da janela (otimizado para GPU mobile)
    const glassSheen = new THREE.Mesh(
      new THREE.PlaneGeometry(2.3, 1.45),
      new THREE.MeshStandardMaterial({
        color: 0xffffff,
        transparent: true,
        opacity: 0.12,
        roughness: 0.1,
        metalness: 0.15,
        depthWrite: false
      })
    );
    glassSheen.position.set(0, 1.88, -3.162);
    windowGroup.add(glassSheen);

    // Camada animada de gotas de chuva no vidro (compartilhada com Sala/Cozinha)
    this.rainCanvas = document.createElement('canvas');
    this.rainCanvas.width = 256;
    this.rainCanvas.height = 160;
    this.rainCtx = this.rainCanvas.getContext('2d');
    this.rainTexture = new THREE.CanvasTexture(this.rainCanvas);
    this.rainOverlayMesh = new THREE.Mesh(
      new THREE.PlaneGeometry(2.28, 1.43),
      new THREE.MeshBasicMaterial({ map: this.rainTexture, transparent: true, opacity: 0.88, depthWrite: false })
    );
    this.rainOverlayMesh.position.set(0, 1.88, -3.155);
    this.rainOverlayMesh.visible = false;
    windowGroup.add(this.rainOverlayMesh);

    for (let i = 0; i < 46; i++) {
      this.rainDrops.push({
        x: Math.random() * 256,
        y: Math.random() * 160,
        len: 8 + Math.random() * 11,
        speed: 120 + Math.random() * 130
      });
    }

    const frameParts = [
      [2.44, 0.08, 0.08, 0, 2.62, -3.15],
      [2.44, 0.08, 0.08, 0, 1.14, -3.15],
      [0.08, 1.52, 0.08, -1.18, 1.88, -3.15],
      [0.08, 1.52, 0.08, 1.18, 1.88, -3.15],
      [0.05, 1.48, 0.06, 0, 1.88, -3.13],
      [2.32, 0.05, 0.06, 0, 1.88, -3.13]
    ];
    for (const [w, h, d, x, y, z] of frameParts) {
      const m = new THREE.Mesh(new THREE.BoxGeometry(w, h, d), woodMat);
      m.position.set(x, y, z);
      m.castShadow = true;
      windowGroup.add(m);
    }

    g.add(windowGroup);
    this.registerBedroomInteractable(windowGroup, 'window');

    // Feixe de luz volumétrica entrando pela janela
    this.lightShaftMat = new THREE.MeshBasicMaterial({
      map: createLightShaftTexture(),
      color: 0xffe8a3,
      transparent: true,
      opacity: 0.52,
      blending: THREE.AdditiveBlending,
      depthWrite: false,
      side: THREE.DoubleSide
    });
    this.lightShaft = new THREE.Mesh(new THREE.PlaneGeometry(2.15, 2.6), this.lightShaftMat);
    this.lightShaft.position.set(0, 1.5, -2.25);
    this.lightShaft.rotation.x = -0.68;
    g.add(this.lightShaft);

    // Partículas de poeira iluminadas (32 para Ultra, 20 para Alto, 0 para Eco)
    const dustGeo = new THREE.SphereGeometry(0.011, 5, 5);
    const dustMat = new THREE.MeshBasicMaterial({ color: 0xfff7d6, transparent: true, opacity: 0.45 });
    for (let i = 0; i < 32; i++) {
      const mote = new THREE.Mesh(dustGeo, dustMat);
      mote.userData = {
        baseX: (Math.random() - 0.5) * 2.2,
        baseY: 1.0 + Math.random() * 1.35,
        baseZ: -2.92 + Math.random() * 1.5,
        phase: Math.random() * Math.PI * 2,
        speed: 0.32 + Math.random() * 0.48
      };
      mote.position.set(mote.userData.baseX, mote.userData.baseY, mote.userData.baseZ);
      g.add(mote);
      this.dustParticles.push(mote);
    }

    // Cortinas de tecido PBR + varão metálico
    const curtainMat = pbr.makeFabric({ color: 0xfef3c7, repeat: [1, 3], roughness: 0.92 });
    const rod = new THREE.Mesh(new THREE.CylinderGeometry(0.018, 0.018, 3.3, 10), darkMetalMat);
    rod.rotation.z = Math.PI / 2;
    rod.position.set(0, 2.75, -3.08);
    g.add(rod);
    for (const side of [-1.42, 1.42]) {
      const curtain = new THREE.Mesh(new THREE.BoxGeometry(0.42, 1.88, 0.09), curtainMat);
      curtain.position.set(side, 1.82, -3.09);
      curtain.castShadow = true;
      g.add(curtain);
    }

    // =========================================================================
    // ESCRIVANINHA PBR CHANFRADA + CADEIRA ERGONÔMICA
    // =========================================================================
    const deskGroup = new THREE.Group();
    const deskTop = new THREE.Mesh(new THREE.BoxGeometry(2.58, 0.075, 0.96), lightWoodMat);
    deskTop.position.set(0, 0.78, -2.42);
    deskTop.castShadow = true;
    deskTop.receiveShadow = true;
    deskGroup.add(deskTop);
    this.addBedroomPlaceSurface(deskTop);

    // Friso frontal chanfrado da escrivaninha
    const deskTrim = new THREE.Mesh(new THREE.BoxGeometry(2.6, 0.028, 0.03), woodMat);
    deskTrim.position.set(0, 0.75, -1.945);
    deskGroup.add(deskTrim);

    // Desk Mat de tecido grafite PBR
    const deskMat = new THREE.Mesh(
      new THREE.BoxGeometry(1.22, 0.012, 0.56),
      pbr.makeFabric({ color: 0x334155, repeat: [3, 2], roughness: 0.88 })
    );
    deskMat.position.set(0, 0.824, -2.32);
    deskMat.receiveShadow = true;
    deskGroup.add(deskMat);
    this.addBedroomPlaceSurface(deskMat);

    for (const [lx, lz] of [[-1.18, -2.8], [1.18, -2.8], [-1.18, -2.04], [1.18, -2.04]]) {
      const leg = new THREE.Mesh(new THREE.BoxGeometry(0.08, 0.76, 0.08), woodMat);
      leg.position.set(lx, 0.38, lz);
      leg.castShadow = true;
      deskGroup.add(leg);
    }
    g.add(deskGroup);
    this.addBedroomCollider(-1.42, 1.42, -3.0, -1.8);

    // Cadeira aconchegante PBR
    const chairGroup = new THREE.Group();
    const chairMat = pbr.makeFabric({ color: 0x3b6e5c, repeat: [2, 2], roughness: 0.88 });
    const seat = new THREE.Mesh(new THREE.BoxGeometry(0.54, 0.08, 0.52), chairMat);
    seat.position.set(0.32, 0.46, -1.65);
    seat.castShadow = true;
    const back = new THREE.Mesh(new THREE.BoxGeometry(0.54, 0.54, 0.08), chairMat);
    back.position.set(0.32, 0.75, -1.42);
    back.castShadow = true;
    const base = new THREE.Mesh(new THREE.CylinderGeometry(0.035, 0.045, 0.42, 12), darkMetalMat);
    base.position.set(0.32, 0.22, -1.65);
    const star = new THREE.Mesh(new THREE.CylinderGeometry(0.24, 0.24, 0.03, 5), darkMetalMat);
    star.position.set(0.32, 0.03, -1.65);
    chairGroup.add(seat, back, base, star);
    chairGroup.rotation.y = -0.35;
    chairGroup.position.set(0.58, 0, 0.16);
    g.add(chairGroup);

    // =========================================================================
    // OBJETOS INTERATIVOS DA ESCRIVANINHA + QUARTO VIVO (PORTÁTEIS V7)
    // =========================================================================

    // 1) ABAJUR DE MESA CLICÁVEL E PORTÁTIL (interactId: 'lamp') — leva sua luz junto!
    const lampGroup = new THREE.Group();
    lampGroup.position.set(-1.05, 0.82, -2.55);
    const lampBase = new THREE.Mesh(new THREE.CylinderGeometry(0.09, 0.12, 0.08, 16), woodMat);
    lampBase.position.set(0, 0.04, 0);
    const lampStem = new THREE.Mesh(new THREE.CylinderGeometry(0.018, 0.022, 0.34, 12), silverMetalMat);
    lampStem.position.set(0, 0.24, 0);
    this.lampShadeMat = new THREE.MeshStandardMaterial({
      color: 0xfde68a,
      emissive: 0xffa726,
      emissiveIntensity: 0.45,
      roughness: 0.65
    });
    const lampShade = new THREE.Mesh(new THREE.ConeGeometry(0.18, 0.24, 16, 1, true), this.lampShadeMat);
    lampShade.position.set(0, 0.46, 0);
    lampShade.castShadow = true;
    // Anexa a PointLight dentro do abajur para que a iluminação acompanhe onde o jogador colocá-lo!
    if (this.lampLight.parent) this.lampLight.parent.remove(this.lampLight);
    this.lampLight.position.set(0.04, 0.48, 0.14);
    lampGroup.add(lampBase, lampStem, lampShade, this.lampLight);
    g.add(lampGroup);
    this.registerBedroomInteractable(lampGroup, 'lamp');
    this.bedroomPortableSpecs.push({
      id: 'lamp',
      name: 'Abajur de Mesa',
      icon: '💡',
      category: 'prop',
      mesh: lampGroup,
      room: 'bedroom',
      pos: { x: -1.05, y: 0.82, z: -2.55 },
      rotY: 0,
      bottomOffset: 0,
      heldScale: 0.48,
      heldOffset: [0, -0.14, 0],
      ghostSize: [0.26, 0.48, 0.26]
    });

    // 2) COMPUTADOR COM MONITOR 3D DINÂMICO + GABINETE COM LED & VENTOINHA (interactId: 'pc')
    const pcGroup = new THREE.Group();
    const monitorBody = new THREE.Mesh(new THREE.BoxGeometry(0.8, 0.48, 0.045), darkMetalMat);
    monitorBody.position.set(0.06, 1.16, -2.54);
    monitorBody.castShadow = true;
    pcGroup.add(monitorBody);

    this.monitorCanvas = document.createElement('canvas');
    this.monitorCanvas.width = 384;
    this.monitorCanvas.height = 240;
    this.monitorCtx = this.monitorCanvas.getContext('2d');
    this.monitorTexture = new THREE.CanvasTexture(this.monitorCanvas);
    this.monitorTexture.colorSpace = THREE.SRGBColorSpace;

    const screenMesh = new THREE.Mesh(
      new THREE.PlaneGeometry(0.73, 0.415),
      new THREE.MeshStandardMaterial({
        map: this.monitorTexture,
        emissive: 0xffffff,
        emissiveMap: this.monitorTexture,
        emissiveIntensity: 0.36,
        roughness: 0.14,
        metalness: 0.12
      })
    );
    screenMesh.position.set(0.06, 1.16, -2.515);
    pcGroup.add(screenMesh);

    const standNeck = new THREE.Mesh(new THREE.BoxGeometry(0.075, 0.15, 0.05), silverMetalMat);
    standNeck.position.set(0.06, 0.9, -2.56);
    const standFoot = new THREE.Mesh(new THREE.BoxGeometry(0.28, 0.022, 0.18), silverMetalMat);
    standFoot.position.set(0.06, 0.832, -2.52);
    pcGroup.add(standNeck, standFoot);

    const kb3d = new THREE.Mesh(new THREE.BoxGeometry(0.46, 0.024, 0.16), darkMetalMat);
    kb3d.position.set(0.0, 0.84, -2.25);
    const mouse3d = new THREE.Mesh(new THREE.BoxGeometry(0.07, 0.028, 0.11), darkMetalMat);
    mouse3d.position.set(0.32, 0.84, -2.25);
    pcGroup.add(kb3d, mouse3d);

    // Gabinete PC moderno com lateral de vidro, LED verde e ventoinha giratória
    const tower = new THREE.Mesh(new THREE.BoxGeometry(0.22, 0.44, 0.42), darkMetalMat);
    tower.position.set(1.1, 1.04, -2.56);
    tower.castShadow = true;
    const ledStrip = new THREE.Mesh(
      new THREE.BoxGeometry(0.015, 0.36, 0.012),
      new THREE.MeshStandardMaterial({ color: 0x22c55e, emissive: 0x22c55e, emissiveIntensity: 1.25 })
    );
    ledStrip.position.set(1.01, 1.04, -2.348);

    const glassSide = new THREE.Mesh(
      new THREE.PlaneGeometry(0.34, 0.34),
      new THREE.MeshStandardMaterial({
        color: 0x0f172a,
        transparent: true,
        opacity: 0.42,
        roughness: 0.1,
        metalness: 0.2
      })
    );
    glassSide.rotation.y = -Math.PI / 2;
    glassSide.position.set(0.988, 1.05, -2.56);

    // Ventoinha giratória visível na frente do gabinete
    this.pcFanMesh = new THREE.Group();
    this.pcFanMesh.position.set(1.1, 0.98, -2.346);
    const fanHub = new THREE.Mesh(new THREE.CylinderGeometry(0.02, 0.02, 0.01, 10), silverMetalMat);
    fanHub.rotation.x = Math.PI / 2;
    this.pcFanMesh.add(fanHub);
    const bladeMat = new THREE.MeshStandardMaterial({ color: 0x4ade80, emissive: 0x16a34a, emissiveIntensity: 0.55 });
    for (let i = 0; i < 4; i++) {
      const blade = new THREE.Mesh(new THREE.BoxGeometry(0.018, 0.068, 0.006), bladeMat);
      blade.rotation.z = (i * Math.PI) / 2;
      this.pcFanMesh.add(blade);
    }
    pcGroup.add(tower, ledStrip, glassSide, this.pcFanMesh);

    g.add(pcGroup);
    this.registerBedroomInteractable(pcGroup, 'pc');

    // 3) RELÓGIO POMODORO DIGITAL 3D NA MESA (interactId: 'pomodoro')
    const pomoGroup = new THREE.Group();
    pomoGroup.position.set(-0.56, 0.88, -2.52);
    pomoGroup.rotation.y = 0.24;

    const pomoBody = new THREE.Mesh(new THREE.BoxGeometry(0.24, 0.12, 0.09), darkMetalMat);
    this.pomoCanvas = document.createElement('canvas');
    this.pomoCanvas.width = 160;
    this.pomoCanvas.height = 80;
    this.pomoCtx = this.pomoCanvas.getContext('2d');
    this.pomoTexture = new THREE.CanvasTexture(this.pomoCanvas);
    this.pomoTexture.colorSpace = THREE.SRGBColorSpace;

    const pomoScreen = new THREE.Mesh(
      new THREE.PlaneGeometry(0.2, 0.088),
      new THREE.MeshBasicMaterial({ map: this.pomoTexture })
    );
    pomoScreen.position.z = 0.047;
    const pomoBtn = new THREE.Mesh(
      new THREE.CylinderGeometry(0.022, 0.022, 0.018, 12),
      pbr.makeCeramic({ color: 0xef4444, roughness: 0.28 })
    );
    pomoBtn.position.set(0, 0.068, 0);
    pomoGroup.add(pomoBody, pomoScreen, pomoBtn);
    g.add(pomoGroup);
    this.registerBedroomInteractable(pomoGroup, 'pomodoro');
    this.bedroomPortableSpecs.push({
      id: 'pomodoro',
      name: 'Relógio Pomodoro',
      icon: '🍅',
      category: 'prop',
      mesh: pomoGroup,
      room: 'bedroom',
      pos: { x: -0.56, y: 0.88, z: -2.52 },
      rotY: 0.24,
      bottomOffset: 0.06,
      heldScale: 0.85,
      ghostSize: [0.24, 0.12, 0.1]
    });

    // 4) XÍCARA DE CAFÉ EM CERÂMICA PBR BRILHANTE + FUMACINHA (interactId: 'coffee')
    const coffeeGroup = new THREE.Group();
    coffeeGroup.position.set(0.58, 0.82, -2.18);

    const saucer = new THREE.Mesh(
      new THREE.CylinderGeometry(0.1, 0.08, 0.018, 18),
      pbr.makeCeramic({ color: 0xfaf5ef, roughness: 0.14 })
    );
    saucer.position.y = 0.009;
    const mugMat = pbr.makeCeramic({ color: 0xd97742, roughness: 0.16 });
    const mug = new THREE.Mesh(new THREE.CylinderGeometry(0.062, 0.055, 0.115, 18), mugMat);
    mug.position.y = 0.072;
    mug.castShadow = true;
    const handle = new THREE.Mesh(new THREE.TorusGeometry(0.032, 0.01, 8, 14), mugMat);
    handle.position.set(0.068, 0.075, 0);
    const espresso = new THREE.Mesh(
      new THREE.CylinderGeometry(0.054, 0.054, 0.008, 14),
      new THREE.MeshStandardMaterial({ color: 0x3b1f10, roughness: 0.1, metalness: 0.12 })
    );
    espresso.position.y = 0.126;

    const coffeeHit = new THREE.Mesh(
      new THREE.CylinderGeometry(0.14, 0.14, 0.24, 8),
      new THREE.MeshBasicMaterial({ visible: false })
    );
    coffeeHit.position.y = 0.11;
    coffeeGroup.add(saucer, mug, handle, espresso, coffeeHit);

    const steamMat = new THREE.MeshBasicMaterial({ color: 0xffffff, transparent: true, opacity: 0.42 });
    for (let i = 0; i < 6; i++) {
      const puff = new THREE.Mesh(new THREE.SphereGeometry(0.022, 6, 6), steamMat.clone());
      puff.userData = {
        phase: i / 6,
        offsetX: (Math.random() - 0.5) * 0.03,
        offsetZ: (Math.random() - 0.5) * 0.03
      };
      puff.position.set(0, 0.15, 0);
      coffeeGroup.add(puff);
      this.steamParticles.push(puff);
    }

    g.add(coffeeGroup);
    this.registerBedroomInteractable(coffeeGroup, 'coffee');
    this.bedroomPortableSpecs.push({
      id: 'coffee',
      name: 'Xícara de Café',
      icon: '☕',
      category: 'prop',
      mesh: coffeeGroup,
      room: 'bedroom',
      pos: { x: 0.58, y: 0.82, z: -2.18 },
      rotY: 0,
      bottomOffset: 0,
      heldScale: 0.95,
      heldOffset: [0, -0.05, 0],
      ghostSize: [0.2, 0.14, 0.2],
      useLabel: '☕ Beber',
      onConsume: () => {
        this.audio.playCoffeeSip();
        this.controls.triggerSipAnimation();
        this.showRoomToast('Ahhh... café quentinho direto da mão! ☕');
      }
    });

    // 5) CADERNO DE ATALHOS (interactId: 'notebook')
    const notebookGroup = new THREE.Group();
    notebookGroup.position.set(-0.68, 0.835, -2.18);
    notebookGroup.rotation.y = 0.18;

    const nbCover = new THREE.Mesh(
      new THREE.BoxGeometry(0.38, 0.022, 0.28),
      pbr.makeFabric({ color: 0x217346, repeat: [1, 1], roughness: 0.72 })
    );
    const nbPages = new THREE.Mesh(
      new THREE.BoxGeometry(0.35, 0.028, 0.25),
      new THREE.MeshStandardMaterial({ color: 0xfffbeb, roughness: 0.9 })
    );
    nbPages.position.y = 0.008;
    const nbSpine = new THREE.Mesh(new THREE.CylinderGeometry(0.014, 0.014, 0.26, 8), darkMetalMat);
    nbSpine.rotation.x = Math.PI / 2;
    nbSpine.position.y = 0.022;
    notebookGroup.add(nbCover, nbPages, nbSpine);
    g.add(notebookGroup);
    this.registerBedroomInteractable(notebookGroup, 'notebook');
    this.bedroomPortableSpecs.push({
      id: 'notebook',
      name: 'Caderno de Atalhos',
      icon: '📖',
      category: 'prop',
      mesh: notebookGroup,
      room: 'bedroom',
      pos: { x: -0.68, y: 0.835, z: -2.18 },
      rotY: 0.18,
      bottomOffset: 0.012,
      heldScale: 0.7,
      ghostSize: [0.38, 0.04, 0.28],
      useLabel: '📖 Abrir',
      onInspect: () => this.book.open()
    });

    // 6) BLOQUINHO DE DESAFIOS (interactId: 'challenges')
    const notepadGroup = new THREE.Group();
    notepadGroup.position.set(0.86, 0.836, -2.14);
    notepadGroup.rotation.y = -0.22;

    const padBase = new THREE.Mesh(
      new THREE.BoxGeometry(0.24, 0.03, 0.26),
      new THREE.MeshStandardMaterial({ color: 0xfde047, roughness: 0.85 })
    );
    const padHeader = new THREE.Mesh(
      new THREE.BoxGeometry(0.24, 0.032, 0.045),
      new THREE.MeshStandardMaterial({ color: 0xd97706, roughness: 0.7 })
    );
    padHeader.position.z = -0.105;
    const pencil = new THREE.Mesh(
      new THREE.CylinderGeometry(0.009, 0.009, 0.22, 6),
      new THREE.MeshStandardMaterial({ color: 0xef4444, roughness: 0.6 })
    );
    pencil.rotation.z = Math.PI / 2;
    pencil.rotation.y = 0.45;
    pencil.position.set(0.02, 0.024, 0.02);
    notepadGroup.add(padBase, padHeader, pencil);
    g.add(notepadGroup);
    this.registerBedroomInteractable(notepadGroup, 'challenges');
    this.bedroomPortableSpecs.push({
      id: 'challenges',
      name: 'Bloquinho de Desafios',
      icon: '📋',
      category: 'prop',
      mesh: notepadGroup,
      room: 'bedroom',
      pos: { x: 0.86, y: 0.836, z: -2.14 },
      rotY: -0.22,
      bottomOffset: 0.015,
      heldScale: 0.75,
      ghostSize: [0.24, 0.04, 0.26],
      useLabel: '📋 Abrir',
      onInspect: () => this.challenges.openModal()
    });

    // 7) CAIXA DE SOM BLUETOOTH NA MESA — QUARTO VIVO (interactId: 'speaker')
    const speakerGroup = new THREE.Group();
    speakerGroup.position.set(0.76, 0.82, -2.56);
    speakerGroup.rotation.y = -0.32;

    const spkBody = new THREE.Mesh(new THREE.BoxGeometry(0.22, 0.11, 0.095), darkMetalMat);
    spkBody.position.y = 0.055;
    spkBody.castShadow = true;
    const spkGrille = new THREE.Mesh(
      new THREE.BoxGeometry(0.19, 0.08, 0.01),
      pbr.makeFabric({ color: 0x475569, repeat: [2, 1], roughness: 0.85 })
    );
    spkGrille.position.set(0, 0.055, 0.048);
    this.speakerLedMat = new THREE.MeshStandardMaterial({
      color: 0x22c55e,
      emissive: 0x22c55e,
      emissiveIntensity: 1.1
    });
    const spkLed = new THREE.Mesh(new THREE.SphereGeometry(0.009, 8, 8), this.speakerLedMat);
    spkLed.position.set(0.08, 0.092, 0.05);
    const spkHit = new THREE.Mesh(
      new THREE.BoxGeometry(0.28, 0.18, 0.16),
      new THREE.MeshBasicMaterial({ visible: false })
    );
    spkHit.position.y = 0.07;
    speakerGroup.add(spkBody, spkGrille, spkLed, spkHit);
    g.add(speakerGroup);
    this.registerBedroomInteractable(speakerGroup, 'speaker');
    this.bedroomPortableSpecs.push({
      id: 'speaker',
      name: 'Caixa de Som',
      icon: '🔊',
      category: 'prop',
      mesh: speakerGroup,
      room: 'bedroom',
      pos: { x: 0.76, y: 0.82, z: -2.56 },
      rotY: -0.32,
      bottomOffset: 0,
      heldScale: 0.85,
      ghostSize: [0.22, 0.12, 0.1]
    });

    // 8) SUPORTE COM FONE DE OUVIDO + LIVROS EMPILHADOS (PORTÁTEIS V7)
    const hpGroup = new THREE.Group();
    hpGroup.position.set(-0.34, 0.82, -2.6);
    const hpBase = new THREE.Mesh(new THREE.CylinderGeometry(0.055, 0.06, 0.014, 14), silverMetalMat);
    hpBase.position.y = 0.007;
    const hpStem = new THREE.Mesh(new THREE.CylinderGeometry(0.01, 0.01, 0.24, 10), silverMetalMat);
    hpStem.position.y = 0.13;
    const hpBand = new THREE.Mesh(
      new THREE.TorusGeometry(0.075, 0.012, 8, 16, Math.PI),
      pbr.makeFabric({ color: 0x1e293b, roughness: 0.8 })
    );
    hpBand.position.set(0, 0.21, 0);
    for (const sx of [-0.074, 0.074]) {
      const cup = new THREE.Mesh(
        new THREE.CylinderGeometry(0.036, 0.036, 0.026, 12),
        pbr.makeMetal({ color: 0x217346, roughness: 0.32, metalness: 0.72 })
      );
      cup.rotation.z = Math.PI / 2;
      cup.position.set(sx, 0.18, 0);
      hpGroup.add(cup);
    }
    const hpHit = new THREE.Mesh(new THREE.BoxGeometry(0.22, 0.28, 0.18), new THREE.MeshBasicMaterial({ visible: false }));
    hpHit.position.y = 0.14;
    hpGroup.add(hpBase, hpStem, hpBand, hpHit);
    g.add(hpGroup);
    this.registerBedroomInteractable(hpGroup, 'headphones');
    this.bedroomPortableSpecs.push({
      id: 'headphones',
      name: 'Fone de Ouvido',
      icon: '🎧',
      category: 'prop',
      mesh: hpGroup,
      room: 'bedroom',
      pos: { x: -0.34, y: 0.82, z: -2.6 },
      rotY: 0,
      bottomOffset: 0,
      heldScale: 0.78,
      heldOffset: [0, -0.08, 0],
      ghostSize: [0.18, 0.26, 0.14]
    });

    // Pilha de livros de estudo portátil no canto esquerdo da mesa
    const deskBooksGroup = new THREE.Group();
    deskBooksGroup.position.set(-1.08, 0.82, -2.14);
    const deskBooks = [
      { y: 0.014, col: 0x1e40af, rot: 0.08 },
      { y: 0.044, col: 0x217346, rot: -0.05 },
      { y: 0.072, col: 0xd97706, rot: 0.14 }
    ];
    for (const bk of deskBooks) {
      const bm = new THREE.Mesh(
        new THREE.BoxGeometry(0.24, 0.028, 0.17),
        pbr.makeFabric({ color: bk.col, repeat: [1, 1], roughness: 0.76 })
      );
      bm.position.set(0, bk.y, 0);
      bm.rotation.y = bk.rot;
      bm.castShadow = true;
      deskBooksGroup.add(bm);
    }
    g.add(deskBooksGroup);
    this.registerBedroomInteractable(deskBooksGroup, 'desk_books');
    this.bedroomPortableSpecs.push({
      id: 'desk_books',
      name: 'Livros de Estudo',
      icon: '📚',
      category: 'prop',
      mesh: deskBooksGroup,
      room: 'bedroom',
      pos: { x: -1.08, y: 0.82, z: -2.14 },
      rotY: 0,
      bottomOffset: 0,
      heldScale: 0.78,
      ghostSize: [0.24, 0.1, 0.18]
    });

    // 9) RELÓGIO DE PAREDE 3D FUNCIONAL (HORA REAL DO DISPOSITIVO)
    const clockGroup = new THREE.Group();
    clockGroup.position.set(-2.15, 2.02, -3.17);
    const clockBezel = new THREE.Mesh(new THREE.CylinderGeometry(0.28, 0.28, 0.04, 24), woodMat);
    clockBezel.rotation.x = Math.PI / 2;
    clockBezel.castShadow = true;
    const clockFace = new THREE.Mesh(
      new THREE.CircleGeometry(0.25, 24),
      new THREE.MeshStandardMaterial({ map: createWallClockFaceTexture(), roughness: 0.45 })
    );
    clockFace.position.z = 0.022;

    const makeHand = (len, width, color, zOff) => {
      const pivot = new THREE.Group();
      pivot.position.z = zOff;
      const bar = new THREE.Mesh(
        new THREE.BoxGeometry(width, len, 0.008),
        new THREE.MeshStandardMaterial({ color, roughness: 0.4 })
      );
      bar.position.y = len / 2 - 0.02;
      pivot.add(bar);
      return pivot;
    };
    const hHand = makeHand(0.13, 0.016, 0x0f172a, 0.028);
    const mHand = makeHand(0.19, 0.011, 0x1e293b, 0.032);
    const sHand = makeHand(0.21, 0.005, 0xef4444, 0.036);
    const pin = new THREE.Mesh(new THREE.SphereGeometry(0.014, 10, 10), darkMetalMat);
    pin.position.z = 0.038;

    clockGroup.add(clockBezel, clockFace, hHand, mHand, sHand, pin);
    g.add(clockGroup);
    this.clockHands = { hour: hHand, minute: mHand, second: sHand };

    // =========================================================================
    // CAMA PBR INTERATIVA (DORMIR) + ESTANTE DE TROFÉUS 3D + PÔSTERES + PORTA
    // =========================================================================
    const bedGroup = new THREE.Group();
    const bedFrame = new THREE.Mesh(new THREE.BoxGeometry(1.55, 0.34, 2.25), woodMat);
    bedFrame.position.set(-2.82, 0.17, 0.6);
    bedFrame.castShadow = true;
    bedFrame.receiveShadow = true;
    const headboard = new THREE.Mesh(new THREE.BoxGeometry(0.1, 0.96, 1.55), woodMat);
    headboard.rotation.y = Math.PI / 2;
    headboard.position.set(-2.82, 0.56, -0.5);
    headboard.castShadow = true;

    const mattress = new THREE.Mesh(
      new THREE.BoxGeometry(1.46, 0.22, 2.15),
      pbr.makeFabric({ color: 0xf8fafc, repeat: [2, 3], roughness: 0.92 })
    );
    mattress.position.set(-2.82, 0.43, 0.6);
    const duvet = new THREE.Mesh(
      new THREE.BoxGeometry(1.5, 0.24, 1.48),
      pbr.makeFabric({ color: 0x4f7d68, repeat: [2, 2], roughness: 0.92 })
    );
    duvet.position.set(-2.82, 0.44, 0.94);
    duvet.castShadow = true;
    const blanket = new THREE.Mesh(
      new THREE.BoxGeometry(1.52, 0.25, 0.38),
      pbr.makeFabric({ color: 0xe6a145, repeat: [2, 1], roughness: 0.9 })
    );
    blanket.position.set(-2.82, 0.45, 1.44);
    const pillow1 = new THREE.Mesh(
      new THREE.BoxGeometry(0.56, 0.14, 0.34),
      pbr.makeFabric({ color: 0xfff8eb, repeat: [1, 1], roughness: 0.95 })
    );
    pillow1.position.set(-3.12, 0.6, -0.18);
    const pillow2 = pillow1.clone();
    pillow2.position.x = -2.5;
    bedGroup.add(bedFrame, headboard, mattress, duvet, blanket, pillow1, pillow2);
    g.add(bedGroup);
    this.registerBedroomInteractable(bedGroup, 'bed');
    this.addBedroomPlaceSurface(duvet);
    this.addBedroomCollider(-3.7, -1.9, -0.65, 1.85);

    // ESTANTE DE TROFÉUS 3D + QUADRO DE CERTIFICADO NA PAREDE DIREITA
    this.trophyShelf.buildIntoGroup(
      g,
      (obj, id) => this.registerBedroomInteractable(obj, id),
      (minX, maxX, minZ, maxZ) => this.addBedroomCollider(minX, maxX, minZ, maxZ)
    );

    // Pôsteres nítidos 512×640 com moldura
    const poster1 = new THREE.Mesh(
      new THREE.BoxGeometry(0.03, 0.94, 0.72),
      new THREE.MeshStandardMaterial({
        map: createPosterTexture('#fef3c7', '#f59e0b', 'COZY STUDY', 'LO-FI BEATS', ['Foco · Café · Excel']),
        roughness: 0.55
      })
    );
    poster1.position.set(-3.68, 1.85, 0.55);
    g.add(poster1);

    const poster2 = new THREE.Mesh(
      new THREE.BoxGeometry(0.72, 0.92, 0.03),
      new THREE.MeshStandardMaterial({
        map: createPosterTexture('#e2f2e9', '#217346', 'EXCEL PRO', '=PROCV(...;FALSO)', ['CTRL+B Salvar · F4 ($)']),
        roughness: 0.55
      })
    );
    poster2.position.set(2.35, 1.9, -3.17);
    g.add(poster2);

    // PORTA INTERATIVA PARA SALA DE ESTAR & COZINHA (PAREDE FRONTAL Z = 3.16)
    this.buildBedroomDoor(g);

    // LUMINÁRIA DE TETO DO QUARTO + 2 INTERRUPTORES ESTRATÉGICOS (PORTA E CAMA)
    this.buildBedroomCeilingLamp(g);
    this.buildBedroomSwitches(g);
  }

  buildBedroomCeilingLamp(parentGroup) {
    const fixture = new THREE.Group();
    fixture.position.set(0, 3.07, -0.2);

    const rimMat = this.pbr.makeMetal({ color: 0x334155, roughness: 0.3, metalness: 0.85 });
    const rim = new THREE.Mesh(new THREE.CylinderGeometry(0.31, 0.33, 0.045, 24), rimMat);
    fixture.add(rim);

    this.bedroomCeilingBulbMat = new THREE.MeshStandardMaterial({
      color: 0xfff8e7,
      emissive: 0xffe4b5,
      emissiveIntensity: 0.95,
      roughness: 0.25
    });
    const diffuser = new THREE.Mesh(
      new THREE.CylinderGeometry(0.26, 0.24, 0.035, 24),
      this.bedroomCeilingBulbMat
    );
    diffuser.position.y = -0.02;
    fixture.add(diffuser);

    parentGroup.add(fixture);
  }

  buildBedroomSwitches(parentGroup) {
    const specs = [
      // 1) Ao lado da porta do quarto (entrada/saída)
      { x: 0.78, y: 1.28, z: 3.16, rotY: Math.PI },
      // 2) Ao lado da cabeceira da cama / escrivaninha
      { x: -3.66, y: 1.22, z: -0.68, rotY: Math.PI / 2 }
    ];

    for (const s of specs) {
      const sw = new THREE.Group();
      sw.position.set(s.x, s.y, s.z);
      sw.rotation.y = s.rotY;

      const plate = new THREE.Mesh(
        new THREE.BoxGeometry(0.11, 0.16, 0.022),
        this.pbr.makeCeramic({ color: 0xf1f5f9, roughness: 0.25 })
      );
      sw.add(plate);

      const rocker = new THREE.Mesh(
        new THREE.BoxGeometry(0.052, 0.082, 0.022),
        this.pbr.makeCeramic({ color: 0xffffff, roughness: 0.18 })
      );
      rocker.position.z = 0.012;
      sw.add(rocker);

      const ledMat = new THREE.MeshStandardMaterial({
        color: 0x22c55e,
        emissive: 0x22c55e,
        emissiveIntensity: 0.65
      });
      const led = new THREE.Mesh(new THREE.BoxGeometry(0.026, 0.008, 0.006), ledMat);
      led.position.set(0, 0.058, 0.014);
      sw.add(led);

      const hit = new THREE.Mesh(
        new THREE.BoxGeometry(0.38, 0.46, 0.24),
        new THREE.MeshBasicMaterial({ visible: false })
      );
      hit.position.z = 0.05;
      sw.add(hit);

      parentGroup.add(sw);
      this.registerBedroomInteractable(sw, 'switch_bedroom');
      this.bedroomSwitches.push({ rocker, ledMat });
    }
    this.syncBedroomSwitches();
  }

  syncBedroomSwitches() {
    for (const sw of this.bedroomSwitches) {
      sw.rocker.rotation.x = this.bedroomLightOn ? -0.22 : 0.22;
      sw.ledMat.color.setHex(this.bedroomLightOn ? 0x22c55e : 0xf59e0b);
      sw.ledMat.emissive.setHex(this.bedroomLightOn ? 0x22c55e : 0xf59e0b);
      sw.ledMat.emissiveIntensity = this.bedroomLightOn ? 0.55 : 1.15;
    }
  }

  buildBedroomDoor(parentGroup) {
    const doorGroup = new THREE.Group();
    doorGroup.position.set(0, 0, 3.16);
    doorGroup.rotation.y = Math.PI;

    const woodDoor = this.pbr.makeWood({ color: 0x8b5e3c, repeat: [1, 2], roughness: 0.58 });
    const frameMat = this.pbr.makeWood({ color: 0x5c3a21, repeat: [1, 2], roughness: 0.65 });
    const handleMat = this.pbr.makeMetal({ color: 0xe2c06b, roughness: 0.24, metalness: 0.92 });

    const leaf = new THREE.Mesh(new THREE.BoxGeometry(1.02, 2.18, 0.06), woodDoor);
    leaf.position.y = 1.09;
    leaf.castShadow = true;
    doorGroup.add(leaf);

    const topF = new THREE.Mesh(new THREE.BoxGeometry(1.16, 0.08, 0.1), frameMat);
    topF.position.y = 2.22;
    doorGroup.add(topF);
    for (const sx of [-0.54, 0.54]) {
      const sideF = new THREE.Mesh(new THREE.BoxGeometry(0.08, 2.22, 0.1), frameMat);
      sideF.position.set(sx, 1.11, 0);
      doorGroup.add(sideF);
    }

    const knob = new THREE.Mesh(new THREE.SphereGeometry(0.045, 12, 12), handleMat);
    knob.position.set(0.38, 1.04, 0.06);
    doorGroup.add(knob);

    // Plaquinha "SALA & COZINHA →"
    const signCanvas = document.createElement('canvas');
    signCanvas.width = 256;
    signCanvas.height = 64;
    const sctx = signCanvas.getContext('2d');
    sctx.fillStyle = '#1e293b';
    sctx.fillRect(0, 0, 256, 64);
    sctx.strokeStyle = '#fbbf24';
    sctx.lineWidth = 4;
    sctx.strokeRect(4, 4, 248, 56);
    sctx.fillStyle = '#fef3c7';
    sctx.font = 'bold 20px sans-serif';
    sctx.textAlign = 'center';
    sctx.fillText('SALA & COZINHA →', 128, 40);
    const signTex = new THREE.CanvasTexture(signCanvas);
    signTex.colorSpace = THREE.SRGBColorSpace;
    const sign = new THREE.Mesh(
      new THREE.PlaneGeometry(0.52, 0.13),
      new THREE.MeshStandardMaterial({ map: signTex, roughness: 0.4 })
    );
    sign.position.set(0, 1.56, 0.036);
    doorGroup.add(sign);

    parentGroup.add(doorGroup);
    this.registerBedroomInteractable(doorGroup, 'door_to_living');
  }

  /* ========================================================================
     TRANSIÇÃO SEGURA ENTRE CÔMODOS (QUARTO <-> SALA & COZINHA)
     Mantém estritamente 1 cômodo visível na GPU e isola colisões AABB
     ======================================================================== */
  transitionToRoom(targetRoom) {
    if (this.isTransitioningRoom || targetRoom === this.activeRoom) return;
    this.isTransitioningRoom = true;
    this.audio.playDoorTransition();
    this.controls.setEnabled(false);

    const fadeEl = document.getElementById('room-fade-overlay');
    fadeEl?.classList.add('visible');

    setTimeout(() => {
      const toLiving = targetRoom === 'living-kitchen';
      this.bedroomGroup.visible = !toLiving;
      this.livingKitchen.group.visible = toLiving;
      this.activeRoom = targetRoom;

      if (toLiving) {
        this.controls.setRoomData({
          interactables: this.livingKitchen.interactables,
          colliders: this.livingKitchen.colliders,
          bounds: this.livingKitchen.bounds
        });
        this.controls.setPose(this.livingKitchen.spawnPose);
      } else {
        this.controls.setRoomData({
          interactables: this.interactables,
          colliders: this.colliders,
          bounds: this.bedroomBounds
        });
        this.controls.setPose({ pos: { x: 0, y: 1.54, z: 2.22 }, yaw: 0, pitch: -0.12 });
      }

      const badge = document.getElementById('room-name-badge');
      if (badge) {
        badge.textContent = toLiving ? '🛋️ Sala & Cozinha' : '🏠 Quarto';
      }

      this.applyLightingAndWeather();

      setTimeout(() => {
        fadeEl?.classList.remove('visible');
        this.controls.setEnabled(true);
        this.isTransitioningRoom = false;
        this.showRoomToast(
          toLiving
            ? '🛋️ Bem-vindo à Sala e Cozinha! Passe um café na bancada ou veja a TV.'
            : '🏠 De volta ao Quarto de Estudos!'
        );
      }, 175);
    }, 185);
  }

  /* ========================================================================
     RELÓGIO DE PAREDE 3D & LED DA CAIXA DE SOM (QUARTO VIVO)
     ======================================================================== */
  updateWallClock() {
    if (!this.clockHands) return;
    const now = new Date();
    const sec = now.getSeconds();
    const min = now.getMinutes() + sec / 60;
    const hr = (now.getHours() % 12) + min / 60;

    this.clockHands.second.rotation.z = -(sec / 60) * Math.PI * 2;
    this.clockHands.minute.rotation.z = -(min / 60) * Math.PI * 2;
    this.clockHands.hour.rotation.z = -(hr / 12) * Math.PI * 2;
  }

  updateSpeakerLed() {
    if (!this.speakerLedMat) return;
    const playing = !this.audio.bgmUserPaused;
    this.speakerLedMat.color.setHex(playing ? 0x22c55e : 0xf59e0b);
    this.speakerLedMat.emissive.setHex(playing ? 0x22c55e : 0xf59e0b);
    this.speakerLedMat.emissiveIntensity = playing ? 1.2 : 0.35;
  }

  /* ========================================================================
     MONITOR 3D DINÂMICO — ESPELHA O DESKOS OU A PLANILHA/GRÁFICO NO EXCEL
     ======================================================================== */
  updateMonitorFromExcel(workbook, mode = this.monitorMode) {
    const ctx = this.monitorCtx;
    if (!ctx) return;

    if (mode === 'deskos' || !workbook) {
      const grad = ctx.createLinearGradient(0, 0, 384, 240);
      grad.addColorStop(0, '#1e3a5f');
      grad.addColorStop(0.55, '#2b5876');
      grad.addColorStop(1, '#4e4376');
      ctx.fillStyle = grad;
      ctx.fillRect(0, 0, 384, 240);

      ctx.fillStyle = 'rgba(253, 230, 138, 0.22)';
      ctx.beginPath();
      ctx.arc(308, 72, 46, 0, Math.PI * 2);
      ctx.fill();

      ctx.fillStyle = '#217346';
      ctx.fillRect(22, 22, 34, 34);
      ctx.fillStyle = '#ffffff';
      ctx.font = 'bold 18px sans-serif';
      ctx.fillText('X', 33, 46);
      ctx.font = 'bold 10px sans-serif';
      ctx.fillText('Excel', 25, 68);

      ctx.fillStyle = '#f59e0b';
      ctx.fillRect(22, 86, 34, 28);
      ctx.fillStyle = '#fbbf24';
      ctx.fillRect(22, 82, 16, 6);
      ctx.fillStyle = '#ffffff';
      ctx.font = 'bold 9px sans-serif';
      ctx.fillText('Arquivos', 19, 126);

      ctx.fillStyle = 'rgba(255,255,255,0.65)';
      ctx.font = 'bold 14px sans-serif';
      ctx.fillText('DeskOS', 164, 120);
      ctx.font = '10px sans-serif';
      ctx.fillText('Ambiente de Estudos Excel PT-BR', 112, 138);

      ctx.fillStyle = 'rgba(15, 23, 42, 0.92)';
      ctx.fillRect(0, 212, 384, 28);
      ctx.fillStyle = '#22c55e';
      ctx.fillRect(8, 217, 48, 18);
      ctx.fillStyle = '#ffffff';
      ctx.font = 'bold 10px sans-serif';
      ctx.fillText('Iniciar', 16, 229);

      const now = new Date();
      const clock = `${String(now.getHours()).padStart(2, '0')}:${String(now.getMinutes()).padStart(2, '0')}`;
      ctx.fillText(clock, 340, 229);

      this.monitorTexture.needsUpdate = true;
      return;
    }

    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, 384, 240);

    ctx.fillStyle = '#217346';
    ctx.fillRect(0, 0, 384, 28);
    ctx.fillStyle = '#ffffff';
    ctx.font = 'bold 12px sans-serif';
    const title = workbook ? `${workbook.name}.xlsx — Excel` : 'Excel — Sem pasta aberta';
    ctx.fillText(title.slice(0, 44), 10, 18);

    ctx.fillStyle = '#f3f3f3';
    ctx.fillRect(0, 28, 384, 22);
    ctx.fillStyle = '#d4d4d4';
    ctx.fillRect(0, 50, 384, 1);

    const sheet = workbook?.sheets?.[workbook.activeSheetIndex] || null;
    if (!sheet) {
      ctx.fillStyle = '#e2e8f0';
      ctx.fillRect(0, 51, 384, 170);
      ctx.fillStyle = '#475569';
      ctx.font = 'bold 13px sans-serif';
      ctx.fillText('Nenhuma pasta aberta', 112, 140);
    } else if (sheet.type === 'chart') {
      ctx.fillStyle = '#f8fafc';
      ctx.fillRect(0, 51, 384, 170);
      ctx.fillStyle = '#0f172a';
      ctx.font = 'bold 11px sans-serif';
      ctx.fillText((sheet.chart?.title || 'Gráfico').slice(0, 40), 74, 72);

      if (sheet.chart?.type === 'pie') {
        const colors = ['#4472c4', '#ed7d31', '#10b981', '#f59e0b', '#8b5cf6'];
        const fracs = [0.34, 0.24, 0.16, 0.14, 0.12];
        let ang = -Math.PI / 2;
        fracs.forEach((f, i) => {
          ctx.beginPath();
          ctx.moveTo(192, 144);
          ctx.arc(192, 144, 54, ang, ang + f * Math.PI * 2);
          ctx.closePath();
          ctx.fillStyle = colors[i];
          ctx.fill();
          ang += f * Math.PI * 2;
        });
      } else if (sheet.chart?.type === 'line') {
        const pts = [176, 182, 154, 168, 146, 134, 152, 126, 118, 106, 94, 84];
        ctx.strokeStyle = '#2563eb';
        ctx.lineWidth = 3;
        ctx.beginPath();
        pts.forEach((y, i) => {
          const x = 38 + i * 28;
          if (i === 0) ctx.moveTo(x, y);
          else ctx.lineTo(x, y);
        });
        ctx.stroke();
      } else {
        const heights = [76, 98, 84, 62, 72, 58, 52, 66];
        heights.forEach((h, i) => {
          ctx.fillStyle = '#4472c4';
          ctx.fillRect(42 + i * 38, 198 - h, 22, h);
        });
      }
      ctx.strokeStyle = '#94a3b8';
      ctx.lineWidth = 1;
      ctx.beginPath();
      ctx.moveTo(32, 198);
      ctx.lineTo(352, 198);
      ctx.stroke();
    } else {
      const colW = 72;
      const rowH = 24;
      const startX = 24;
      const startY = 52;

      ctx.fillStyle = '#eef2f6';
      ctx.fillRect(0, startY, 384, 18);
      ctx.fillStyle = '#475569';
      ctx.font = 'bold 10px monospace';
      for (let c = 0; c < 5; c++) {
        ctx.fillText(String.fromCharCode(65 + c), startX + c * colW + 30, startY + 13);
      }

      for (let r = 1; r <= 6; r++) {
        const y = startY + 18 + (r - 1) * rowH;
        ctx.fillStyle = '#eef2f6';
        ctx.fillRect(0, y, startX, rowH);
        ctx.fillStyle = '#475569';
        ctx.font = 'bold 9px monospace';
        ctx.fillText(String(r), 8, y + 15);

        for (let c = 0; c < 5; c++) {
          const x = startX + c * colW;
          const cellId = `${String.fromCharCode(65 + c)}${r}`;
          const style = sheet.styles?.[cellId] || {};

          if (style.bg) {
            ctx.fillStyle = style.bg;
            ctx.fillRect(x, y, colW, rowH);
          }

          ctx.strokeStyle = '#d8dee6';
          ctx.lineWidth = 1;
          ctx.strokeRect(x, y, colW, rowH);

          const ev = evaluateCell(cellId, sheet, new Set(), workbook);
          let text = ev.ok ? String(ev.value ?? '') : ev.error;
          if (ev.ok && (style.currency || (sheet.datasetId && c === 2 && r > 1)) && text !== '') {
            const n = parsePtBrNumber(text);
            if (!Number.isNaN(n)) text = formatPtBrNumber(n, { currency: true });
          }

          if (text) {
            ctx.fillStyle = style.color || '#1f2328';
            ctx.font = `${style.bold ? 'bold ' : ''}10px sans-serif`;
            ctx.fillText(text.slice(0, 11), x + 4, y + 15);
          }
        }
      }
    }

    ctx.fillStyle = '#217346';
    ctx.fillRect(0, 220, 384, 20);
    ctx.fillStyle = '#ffffff';
    ctx.font = 'bold 10px sans-serif';
    ctx.fillText(sheet ? `Aba: ${sheet.name}  |  Zoom: ${sheet.zoom || 100}%` : 'Pronto', 10, 234);

    this.monitorTexture.needsUpdate = true;
  }

  /* ========================================================================
     ILUMINAÇÃO DIA/NOITE + PMREMGenerator + CLIMA + QUALIDADE (ECO/ALTO/ULTRA)
     ======================================================================== */
  applyLightingAndWeather() {
    const key = this.isNight
      ? (this.isRaining ? 'nightRain' : 'nightClear')
      : (this.isRaining ? 'dayRain' : 'dayClear');

    this.windowPaneMat.map = this.skyTextures[key];
    this.windowPaneMat.needsUpdate = true;
    this.rainOverlayMesh.visible = this.isRaining;

    const isEco = this.quality === 'eco';
    const isUltra = this.quality === 'ultra';

    // Ambiente PBR reflexivo via PMREMGenerator (desativado no Eco para máxima bateria; ativo no Alto/Ultra)
    const envTex = isEco ? null : this.pbr.getEnvMap(this.isNight);
    this.scene.environment = envTex;

    const ultraBoost = isUltra ? 1.25 : 1.0;

    if (this.isNight) {
      this.scene.background = new THREE.Color(this.isRaining ? 0x0a1020 : 0x0f172a);
      this.hemiLight.color.setHex(0x64748b);
      this.hemiLight.groundColor.setHex(0x1e293b);
      this.hemiLight.intensity = isEco
        ? (this.isRaining ? 0.48 : 0.58)
        : (this.isRaining ? 0.36 : 0.48);
      this.sunLight.color.setHex(0x93c5fd);
      this.sunLight.intensity = this.isRaining ? 0.14 : (isUltra ? 0.38 : 0.32);
      this.screenLight.intensity = isEco ? 0 : (isUltra ? 0.88 : 0.72);
      this.lightShaftMat.color.setHex(0x93c5fd);
      this.lightShaftMat.opacity = (this.isRaining ? 0.08 : 0.22) * ultraBoost;
    } else {
      this.scene.background = new THREE.Color(this.isRaining ? 0x94a3b8 : 0xdbeafe);
      this.hemiLight.color.setHex(this.isRaining ? 0xcbd5e1 : 0xfff4e0);
      this.hemiLight.groundColor.setHex(0x6b4f3a);
      this.hemiLight.intensity = isEco
        ? (this.isRaining ? 0.76 : 0.96)
        : (this.isRaining ? 0.66 : 0.88);
      this.sunLight.color.setHex(this.isRaining ? 0xcbd5e1 : 0xffe6b3);
      this.sunLight.intensity = this.isRaining ? 0.45 : (isUltra ? 1.28 : 1.2);
      this.screenLight.intensity = isEco ? 0 : 0.24;
      this.lightShaftMat.color.setHex(0xffe8a3);
      this.lightShaftMat.opacity = (this.isRaining ? 0.06 : 0.46) * ultraBoost;
    }
    this.sunLight.visible = this.sunLight.intensity > 0.01;
    this.screenLight.visible = this.screenLight.intensity > 0.01;

    // Lâmpada de Teto do Quarto (controlada pelos interruptores do Quarto — sem cubemap shadow 6-pass!)
    if (this.bedroomCeilingLight) {
      const ceilBase = this.isNight
        ? (isEco ? 2.85 : isUltra ? 2.75 : 2.55)
        : (isEco ? 0.92 : 0.82);
      this.bedroomCeilingLight.intensity = this.bedroomLightOn ? ceilBase : 0;
      this.bedroomCeilingLight.visible = this.bedroomCeilingLight.intensity > 0.01;
      this.bedroomCeilingLight.castShadow = false;
    }
    if (this.bedroomCeilingBulbMat) {
      this.bedroomCeilingBulbMat.emissiveIntensity = this.bedroomLightOn
        ? (this.isNight ? (isUltra ? 1.5 : 1.25) : 0.65)
        : 0.04;
      this.bedroomCeilingBulbMat.color.setHex(this.bedroomLightOn ? 0xfff8e7 : 0x94a3b8);
    }

    // Abajur independente
    this.lampLight.intensity = this.lampOn ? (this.isNight ? (isUltra ? 2.3 : 2.0) : (isEco ? 0 : 0.85)) : 0;
    this.lampLight.visible = this.lampLight.intensity > 0.01;
    this.lampShadeMat.emissiveIntensity = this.lampOn ? (this.isNight ? (isUltra ? 1.38 : 1.2) : 0.55) : 0.04;

    // Sincroniza Sala + Cozinha com o mesmo ciclo Dia/Noite, Chuva e Qualidade
    this.livingKitchen?.applyLightingAndWeather({ isNight: this.isNight, isRaining: this.isRaining });
    this.requestShadowBake();

    // Atualiza HUD
    const dnIcon = document.getElementById('day-night-icon');
    const dnLbl = document.getElementById('day-night-label');
    if (dnIcon) dnIcon.textContent = this.isNight ? '🌙' : '☀️';
    if (dnLbl) dnLbl.textContent = this.isNight ? 'Noite' : 'Dia';

    const wIcon = document.getElementById('weather-icon');
    const wLbl = document.getElementById('weather-label');
    if (wIcon) wIcon.textContent = this.isRaining ? '🌧️' : '🌤️';
    if (wLbl) wLbl.textContent = this.isRaining ? 'Chuva' : 'Limpo';
  }

  applyQuality(mode, showToast = true) {
    const valid = QUALITY_CONFIG[mode] ? mode : 'high';
    this.quality = valid;
    this.ecoMode = valid === 'eco';
    const cfg = QUALITY_CONFIG[valid];

    try {
      localStorage.setItem(QUALITY_STORAGE_KEY, valid);
      localStorage.setItem(ECO_STORAGE_KEY, this.ecoMode ? '1' : '0');
    } catch {
      // ignora
    }

    if (this.renderer) {
      this.renderer.setPixelRatio(Math.min(window.devicePixelRatio || 1, cfg.maxDpr));
      this.renderer.shadowMap.enabled = Boolean(cfg.shadows);
      this.renderer.toneMappingExposure = cfg.exposure;
      this.renderer.setSize(window.innerWidth, window.innerHeight, false);
    }

    if (this.sunLight) {
      this.sunLight.castShadow = Boolean(cfg.shadows);
      if (this.sunLight.shadow && this.sunLight.shadow.mapSize.x !== cfg.shadowSize) {
        this.sunLight.shadow.mapSize.set(cfg.shadowSize, cfg.shadowSize);
        if (this.sunLight.shadow.map) {
          this.sunLight.shadow.map.dispose();
          this.sunLight.shadow.map = null;
        }
      }
    }

    this.pbr?.setQualityDetail?.(valid);
    this.pbr?.setAnisotropy?.(cfg.anisotropy, cfg.trilinear);
    if (this.lightShaft) this.lightShaft.visible = cfg.lightShaft;
    this.dustParticles.forEach((m, idx) => {
      m.visible = idx < cfg.dustCount;
    });

    this.livingKitchen?.applyQuality(valid);
    this.applyLightingAndWeather();
    this.requestShadowBake();

    const btn = document.getElementById('btn-quality-mode');
    const icon = document.getElementById('quality-icon');
    const lbl = document.getElementById('quality-label');
    btn?.setAttribute('data-quality', valid);
    if (icon) icon.textContent = cfg.icon;
    if (lbl) lbl.textContent = cfg.label;

    if (showToast) {
      this.showRoomToast(cfg.toast);
    }
  }

  cycleQuality() {
    const order = ['eco', 'high', 'ultra'];
    const next = order[(order.indexOf(this.quality) + 1) % order.length];
    this.applyQuality(next, true);
  }

  toggleFpsCounter() {
    this.showFps = !this.showFps;
    try {
      localStorage.setItem(FPS_STORAGE_KEY, this.showFps ? '1' : '0');
    } catch {
      // ignora
    }
    this.applyFpsBadgeVisibility();
    this.showRoomToast(this.showFps ? 'Contador de FPS ativado 📊' : 'Contador de FPS oculto');
  }

  applyFpsBadgeVisibility() {
    const badge = document.getElementById('fps-badge');
    const btn = document.getElementById('btn-fps-toggle');
    badge?.classList.toggle('hidden', !this.showFps);
    btn?.setAttribute('aria-pressed', String(this.showFps));
  }

  /* ========================================================================
     TIMER POMODORO NA MESA (3D + HUD + EXCEL)
     ======================================================================== */
  formatTime(sec) {
    const m = Math.floor(sec / 60);
    const s = sec % 60;
    return `${String(m).padStart(2, '0')}:${String(s).padStart(2, '0')}`;
  }

  redrawPomodoroClock() {
    const str = this.formatTime(this.pomodoro.remaining);

    const ctx = this.pomoCtx;
    if (ctx) {
      ctx.fillStyle = '#0f172a';
      ctx.fillRect(0, 0, 160, 80);
      ctx.strokeStyle = this.pomodoro.mode === 'focus' ? '#22c55e' : '#f59e0b';
      ctx.lineWidth = 4;
      ctx.strokeRect(4, 4, 152, 72);

      ctx.fillStyle = this.pomodoro.mode === 'focus' ? '#4ade80' : '#fbbf24';
      ctx.font = 'bold 12px sans-serif';
      ctx.textAlign = 'center';
      ctx.fillText(this.pomodoro.mode === 'focus' ? 'FOCO' : 'PAUSA', 80, 22);

      ctx.fillStyle = '#f8fafc';
      ctx.font = 'bold 34px monospace';
      ctx.fillText(str, 80, 60);
      this.pomoTexture.needsUpdate = true;
    }

    const roomEl = document.getElementById('room-pomo-time');
    const pcEl = document.getElementById('pc-pomo-time');
    const deskosEl = document.getElementById('deskos-pomo-time');
    const pcBtn = document.getElementById('btn-pc-pomodoro');
    const bigEl = document.getElementById('pomo-big-time');
    const badgeEl = document.getElementById('pomo-mode-badge');
    const startBtn = document.getElementById('btn-pomo-start');

    if (roomEl) roomEl.textContent = str;
    if (pcEl) pcEl.textContent = str;
    if (deskosEl) deskosEl.textContent = str;
    pcBtn?.classList.toggle('running', this.pomodoro.running);
    if (bigEl) bigEl.textContent = str;
    if (badgeEl) {
      badgeEl.textContent = this.pomodoro.mode === 'focus' ? 'Foco · 25 min' : 'Pausa · 5 min';
      badgeEl.classList.toggle('break', this.pomodoro.mode === 'break');
    }
    if (startBtn) startBtn.textContent = this.pomodoro.running ? 'Pausar' : 'Iniciar';
  }

  bindPomodoroUi() {
    const pop = document.getElementById('pomodoro-popover');
    const btnRoom = document.getElementById('btn-room-pomodoro');
    const btnPc = document.getElementById('btn-pc-pomodoro');
    const btnDesk = document.getElementById('btn-deskos-pomodoro');

    const togglePop = (e) => {
      e?.stopPropagation();
      this.audio.playClick();
      document.getElementById('audio-popover')?.classList.add('hidden');
      pop?.classList.toggle('hidden');
      this.redrawPomodoroClock();
    };

    btnRoom?.addEventListener('click', togglePop);
    btnPc?.addEventListener('click', togglePop);

    document.addEventListener('pointerdown', (e) => {
      if (!pop || pop.classList.contains('hidden')) return;
      if (
        !pop.contains(e.target) &&
        e.target !== btnRoom &&
        e.target !== btnPc &&
        e.target !== btnDesk &&
        !btnRoom?.contains(e.target) &&
        !btnPc?.contains(e.target) &&
        !btnDesk?.contains(e.target)
      ) {
        pop.classList.add('hidden');
      }
    });

    document.getElementById('btn-pomo-start')?.addEventListener('click', () => {
      this.audio.playClick();
      this.togglePomodoroRun();
    });

    document.getElementById('btn-pomo-reset')?.addEventListener('click', () => {
      this.audio.playClick();
      this.stopPomodoroTimer();
      this.pomodoro.remaining = this.pomodoro.mode === 'focus' ? 25 * 60 : 5 * 60;
      this.redrawPomodoroClock();
    });

    document.getElementById('btn-pomo-switch')?.addEventListener('click', () => {
      this.audio.playClick();
      this.stopPomodoroTimer();
      this.pomodoro.mode = this.pomodoro.mode === 'focus' ? 'break' : 'focus';
      this.pomodoro.remaining = this.pomodoro.mode === 'focus' ? 25 * 60 : 5 * 60;
      this.redrawPomodoroClock();
    });
  }

  togglePomodoroRun() {
    if (this.pomodoro.running) {
      this.stopPomodoroTimer();
    } else {
      this.pomodoro.running = true;
      this.pomodoro.intervalId = setInterval(() => {
        if (this.pomodoro.remaining > 0) {
          this.pomodoro.remaining -= 1;
          this.redrawPomodoroClock();
        } else {
          this.stopPomodoroTimer();
          this.audio.playPomodoroBell();
          const nextMode = this.pomodoro.mode === 'focus' ? 'break' : 'focus';
          this.pomodoro.mode = nextMode;
          this.pomodoro.remaining = nextMode === 'focus' ? 25 * 60 : 5 * 60;
          this.redrawPomodoroClock();
          const msg = nextMode === 'break'
            ? '🍅 Tempo de foco concluído! Faça uma pausa de 5 min e tome um café.'
            : '🍅 Pausa finalizada! Pronto para mais 25 min de Excel.';
          this.showRoomToast(msg);
          this.excel.showToast(msg);
          this.deskos?.showToast(msg);
        }
      }, 1000);
    }
    this.redrawPomodoroClock();
  }

  stopPomodoroTimer() {
    this.pomodoro.running = false;
    if (this.pomodoro.intervalId) {
      clearInterval(this.pomodoro.intervalId);
      this.pomodoro.intervalId = null;
    }
  }

  /* ========================================================================
     HUD DO QUARTO 3D E INTERAÇÕES
     ======================================================================== */
  bindRoomHud() {
    document.getElementById('btn-dismiss-portrait')?.addEventListener('click', () => {
      document.getElementById('portrait-guard')?.classList.add('dismissed');
    });

    document.getElementById('btn-day-night')?.addEventListener('click', () => {
      this.audio.playClick();
      this.isNight = !this.isNight;
      if (this.isNight) this.lampOn = true;
      this.applyLightingAndWeather();
      this.showRoomToast(this.isNight ? 'Modo Noite ativado · Abajur aceso 🌙' : 'Modo Dia ativado · Sol na janela ☀️');
    });

    document.getElementById('btn-weather')?.addEventListener('click', () => {
      this.audio.playClick();
      this.isRaining = !this.isRaining;
      this.applyLightingAndWeather();
      this.audio.setRainEnabled(this.isRaining);
      this.showRoomToast(
        this.isRaining
          ? 'Chuva na janela ativada · Som ambiente suave 🌧️'
          : 'Tempo limpo novamente 🌤️'
      );
    });

    document.getElementById('btn-quality-mode')?.addEventListener('click', () => {
      this.audio.playClick();
      this.cycleQuality();
    });

    document.getElementById('btn-fps-toggle')?.addEventListener('click', () => {
      this.audio.playClick();
      this.toggleFpsCounter();
    });

    document.getElementById('btn-reset-objects')?.addEventListener('click', () => {
      this.audio.playClick();
      this.inventory?.resetAllPositions();
      document.getElementById('audio-popover')?.classList.add('hidden');
    });
  }

  bindResize() {
    window.addEventListener('resize', () => {
      const w = window.innerWidth;
      const h = window.innerHeight;
      this.camera.aspect = w / h;
      this.camera.updateProjectionMatrix();
      this.renderer?.setSize(w, h, false);
    });
  }

  getDynamicInteractLabel(id) {
    if (id === 'fridge_door') {
      return this.livingKitchen?.fridgeOpen ? 'Geladeira · Fechar Porta' : 'Geladeira · Abrir Porta';
    }
    if (id === 'bed') {
      return this.isNight ? 'Cama · Dormir até Amanhecer' : 'Cama · Tirar Cochilo (Noite)';
    }
    if (id && id.startsWith('printed_sheet_')) {
      const doc = this.printer?.getDoc(id);
      return doc ? `📄 ${doc.workbookName} (${doc.sheetName}) · Ler` : '📄 Folha Impressa · Ler';
    }
    return null;
  }

  sleepOnBed() {
    if (this.isSleeping || this.isTransitioningRoom) return;
    this.isSleeping = true;
    this.audio.playSleepChime();
    this.controls.setEnabled(false);

    const fadeEl = document.getElementById('room-fade-overlay');
    const sleepText = document.getElementById('sleep-overlay-text');
    if (sleepText) {
      sleepText.textContent = this.isNight ? '💤 Dormindo até o amanhecer...' : '💤 Descansando até anoitecer...';
      sleepText.classList.remove('hidden');
    }
    fadeEl?.classList.add('visible');

    setTimeout(() => {
      this.isNight = !this.isNight;
      if (this.isNight) {
        this.lampOn = true;
        this.bedroomLightOn = true;
        this.syncBedroomSwitches();
      }
      const restocked = this.inventory?.restockConsumedFoods() || 0;
      this.applyLightingAndWeather();
      this.controls.refreshInteractUi();

      setTimeout(() => {
        fadeEl?.classList.remove('visible');
        sleepText?.classList.add('hidden');
        this.controls.setEnabled(true);
        this.isSleeping = false;

        if (!this.isNight) {
          this.showRoomToast(
            restocked > 0
              ? `☀️ Bom dia! Você descansou bem e ${restocked} alimento(s) foram reabastecidos na geladeira.`
              : '☀️ Bom dia! Novo dia aconchegante para estudar Excel.'
          );
        } else {
          this.showRoomToast(
            restocked > 0
              ? `🌙 Boa noite! Clima aconchegante e ${restocked} alimento(s) reabastecidos na geladeira.`
              : '🌙 Boa noite! Hora de estudar no clima aconchegante.'
          );
        }
      }, 480);
    }, 520);
  }

  handleObjectInteract(id) {
    if (id === 'pc') {
      this.audio.playClick();
      this.enterPcMode(false, { target: 'deskos' });
    } else if (id === 'coffee') {
      this.audio.playCoffeeSip();
      this.controls.triggerSipAnimation();
      this.showRoomToast(
        this.coffeeFresh
          ? '☕ Mmm... café fresquinho recém-passado na cozinha! Energia total!'
          : 'Ahhh... café quentinho! Pronto para as planilhas ☕'
      );
    } else if (id === 'notebook') {
      this.book.open();
    } else if (id === 'challenges') {
      this.challenges.openModal();
    } else if (id === 'lamp') {
      this.audio.playLampSwitch();
      this.lampOn = !this.lampOn;
      this.applyLightingAndWeather();
      this.showRoomToast(this.lampOn ? 'Abajur ligado 💡' : 'Abajur desligado');
    } else if (id === 'window' || id === 'living_window') {
      this.audio.playClick();
      this.isNight = !this.isNight;
      if (this.isNight) this.lampOn = true;
      this.applyLightingAndWeather();
      this.showRoomToast(this.isNight ? 'Anoiteceu lá fora 🌙' : 'Amanheceu lá fora ☀️');
    } else if (id === 'pomodoro') {
      this.audio.playClick();
      document.getElementById('pomodoro-popover')?.classList.remove('hidden');
      this.redrawPomodoroClock();
    } else if (id === 'trophies') {
      this.trophyShelf.openModal();
    } else if (id === 'speaker') {
      const playing = this.audio.toggleBgm();
      this.audio.playClick();
      this.updateSpeakerLed();
      const cur = this.audio.getCurrentTrack();
      this.showRoomToast(
        playing
          ? `🔊 Caixa de Som · Tocando "${cur?.name || 'Lo-fi'}" 🎵`
          : '🔇 Caixa de Som · Música pausada'
      );
    } else if (id === 'headphones') {
      this.audio.playClick();
      this.showRoomToast('🎧 Fone de ouvido pronto! Toque em ✋ Pegar para mover na bancada.');
    } else if (id === 'desk_books') {
      this.audio.playPageFlip();
      this.showRoomToast('📚 Livros de Excel! Toque em ✋ Pegar para reorganizar onde quiser.');
    } else if (id === 'bed') {
      this.sleepOnBed();
    } else if (id === 'printer') {
      this.printer?.handlePrinterInteract();
    } else if (id && id.startsWith('printed_sheet_')) {
      this.printer?.openSheetReader(id);
    } else if (id === 'door_to_living') {
      this.transitionToRoom('living-kitchen');
    } else if (id === 'door_to_bedroom') {
      this.transitionToRoom('bedroom');
    } else if (id === 'coffee_maker') {
      this.audio.playCoffeeBrew();
      this.livingKitchen.triggerBrew();
      this.coffeeFresh = true;
      this.showRoomToast('☕ Café fresquinho passado! Sua xícara no quarto está cheia e quente.');
    } else if (id === 'living_tv') {
      this.audio.playClick();
      const msg = this.livingKitchen.cycleTV();
      this.showRoomToast(msg);
    } else if (id === 'fridge_door') {
      const isOpen = this.livingKitchen.toggleFridgeDoor();
      this.audio.playFridgeDoor(isOpen);
      this.controls.refreshInteractUi();
      this.showRoomToast(
        isOpen
          ? '🧊 Geladeira aberta! Mire nos alimentos para ✋ Pegar ou Comer/Beber.'
          : '🧊 Geladeira fechada.'
      );
    } else if (id === 'fridge_restock') {
      const count = this.inventory?.restockConsumedFoods() || 0;
      this.audio.playStepDone();
      this.showRoomToast(
        count > 0
          ? `🛒 ${count} alimento(s) reabastecidos na geladeira!`
          : '🛒 A geladeira já está totalmente abastecida!'
      );
    } else if (id && id.startsWith('food_')) {
      this.inventory?.consumeItem(id);
    } else if (id === 'switch_bedroom') {
      this.audio.playLampSwitch();
      this.bedroomLightOn = !this.bedroomLightOn;
      this.syncBedroomSwitches();
      this.applyLightingAndWeather();
      this.showRoomToast(this.bedroomLightOn ? '💡 Luz do Quarto ligada' : '🌑 Luz do Quarto desligada');
    } else if (id === 'switch_living') {
      this.audio.playLampSwitch();
      const on = this.livingKitchen.toggleLivingLight();
      this.showRoomToast(on ? '💡 Luz da Sala ligada' : '🌑 Luz da Sala desligada');
    } else if (id === 'switch_kitchen') {
      this.audio.playLampSwitch();
      const on = this.livingKitchen.toggleKitchenLight();
      this.showRoomToast(on ? '💡 Luz da Cozinha ligada' : '🌑 Luz da Cozinha desligada');
    }
  }

  showRoomToast(msg) {
    const el = document.getElementById('room-toast');
    if (!el) return;
    el.textContent = msg;
    el.classList.remove('hidden');
    clearTimeout(this.toastTimer);
    this.toastTimer = setTimeout(() => el.classList.add('hidden'), 2800);
  }

  /* ========================================================================
     TRANSIÇÃO CINEMATOGRÁFICA SENTAR <-> DESKOS <-> EXCEL <-> LEVANTAR
     (PAUSA TOTAL DO WEBGL ENQUANTO ESTIVER NO PC)
     ======================================================================== */
  ensureBedroomActiveForPc() {
    if (this.activeRoom === 'bedroom') return;
    this.livingKitchen.group.visible = false;
    this.bedroomGroup.visible = true;
    this.activeRoom = 'bedroom';
    this.controls.setRoomData({
      interactables: this.interactables,
      colliders: this.colliders,
      bounds: this.bedroomBounds
    });
    const badge = document.getElementById('room-name-badge');
    if (badge) badge.textContent = '🏠 Quarto';
    this.standingPose = { pos: new THREE.Vector3(0, 1.54, -0.35), yaw: 0, pitch: -0.15 };
  }

  enterPcMode(instant = false, { target = 'deskos', openExplorer = false, folder = null } = {}) {
    if (this.activeRoom !== 'bedroom') {
      this.ensureBedroomActiveForPc();
      instant = true;
    }

    if (!this.isPaused) {
      this.standingPose = {
        pos: this.camera.position.clone(),
        yaw: this.controls.yaw,
        pitch: this.controls.pitch
      };
    }

    const finishEnter = () => {
      this.pause();
      this.controls.setEnabled(false);
      document.getElementById('room-view')?.classList.add('hidden');
      if (target === 'deskos') {
        document.getElementById('excel-view')?.classList.add('hidden');
        this.input.hideKeyboard();
        this.input.setTrackpadActive(false);
        this.monitorMode = 'deskos';
        this.deskos?.show({ openExplorer, folder });
      } else {
        this.deskos?.hide();
        document.getElementById('excel-view')?.classList.remove('hidden');
        this.monitorMode = 'excel';
        this.excel.onFocusEnter();
      }
    };

    if (instant || this.isPaused) {
      finishEnter();
      return;
    }

    this.controls.startCameraTween({
      toPos: { x: 0.06, y: 1.18, z: -1.62 },
      toYaw: 0,
      toPitch: -0.02,
      duration: 0.36,
      onComplete: finishEnter
    });
  }

  switchPcToExcel() {
    this.pause();
    document.getElementById('room-view')?.classList.add('hidden');
    this.deskos?.hide();
    document.getElementById('excel-view')?.classList.remove('hidden');
    this.monitorMode = 'excel';
    this.excel.onFocusEnter();
    this.updateMonitorFromExcel(this.excel.workbook, 'excel');
  }

  switchPcToDeskOS() {
    this.pause();
    this.input.hideKeyboard();
    this.input.setTrackpadActive(false);
    document.getElementById('excel-view')?.classList.add('hidden');
    this.monitorMode = 'deskos';
    this.deskos?.show({ openExplorer: false });
    this.updateMonitorFromExcel(this.excel.workbook, 'deskos');
  }

  exitPcMode(fromMode = this.monitorMode) {
    this.monitorMode = fromMode === 'deskos' ? 'deskos' : (this.excel.workbook ? 'excel' : 'deskos');
    this.updateMonitorFromExcel(this.excel.workbook, this.monitorMode);
    this.input.hideKeyboard();
    this.input.setTrackpadActive(false);
    this.deskos?.hide();
    document.getElementById('excel-view')?.classList.add('hidden');
    document.getElementById('room-view')?.classList.remove('hidden');
    this.resume();

    this.camera.position.set(0.06, 1.18, -1.62);
    this.controls.yaw = 0;
    this.controls.pitch = -0.02;
    this.controls.startCameraTween({
      toPos: this.standingPose.pos,
      toYaw: this.standingPose.yaw,
      toPitch: this.standingPose.pitch,
      duration: 0.34,
      onComplete: () => {
        this.controls.setEnabled(true);
      }
    });
  }

  pause() {
    this.isPaused = true;
    if (this.rafId !== null) {
      cancelAnimationFrame(this.rafId);
      this.rafId = null;
    }
  }

  resume() {
    if (!this.isPaused) return;
    this.isPaused = false;
    this.lastTime = performance.now();
    this.startLoop();
  }

  startLoop() {
    if (this.isPaused || this.rafId !== null) return;
    this.lastTime = performance.now();
    this.fpsTracker.lastSample = this.lastTime;
    this.fpsTracker.frames = 0;

    const tick = (now) => {
      if (this.isPaused) {
        this.rafId = null;
        return;
      }
      this.rafId = requestAnimationFrame(tick);
      const dt = Math.min(0.05, (now - this.lastTime) / 1000);
      this.lastTime = now;

      this.controls.update(dt);
      this.inventory?.update(dt, !this.isPaused && !this.isTransitioningRoom && !this.isSleeping);
      const coffeeItem = this.inventory?.getItem('coffee');
      if (!coffeeItem || coffeeItem.currentRoom === this.activeRoom || this.inventory?.getHeldItem()?.id === 'coffee') {
        this.animateSteam(dt);
      }

      if (this.activeRoom === 'bedroom') {
        if (!this.ecoMode) this.animateDust(dt);
        if (this.pcFanMesh) this.pcFanMesh.rotation.z -= dt * 5.2;
        this.trophyShelf?.animate(dt);
        this.printer?.animate(dt);
        const secNow = Math.floor(now / 1000);
        if (secNow !== this.lastClockSec) {
          this.lastClockSec = secNow;
          this.updateWallClock();
        }
      } else {
        this.livingKitchen?.animate(dt);
      }

      if (this.isRaining) this.animateRain(dt);
      this.renderer?.render(this.scene, this.camera);

      // Contador FPS opcional (atualiza a cada 500ms)
      if (this.showFps) {
        this.fpsTracker.frames += 1;
        const elapsed = now - this.fpsTracker.lastSample;
        if (elapsed >= 500) {
          this.fpsTracker.value = Math.round((this.fpsTracker.frames * 1000) / elapsed);
          this.fpsTracker.frames = 0;
          this.fpsTracker.lastSample = now;
          const el = document.getElementById('fps-badge');
          if (el) el.textContent = `${this.fpsTracker.value} FPS`;
        }
      }
    };
    this.rafId = requestAnimationFrame(tick);
  }

  animateSteam(dt) {
    const speed = this.coffeeFresh ? 0.65 : 0.42;
    const height = this.coffeeFresh ? 0.34 : 0.24;
    const peakOpacity = this.coffeeFresh ? 0.56 : 0.44;
    for (const puff of this.steamParticles) {
      puff.userData.phase = (puff.userData.phase + dt * speed) % 1;
      const p = puff.userData.phase;
      puff.position.y = 0.14 + p * height;
      puff.position.x = puff.userData.offsetX + Math.sin(p * Math.PI * 2) * 0.018;
      puff.position.z = puff.userData.offsetZ + Math.cos(p * Math.PI * 2) * 0.012;
      puff.scale.setScalar(0.65 + p * 1.15);
      puff.material.opacity = Math.sin(p * Math.PI) * peakOpacity;
    }
  }

  animateDust(dt) {
    for (const m of this.dustParticles) {
      if (!m.visible) continue;
      m.userData.phase += dt * m.userData.speed;
      const p = m.userData.phase;
      m.position.x = m.userData.baseX + Math.sin(p) * 0.07;
      m.position.y = m.userData.baseY + Math.cos(p * 0.7) * 0.05;
    }
  }

  animateRain(dt) {
    this.rainTickAccum += dt;
    if (this.ecoMode && this.rainTickAccum < 0.05) return;
    const stepDt = this.rainTickAccum;
    this.rainTickAccum = 0;

    const ctx = this.rainCtx;
    if (!ctx) return;
    ctx.clearRect(0, 0, 256, 160);
    ctx.strokeStyle = this.isNight ? 'rgba(186, 230, 253, 0.55)' : 'rgba(226, 232, 240, 0.72)';
    ctx.lineWidth = this.quality === 'ultra' ? 1.7 : 1.4;
    ctx.beginPath();
    for (const d of this.rainDrops) {
      d.y += d.speed * stepDt;
      d.x -= d.speed * 0.14 * stepDt;
      if (d.y > 165) {
        d.y = -d.len;
        d.x = Math.random() * 270;
      }
      ctx.moveTo(d.x, d.y);
      ctx.lineTo(d.x - 2.2, d.y + d.len);
    }
    ctx.stroke();
    this.rainTexture.needsUpdate = true;
  }
}

if (typeof document !== 'undefined') {
  window.addEventListener('DOMContentLoaded', () => {
    new CozyRoomScene();
  });
}
