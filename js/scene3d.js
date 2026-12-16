/**
 * scene3d.js (V2) — Quarto 3D Low-Poly Cozy Aprimorado + Pomodoro 3D + Clima + Monitor Dinâmico
 *
 * Novidades V2:
 * - Texturas procedurais ricas (madeira com veios, tapete tramado geométrico, céu em 4 estados)
 * - Feixe de luz volumétrica entrando pela janela + partículas de poeira iluminadas
 * - Clima alternável (Limpo ↔ Chuva animada no vidro da janela + som de chuva sincronizado)
 * - Objetos extras interativos no 3D: Abajur clicável, Janela clicável e Relógio Pomodoro 3D na mesa
 * - Monitor 3D dinâmico espelhando ao vivo a planilha real editada no Excel
 * - Transição suave de câmera ao sentar/levantar do PC + pausa absoluta do WebGL no modo PC
 * - Modo Econômico (Eco Mode) no HUD para economizar bateria em celulares mais antigos
 */

import * as THREE from 'three';
import { CozyAudioManager } from './audio.js';
import { FirstPersonControls3D } from './controls3d.js';
import { ShortcutsBook } from './shortcuts-book.js';
import { ChallengesManager } from './challenges.js';
import { ExcelDesktopApp } from './excel-app.js';
import { DeskOSApp } from './deskos.js';
import { InputOverlay } from './input-overlay.js';
import { evaluateCell, formatPtBrNumber, parsePtBrNumber } from './formula-engine.js';

const ECO_STORAGE_KEY = 'excelCozy3d_eco_v2';

function createWoodFloorTexture() {
  const c = document.createElement('canvas');
  c.width = 512;
  c.height = 512;
  const ctx = c.getContext('2d');
  ctx.fillStyle = '#9e6f4a';
  ctx.fillRect(0, 0, 512, 512);

  const plankH = 64;
  const palette = ['#9b6b47', '#a97954', '#946542', '#b0805a'];
  for (let row = 0; row < 8; row++) {
    const y = row * plankH;
    ctx.fillStyle = palette[row % palette.length];
    ctx.fillRect(0, y, 512, plankH - 2);

    // Veios sutis da madeira
    ctx.strokeStyle = 'rgba(72, 42, 22, 0.14)';
    ctx.lineWidth = 1.5;
    for (let g = 0; g < 6; g++) {
      ctx.beginPath();
      const gy = y + 8 + g * 9;
      ctx.moveTo(0, gy);
      ctx.bezierCurveTo(160, gy + ((row + g) % 2 ? 3 : -3), 340, gy - 2, 512, gy);
      ctx.stroke();
    }

    // Emenda horizontal e vertical
    ctx.fillStyle = 'rgba(58, 34, 18, 0.55)';
    ctx.fillRect(0, y + plankH - 2, 512, 2);
    const seamX = ((row * 137) % 360) + 60;
    ctx.fillRect(seamX, y, 2, plankH);
  }

  const tex = new THREE.CanvasTexture(c);
  tex.wrapS = THREE.RepeatWrapping;
  tex.wrapT = THREE.RepeatWrapping;
  tex.repeat.set(4, 4);
  return tex;
}

function createRugTexture() {
  const c = document.createElement('canvas');
  c.width = 256;
  c.height = 256;
  const ctx = c.getContext('2d');

  ctx.fillStyle = '#c97b5d';
  ctx.fillRect(0, 0, 256, 256);

  // Moldura creme interna
  ctx.strokeStyle = '#f3dcc8';
  ctx.lineWidth = 14;
  ctx.strokeRect(18, 18, 220, 220);

  // Trama geométrica aconchegante
  ctx.fillStyle = '#e7c4a8';
  ctx.fillRect(32, 32, 192, 192);

  ctx.strokeStyle = 'rgba(155, 84, 58, 0.35)';
  ctx.lineWidth = 3;
  for (let i = 44; i < 216; i += 24) {
    ctx.beginPath();
    ctx.moveTo(32, i);
    ctx.lineTo(224, i);
    ctx.stroke();
  }
  ctx.fillStyle = '#b45c3e';
  for (let x = 56; x <= 200; x += 48) {
    for (let y = 56; y <= 200; y += 48) {
      ctx.beginPath();
      ctx.moveTo(x, y - 10);
      ctx.lineTo(x + 10, y);
      ctx.lineTo(x, y + 10);
      ctx.lineTo(x - 10, y);
      ctx.closePath();
      ctx.fill();
    }
  }
  return new THREE.CanvasTexture(c);
}

function createLightShaftTexture() {
  const c = document.createElement('canvas');
  c.width = 128;
  c.height = 256;
  const ctx = c.getContext('2d');
  const grad = ctx.createLinearGradient(0, 0, 0, 256);
  grad.addColorStop(0, 'rgba(255, 240, 195, 0.28)');
  grad.addColorStop(0.55, 'rgba(255, 236, 180, 0.11)');
  grad.addColorStop(1, 'rgba(255, 236, 180, 0.0)');
  ctx.fillStyle = grad;
  ctx.fillRect(0, 0, 128, 256);
  return new THREE.CanvasTexture(c);
}

function createPosterTexture(bg, accent, line1, line2) {
  const c = document.createElement('canvas');
  c.width = 180;
  c.height = 240;
  const ctx = c.getContext('2d');
  ctx.fillStyle = bg;
  ctx.fillRect(0, 0, 180, 240);

  ctx.fillStyle = accent;
  ctx.beginPath();
  ctx.arc(90, 92, 40, 0, Math.PI * 2);
  ctx.fill();

  ctx.fillStyle = '#263238';
  ctx.beginPath();
  ctx.moveTo(15, 168);
  ctx.lineTo(75, 102);
  ctx.lineTo(135, 168);
  ctx.closePath();
  ctx.fill();

  ctx.fillStyle = '#37474f';
  ctx.beginPath();
  ctx.moveTo(65, 168);
  ctx.lineTo(125, 112);
  ctx.lineTo(170, 168);
  ctx.closePath();
  ctx.fill();

  ctx.fillStyle = '#1e293b';
  ctx.font = 'bold 15px sans-serif';
  ctx.textAlign = 'center';
  ctx.fillText(line1, 90, 200);
  ctx.font = '12px sans-serif';
  ctx.fillStyle = '#475569';
  ctx.fillText(line2, 90, 220);
  return new THREE.CanvasTexture(c);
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

  // Nuvens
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

  // Colinas aconchegantes ao fundo
  ctx.fillStyle = isNight ? '#111827' : (isRainy ? '#475569' : '#65a30d');
  ctx.beginPath();
  ctx.moveTo(0, 192);
  ctx.quadraticCurveTo(64, 136, 136, 162);
  ctx.quadraticCurveTo(200, 140, 256, 158);
  ctx.lineTo(256, 192);
  ctx.closePath();
  ctx.fill();

  return new THREE.CanvasTexture(c);
}

export class CozyRoomScene {
  constructor() {
    this.canvas = document.getElementById('webgl-canvas');
    this.isNight = false;
    this.isRaining = false;
    this.lampOn = true;
    this.ecoMode = this.loadEcoPref();
    this.isPaused = false;
    this.rafId = null;
    this.lastTime = 0;

    // Estado salvo da câmera antes de sentar no PC
    this.standingPose = { pos: new THREE.Vector3(0, 1.54, -0.35), yaw: 0, pitch: -0.15 };

    // Estado Pomodoro (25 min foco / 5 min pausa)
    this.pomodoro = {
      mode: 'focus', // 'focus' | 'break'
      remaining: 25 * 60,
      running: false,
      intervalId: null
    };

    this.interactables = [];
    this.colliders = [];
    this.steamParticles = [];
    this.dustParticles = [];
    this.rainDrops = [];
    this.rainTickAccum = 0;
    this.toastTimer = null;

    this.scene = new THREE.Scene();
    this.camera = new THREE.PerspectiveCamera(62, window.innerWidth / window.innerHeight, 0.1, 40);
    this.camera.position.copy(this.standingPose.pos);

    this.initRenderer();
    this.initLights();
    this.buildCozyRoom();

    // Módulos integrados
    this.monitorMode = 'deskos'; // 'deskos' | 'excel'
    this.audio = new CozyAudioManager();
    this.book = new ShortcutsBook(this.audio);
    this.challenges = new ChallengesManager(this.audio, {
      onEnterPc: () => this.enterPcMode(true, { target: 'excel' }),
      onOpenDeskOS: () => this.enterPcMode(true, { target: 'deskos', openExplorer: true, folder: 'Desafios Extras' })
    });
    this.excel = new ExcelDesktopApp({
      audio: this.audio,
      challenges: this.challenges,
      onStandUp: () => this.exitPcMode('excel'),
      onMinimizeToDeskOS: () => this.switchPcToDeskOS(),
      onWorkbookChanged: (wb) => this.updateMonitorFromExcel(wb, this.monitorMode)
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

    this.controls = new FirstPersonControls3D({
      camera: this.camera,
      interactables: this.interactables,
      colliders: this.colliders,
      onInteract: (id) => this.handleObjectInteract(id)
    });

    this.applyLightingAndWeather();
    this.applyEcoMode(this.ecoMode, false);
    this.updateMonitorFromExcel(this.excel.workbook, 'deskos');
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
      input: this.input
    };
  }

  loadEcoPref() {
    try {
      return localStorage.getItem(ECO_STORAGE_KEY) === '1';
    } catch {
      return false;
    }
  }

  initRenderer() {
    try {
      this.renderer = new THREE.WebGLRenderer({
        canvas: this.canvas,
        antialias: true,
        powerPreference: 'high-performance'
      });
      this.renderer.setPixelRatio(Math.min(window.devicePixelRatio || 1, this.ecoMode ? 1 : 1.5));
      this.renderer.setSize(window.innerWidth, window.innerHeight, false);
      this.renderer.shadowMap.enabled = !this.ecoMode;
      this.renderer.shadowMap.type = THREE.PCFSoftShadowMap;
      this.renderer.toneMapping = THREE.ACESFilmicToneMapping;
      this.renderer.toneMappingExposure = 1.08;
    } catch {
      this.renderer = null;
    }
  }

  initLights() {
    this.hemiLight = new THREE.HemisphereLight(0xfff4e0, 0x5c4738, 0.9);
    this.scene.add(this.hemiLight);

    this.sunLight = new THREE.DirectionalLight(0xffe9c2, 1.2);
    this.sunLight.position.set(1.6, 3.2, -4.5);
    this.sunLight.castShadow = true;
    this.sunLight.shadow.mapSize.set(1024, 1024);
    this.scene.add(this.sunLight);

    // Abajur quente sobre a escrivaninha
    this.lampLight = new THREE.PointLight(0xffb454, 0.7, 5.8, 1.55);
    this.lampLight.position.set(-0.98, 1.32, -2.35);
    this.scene.add(this.lampLight);

    // Brilho suave da tela do monitor
    this.screenLight = new THREE.PointLight(0x86efac, 0.28, 2.3, 2);
    this.screenLight.position.set(0, 1.18, -2.18);
    this.scene.add(this.screenLight);
  }

  buildCozyRoom() {
    const wallMat = new THREE.MeshStandardMaterial({ color: 0xf4eadc, roughness: 0.92 });
    const accentWallMat = new THREE.MeshStandardMaterial({ color: 0xe6d5c1, roughness: 0.9 });
    const woodMat = new THREE.MeshStandardMaterial({ color: 0x8b5e3c, roughness: 0.72 });
    const lightWoodMat = new THREE.MeshStandardMaterial({ color: 0xb98b63, roughness: 0.68 });
    const darkMat = new THREE.MeshStandardMaterial({ color: 0x1f2937, roughness: 0.62 });

    // Chão de madeira com textura detalhada
    const floor = new THREE.Mesh(
      new THREE.PlaneGeometry(7.4, 6.4),
      new THREE.MeshStandardMaterial({ map: createWoodFloorTexture(), roughness: 0.84 })
    );
    floor.rotation.x = -Math.PI / 2;
    floor.receiveShadow = true;
    this.scene.add(floor);

    // Teto
    const ceiling = new THREE.Mesh(
      new THREE.PlaneGeometry(7.4, 6.4),
      new THREE.MeshStandardMaterial({ color: 0xfdf8f0, roughness: 0.95 })
    );
    ceiling.rotation.x = Math.PI / 2;
    ceiling.position.y = 3.1;
    this.scene.add(ceiling);

    // 4 Paredes
    const backWall = new THREE.Mesh(new THREE.PlaneGeometry(7.4, 3.1), accentWallMat);
    backWall.position.set(0, 1.55, -3.2);
    this.scene.add(backWall);

    const frontWall = new THREE.Mesh(new THREE.PlaneGeometry(7.4, 3.1), wallMat);
    frontWall.rotation.y = Math.PI;
    frontWall.position.set(0, 1.55, 3.2);
    this.scene.add(frontWall);

    const leftWall = new THREE.Mesh(new THREE.PlaneGeometry(6.4, 3.1), wallMat);
    leftWall.rotation.y = Math.PI / 2;
    leftWall.position.set(-3.7, 1.55, 0);
    this.scene.add(leftWall);

    const rightWall = new THREE.Mesh(new THREE.PlaneGeometry(6.4, 3.1), wallMat);
    rightWall.rotation.y = -Math.PI / 2;
    rightWall.position.set(3.7, 1.55, 0);
    this.scene.add(rightWall);

    // Rodapés aconchegantes
    const baseboardMat = new THREE.MeshStandardMaterial({ color: 0x6f4a2e, roughness: 0.8 });
    const bbBack = new THREE.Mesh(new THREE.BoxGeometry(7.4, 0.1, 0.03), baseboardMat);
    bbBack.position.set(0, 0.05, -3.18);
    this.scene.add(bbBack);

    // Tapete tramado geométrico
    const rug = new THREE.Mesh(
      new THREE.BoxGeometry(3.4, 0.022, 2.5),
      new THREE.MeshStandardMaterial({ map: createRugTexture(), roughness: 0.95 })
    );
    rug.position.set(0, 0.011, -0.5);
    rug.receiveShadow = true;
    this.scene.add(rug);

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
    windowGroup.userData.interactId = 'window';

    this.windowPaneMat = new THREE.MeshBasicMaterial({ map: this.skyTextures.dayClear });
    const windowGlass = new THREE.Mesh(new THREE.PlaneGeometry(2.3, 1.45), this.windowPaneMat);
    windowGlass.position.set(0, 1.88, -3.17);
    windowGroup.add(windowGlass);

    // Camada animada de gotas de chuva no vidro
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

    for (let i = 0; i < 42; i++) {
      this.rainDrops.push({
        x: Math.random() * 256,
        y: Math.random() * 160,
        len: 8 + Math.random() * 11,
        speed: 120 + Math.random() * 130
      });
    }

    // Moldura da janela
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
      windowGroup.add(m);
    }

    this.scene.add(windowGroup);
    this.interactables.push(windowGroup);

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
    this.scene.add(this.lightShaft);

    // Partículas de poeira iluminadas flutuando no feixe de luz
    const dustGeo = new THREE.SphereGeometry(0.011, 5, 5);
    const dustMat = new THREE.MeshBasicMaterial({ color: 0xfff7d6, transparent: true, opacity: 0.45 });
    for (let i = 0; i < 20; i++) {
      const mote = new THREE.Mesh(dustGeo, dustMat);
      mote.userData = {
        baseX: (Math.random() - 0.5) * 2.1,
        baseY: 1.05 + Math.random() * 1.25,
        baseZ: -2.9 + Math.random() * 1.4,
        phase: Math.random() * Math.PI * 2,
        speed: 0.35 + Math.random() * 0.45
      };
      mote.position.set(mote.userData.baseX, mote.userData.baseY, mote.userData.baseZ);
      this.scene.add(mote);
      this.dustParticles.push(mote);
    }

    // Cortinas suaves
    const curtainMat = new THREE.MeshStandardMaterial({ color: 0xfef3c7, roughness: 0.9 });
    for (const side of [-1.42, 1.42]) {
      const curtain = new THREE.Mesh(new THREE.BoxGeometry(0.42, 1.85, 0.08), curtainMat);
      curtain.position.set(side, 1.82, -3.1);
      this.scene.add(curtain);
    }

    // ESCRIVANINHA + CADEIRA
    const deskGroup = new THREE.Group();
    const deskTop = new THREE.Mesh(new THREE.BoxGeometry(2.55, 0.08, 0.94), lightWoodMat);
    deskTop.position.set(0, 0.78, -2.42);
    deskTop.castShadow = true;
    deskTop.receiveShadow = true;
    deskGroup.add(deskTop);

    const deskMat = new THREE.Mesh(
      new THREE.BoxGeometry(1.18, 0.012, 0.56),
      new THREE.MeshStandardMaterial({ color: 0x334155, roughness: 0.85 })
    );
    deskMat.position.set(0, 0.826, -2.32);
    deskGroup.add(deskMat);

    for (const [lx, lz] of [[-1.16, -2.8], [1.16, -2.8], [-1.16, -2.04], [1.16, -2.04]]) {
      const leg = new THREE.Mesh(new THREE.BoxGeometry(0.08, 0.76, 0.08), woodMat);
      leg.position.set(lx, 0.38, lz);
      deskGroup.add(leg);
    }
    this.scene.add(deskGroup);
    this.colliders.push({ minX: -1.4, maxX: 1.4, minZ: -3.0, maxZ: -1.8 });

    // Cadeira aconchegante ao lado
    const chairGroup = new THREE.Group();
    const chairMat = new THREE.MeshStandardMaterial({ color: 0x3b6e5c, roughness: 0.85 });
    const seat = new THREE.Mesh(new THREE.BoxGeometry(0.54, 0.08, 0.52), chairMat);
    seat.position.set(0.32, 0.46, -1.65);
    const back = new THREE.Mesh(new THREE.BoxGeometry(0.54, 0.52, 0.08), chairMat);
    back.position.set(0.32, 0.74, -1.42);
    const base = new THREE.Mesh(new THREE.CylinderGeometry(0.04, 0.04, 0.42, 8), darkMat);
    base.position.set(0.32, 0.22, -1.65);
    chairGroup.add(seat, back, base);
    chairGroup.rotation.y = -0.35;
    chairGroup.position.set(0.58, 0, 0.16);
    this.scene.add(chairGroup);

    // =========================================================================
    // OBJETOS INTERATIVOS DA ESCRIVANINHA (7 TOTAL)
    // =========================================================================

    // 1) ABAJUR DE MESA CLICÁVEL (interactId: 'lamp')
    const lampGroup = new THREE.Group();
    lampGroup.userData.interactId = 'lamp';
    const lampBase = new THREE.Mesh(new THREE.CylinderGeometry(0.09, 0.12, 0.08, 12), woodMat);
    lampBase.position.set(-1.05, 0.86, -2.55);
    const lampStem = new THREE.Mesh(new THREE.CylinderGeometry(0.02, 0.02, 0.34, 8), darkMat);
    lampStem.position.set(-1.05, 1.06, -2.55);
    this.lampShadeMat = new THREE.MeshStandardMaterial({
      color: 0xfde68a,
      emissive: 0xffa726,
      emissiveIntensity: 0.45,
      roughness: 0.7
    });
    const lampShade = new THREE.Mesh(new THREE.ConeGeometry(0.18, 0.24, 12, 1, true), this.lampShadeMat);
    lampShade.position.set(-1.05, 1.28, -2.55);
    lampGroup.add(lampBase, lampStem, lampShade);
    this.scene.add(lampGroup);
    this.interactables.push(lampGroup);

    // 2) COMPUTADOR COM MONITOR 3D DINÂMICO (interactId: 'pc')
    const pcGroup = new THREE.Group();
    pcGroup.userData.interactId = 'pc';

    const monitorBody = new THREE.Mesh(new THREE.BoxGeometry(0.78, 0.47, 0.05), darkMat);
    monitorBody.position.set(0.06, 1.16, -2.54);
    monitorBody.castShadow = true;
    pcGroup.add(monitorBody);

    this.monitorCanvas = document.createElement('canvas');
    this.monitorCanvas.width = 384;
    this.monitorCanvas.height = 240;
    this.monitorCtx = this.monitorCanvas.getContext('2d');
    this.monitorTexture = new THREE.CanvasTexture(this.monitorCanvas);

    const screenMesh = new THREE.Mesh(
      new THREE.PlaneGeometry(0.72, 0.41),
      new THREE.MeshBasicMaterial({ map: this.monitorTexture })
    );
    screenMesh.position.set(0.06, 1.16, -2.512);
    pcGroup.add(screenMesh);

    const standNeck = new THREE.Mesh(new THREE.BoxGeometry(0.08, 0.14, 0.06), darkMat);
    standNeck.position.set(0.06, 0.9, -2.56);
    const standFoot = new THREE.Mesh(new THREE.BoxGeometry(0.26, 0.025, 0.18), darkMat);
    standFoot.position.set(0.06, 0.835, -2.52);
    pcGroup.add(standNeck, standFoot);

    const kb3d = new THREE.Mesh(new THREE.BoxGeometry(0.46, 0.024, 0.16), darkMat);
    kb3d.position.set(0.0, 0.84, -2.25);
    const mouse3d = new THREE.Mesh(new THREE.BoxGeometry(0.07, 0.028, 0.11), darkMat);
    mouse3d.position.set(0.32, 0.84, -2.25);
    pcGroup.add(kb3d, mouse3d);

    const tower = new THREE.Mesh(new THREE.BoxGeometry(0.22, 0.44, 0.42), darkMat);
    tower.position.set(1.06, 1.04, -2.55);
    const led = new THREE.Mesh(
      new THREE.BoxGeometry(0.03, 0.015, 0.01),
      new THREE.MeshBasicMaterial({ color: 0x22c55e })
    );
    led.position.set(1.06, 1.18, -2.338);
    pcGroup.add(tower, led);

    this.scene.add(pcGroup);
    this.interactables.push(pcGroup);

    // 3) RELÓGIO POMODORO DIGITAL 3D NA MESA (interactId: 'pomodoro')
    const pomoGroup = new THREE.Group();
    pomoGroup.userData.interactId = 'pomodoro';
    pomoGroup.position.set(-0.56, 0.88, -2.52);
    pomoGroup.rotation.y = 0.24;

    const pomoBody = new THREE.Mesh(
      new THREE.BoxGeometry(0.24, 0.12, 0.09),
      new THREE.MeshStandardMaterial({ color: 0x2c3442, roughness: 0.55 })
    );
    this.pomoCanvas = document.createElement('canvas');
    this.pomoCanvas.width = 160;
    this.pomoCanvas.height = 80;
    this.pomoCtx = this.pomoCanvas.getContext('2d');
    this.pomoTexture = new THREE.CanvasTexture(this.pomoCanvas);

    const pomoScreen = new THREE.Mesh(
      new THREE.PlaneGeometry(0.2, 0.088),
      new THREE.MeshBasicMaterial({ map: this.pomoTexture })
    );
    pomoScreen.position.z = 0.047;
    const pomoBtn = new THREE.Mesh(
      new THREE.CylinderGeometry(0.022, 0.022, 0.018, 10),
      new THREE.MeshStandardMaterial({ color: 0xef4444, roughness: 0.5 })
    );
    pomoBtn.position.set(0, 0.068, 0);
    pomoGroup.add(pomoBody, pomoScreen, pomoBtn);
    this.scene.add(pomoGroup);
    this.interactables.push(pomoGroup);

    // 4) XÍCARA DE CAFÉ COM FUMACINHA ANIMADA (interactId: 'coffee')
    const coffeeGroup = new THREE.Group();
    coffeeGroup.userData.interactId = 'coffee';
    coffeeGroup.position.set(0.58, 0.82, -2.18);

    const saucer = new THREE.Mesh(
      new THREE.CylinderGeometry(0.1, 0.08, 0.018, 14),
      new THREE.MeshStandardMaterial({ color: 0xfaf5ef, roughness: 0.4 })
    );
    saucer.position.y = 0.009;
    const mug = new THREE.Mesh(
      new THREE.CylinderGeometry(0.062, 0.055, 0.115, 14),
      new THREE.MeshStandardMaterial({ color: 0xd97742, roughness: 0.45 })
    );
    mug.position.y = 0.072;
    const handle = new THREE.Mesh(
      new THREE.TorusGeometry(0.032, 0.01, 6, 12),
      new THREE.MeshStandardMaterial({ color: 0xd97742, roughness: 0.45 })
    );
    handle.position.set(0.068, 0.075, 0);
    const espresso = new THREE.Mesh(
      new THREE.CylinderGeometry(0.054, 0.054, 0.008, 12),
      new THREE.MeshStandardMaterial({ color: 0x3b1f10, roughness: 0.2 })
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

    this.scene.add(coffeeGroup);
    this.interactables.push(coffeeGroup);

    // 5) CADERNO DE ATALHOS (interactId: 'notebook')
    const notebookGroup = new THREE.Group();
    notebookGroup.userData.interactId = 'notebook';
    notebookGroup.position.set(-0.68, 0.835, -2.18);
    notebookGroup.rotation.y = 0.18;

    const nbCover = new THREE.Mesh(
      new THREE.BoxGeometry(0.38, 0.022, 0.28),
      new THREE.MeshStandardMaterial({ color: 0x217346, roughness: 0.7 })
    );
    const nbPages = new THREE.Mesh(
      new THREE.BoxGeometry(0.35, 0.028, 0.25),
      new THREE.MeshStandardMaterial({ color: 0xfffbeb, roughness: 0.9 })
    );
    nbPages.position.y = 0.008;
    const nbSpine = new THREE.Mesh(new THREE.CylinderGeometry(0.014, 0.014, 0.26, 8), darkMat);
    nbSpine.rotation.x = Math.PI / 2;
    nbSpine.position.y = 0.022;
    notebookGroup.add(nbCover, nbPages, nbSpine);
    this.scene.add(notebookGroup);
    this.interactables.push(notebookGroup);

    // 6) BLOQUINHO DE DESAFIOS (interactId: 'challenges')
    const notepadGroup = new THREE.Group();
    notepadGroup.userData.interactId = 'challenges';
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
    this.scene.add(notepadGroup);
    this.interactables.push(notepadGroup);

    // =========================================================================
    // MOBÍLIA ACONCHEGANTE DO QUARTO (CAMA, ESTANTE, PLANTA, PÔSTERES)
    // =========================================================================
    const bedGroup = new THREE.Group();
    const bedFrame = new THREE.Mesh(new THREE.BoxGeometry(1.55, 0.34, 2.25), woodMat);
    bedFrame.position.set(-2.82, 0.17, 0.6);
    const headboard = new THREE.Mesh(new THREE.BoxGeometry(0.1, 0.92, 1.55), woodMat);
    headboard.rotation.y = Math.PI / 2;
    headboard.position.set(-2.82, 0.56, -0.5);
    const mattress = new THREE.Mesh(
      new THREE.BoxGeometry(1.46, 0.22, 2.15),
      new THREE.MeshStandardMaterial({ color: 0xf8fafc, roughness: 0.9 })
    );
    mattress.position.set(-2.82, 0.43, 0.6);
    const duvet = new THREE.Mesh(
      new THREE.BoxGeometry(1.5, 0.24, 1.48),
      new THREE.MeshStandardMaterial({ color: 0x4f7d68, roughness: 0.92 })
    );
    duvet.position.set(-2.82, 0.44, 0.94);
    const blanket = new THREE.Mesh(
      new THREE.BoxGeometry(1.52, 0.25, 0.38),
      new THREE.MeshStandardMaterial({ color: 0xe6a145, roughness: 0.92 })
    );
    blanket.position.set(-2.82, 0.45, 1.44);
    const pillow1 = new THREE.Mesh(
      new THREE.BoxGeometry(0.56, 0.14, 0.34),
      new THREE.MeshStandardMaterial({ color: 0xfff8eb, roughness: 0.95 })
    );
    pillow1.position.set(-3.12, 0.6, -0.18);
    const pillow2 = pillow1.clone();
    pillow2.position.x = -2.5;
    bedGroup.add(bedFrame, headboard, mattress, duvet, blanket, pillow1, pillow2);
    this.scene.add(bedGroup);
    this.colliders.push({ minX: -3.7, maxX: -1.9, minZ: -0.65, maxZ: 1.85 });

    // Estante com livros + planta
    const shelfGroup = new THREE.Group();
    const shelfBody = new THREE.Mesh(new THREE.BoxGeometry(0.46, 2.0, 1.35), woodMat);
    shelfBody.position.set(3.42, 1.0, 0.2);
    shelfGroup.add(shelfBody);

    const bookColors = [0xef4444, 0x3b82f6, 0x22c55e, 0xf59e0b, 0x8b5cf6, 0x14b8a6, 0xf97316];
    for (let row = 0; row < 4; row++) {
      const shelfY = 0.42 + row * 0.44;
      for (let b = 0; b < 6; b++) {
        const bh = 0.22 + ((b + row) % 3) * 0.04;
        const book = new THREE.Mesh(
          new THREE.BoxGeometry(0.24, bh, 0.08),
          new THREE.MeshStandardMaterial({ color: bookColors[(b + row * 2) % bookColors.length], roughness: 0.8 })
        );
        book.position.set(3.26, shelfY + bh / 2, -0.32 + b * 0.14);
        shelfGroup.add(book);
      }
    }
    const pot = new THREE.Mesh(
      new THREE.CylinderGeometry(0.11, 0.08, 0.16, 10),
      new THREE.MeshStandardMaterial({ color: 0xc26d48, roughness: 0.8 })
    );
    pot.position.set(3.4, 2.08, 0.45);
    const leaves = new THREE.Mesh(
      new THREE.DodecahedronGeometry(0.18, 0),
      new THREE.MeshStandardMaterial({ color: 0x2f855a, roughness: 0.85 })
    );
    leaves.position.set(3.4, 2.28, 0.45);
    shelfGroup.add(pot, leaves);
    this.scene.add(shelfGroup);
    this.colliders.push({ minX: 2.95, maxX: 3.7, minZ: -0.6, maxZ: 1.0 });

    // Pôsteres
    const poster1 = new THREE.Mesh(
      new THREE.BoxGeometry(0.03, 0.92, 0.68),
      new THREE.MeshStandardMaterial({ map: createPosterTexture('#fef3c7', '#f59e0b', 'COZY STUDY', 'LO-FI BEATS') })
    );
    poster1.position.set(-3.68, 1.85, 0.55);
    this.scene.add(poster1);

    const poster2 = new THREE.Mesh(
      new THREE.BoxGeometry(0.68, 0.86, 0.03),
      new THREE.MeshStandardMaterial({ map: createPosterTexture('#e2f2e9', '#217346', 'EXCEL PRO', '=SOMA(A1:A10)') })
    );
    poster2.position.set(2.35, 1.9, -3.17);
    this.scene.add(poster2);
  }

  /* ========================================================================
     MONITOR 3D DINÂMICO — ESPELHA O DESKOS OU A PLANILHA/GRÁFICO NO EXCEL
     ======================================================================== */
  updateMonitorFromExcel(workbook, mode = this.monitorMode) {
    const ctx = this.monitorCtx;
    if (!ctx) return;

    if (mode === 'deskos' || !workbook) {
      // Espelha a Área de Trabalho do DeskOS ao vivo no monitor 3D!
      const grad = ctx.createLinearGradient(0, 0, 384, 240);
      grad.addColorStop(0, '#1e3a5f');
      grad.addColorStop(0.55, '#2b5876');
      grad.addColorStop(1, '#4e4376');
      ctx.fillStyle = grad;
      ctx.fillRect(0, 0, 384, 240);

      // Sol/brilho suave no papel de parede
      ctx.fillStyle = 'rgba(253, 230, 138, 0.22)';
      ctx.beginPath();
      ctx.arc(308, 72, 46, 0, Math.PI * 2);
      ctx.fill();

      // Ícone 1: Excel
      ctx.fillStyle = '#217346';
      ctx.fillRect(22, 22, 34, 34);
      ctx.fillStyle = '#ffffff';
      ctx.font = 'bold 18px sans-serif';
      ctx.fillText('X', 33, 46);
      ctx.font = 'bold 10px sans-serif';
      ctx.fillText('Excel', 25, 68);

      // Ícone 2: Meus Arquivos
      ctx.fillStyle = '#f59e0b';
      ctx.fillRect(22, 86, 34, 28);
      ctx.fillStyle = '#fbbf24';
      ctx.fillRect(22, 82, 16, 6);
      ctx.fillStyle = '#ffffff';
      ctx.font = 'bold 9px sans-serif';
      ctx.fillText('Arquivos', 19, 126);

      // Logo discreto DeskOS
      ctx.fillStyle = 'rgba(255,255,255,0.65)';
      ctx.font = 'bold 14px sans-serif';
      ctx.fillText('DeskOS', 164, 120);
      ctx.font = '10px sans-serif';
      ctx.fillText('Ambiente de Estudos Excel PT-BR', 112, 138);

      // Barra de tarefas inferior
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

    // Barra verde superior
    ctx.fillStyle = '#217346';
    ctx.fillRect(0, 0, 384, 28);
    ctx.fillStyle = '#ffffff';
    ctx.font = 'bold 12px sans-serif';
    const title = workbook ? `${workbook.name}.xlsx — Excel` : 'Excel — Sem pasta aberta';
    ctx.fillText(title.slice(0, 44), 10, 18);

    // Ribbon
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
      // Mini prévia de gráfico (Colunas, Linhas ou Pizza) no monitor 3D!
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

    // Barra inferior com nome da aba ativa
    ctx.fillStyle = '#217346';
    ctx.fillRect(0, 220, 384, 20);
    ctx.fillStyle = '#ffffff';
    ctx.font = 'bold 10px sans-serif';
    ctx.fillText(sheet ? `Aba: ${sheet.name}  |  Zoom: ${sheet.zoom || 100}%` : 'Pronto', 10, 234);

    this.monitorTexture.needsUpdate = true;
  }

  /* ========================================================================
     ILUMINAÇÃO DIA/NOITE, CLIMA (CHUVA), ABAJUR E MODO ECONÔMICO
     ======================================================================== */
  applyLightingAndWeather() {
    const key = this.isNight
      ? (this.isRaining ? 'nightRain' : 'nightClear')
      : (this.isRaining ? 'dayRain' : 'dayClear');

    this.windowPaneMat.map = this.skyTextures[key];
    this.windowPaneMat.needsUpdate = true;
    this.rainOverlayMesh.visible = this.isRaining;

    if (this.isNight) {
      this.scene.background = new THREE.Color(this.isRaining ? 0x0a1020 : 0x0f172a);
      this.hemiLight.color.setHex(0x64748b);
      this.hemiLight.groundColor.setHex(0x1e293b);
      this.hemiLight.intensity = this.isRaining ? 0.36 : 0.48;
      this.sunLight.color.setHex(0x93c5fd);
      this.sunLight.intensity = this.isRaining ? 0.14 : 0.32;
      this.screenLight.intensity = 0.72;
      this.lightShaftMat.color.setHex(0x93c5fd);
      this.lightShaftMat.opacity = this.isRaining ? 0.08 : 0.22;
    } else {
      this.scene.background = new THREE.Color(this.isRaining ? 0x94a3b8 : 0xdbeafe);
      this.hemiLight.color.setHex(this.isRaining ? 0xcbd5e1 : 0xfff4e0);
      this.hemiLight.groundColor.setHex(0x6b4f3a);
      this.hemiLight.intensity = this.isRaining ? 0.68 : 0.94;
      this.sunLight.color.setHex(this.isRaining ? 0xcbd5e1 : 0xffe6b3);
      this.sunLight.intensity = this.isRaining ? 0.45 : 1.25;
      this.screenLight.intensity = 0.24;
      this.lightShaftMat.color.setHex(0xffe8a3);
      this.lightShaftMat.opacity = this.isRaining ? 0.06 : 0.46;
    }

    // Abajur independente
    this.lampLight.intensity = this.lampOn ? (this.isNight ? 2.15 : 0.85) : 0;
    this.lampShadeMat.emissiveIntensity = this.lampOn ? (this.isNight ? 1.25 : 0.55) : 0.04;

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

  applyEcoMode(enabled, showToast = true) {
    this.ecoMode = Boolean(enabled);
    try {
      localStorage.setItem(ECO_STORAGE_KEY, this.ecoMode ? '1' : '0');
    } catch {
      // ignora
    }

    if (this.renderer) {
      this.renderer.setPixelRatio(Math.min(window.devicePixelRatio || 1, this.ecoMode ? 1 : 1.5));
      this.renderer.shadowMap.enabled = !this.ecoMode;
      this.renderer.setSize(window.innerWidth, window.innerHeight, false);
    }
    this.lightShaft.visible = !this.ecoMode;
    for (const m of this.dustParticles) m.visible = !this.ecoMode;

    const btn = document.getElementById('btn-eco-mode');
    const icon = document.getElementById('eco-icon');
    const lbl = document.getElementById('eco-label');
    btn?.setAttribute('aria-pressed', String(this.ecoMode));
    if (icon) icon.textContent = this.ecoMode ? '🔋' : '⚡';
    if (lbl) lbl.textContent = this.ecoMode ? 'Eco' : 'Alta';

    if (showToast) {
      this.showRoomToast(
        this.ecoMode
          ? 'Modo Econômico ativado · Menos bateria e mais FPS 🔋'
          : 'Qualidade Alta ativada · Sombras e luz volumétrica ⚡'
      );
    }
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

    // Atualiza texto 3D no relógio da mesa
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

    // Atualiza HUD do Quarto 3D, Barra do Excel, DeskOS e Popover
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

    document.getElementById('btn-eco-mode')?.addEventListener('click', () => {
      this.audio.playClick();
      this.applyEcoMode(!this.ecoMode, true);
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

  handleObjectInteract(id) {
    if (id === 'pc') {
      this.audio.playClick();
      // Interagir com o computador no quarto 3D agora abre sempre o DeskOS!
      this.enterPcMode(false, { target: 'deskos' });
    } else if (id === 'coffee') {
      this.audio.playCoffeeSip();
      this.controls.triggerSipAnimation();
      this.showRoomToast('Ahhh... café quentinho! Pronto para as planilhas ☕');
    } else if (id === 'notebook') {
      this.book.open();
    } else if (id === 'challenges') {
      this.challenges.openModal();
    } else if (id === 'lamp') {
      this.audio.playLampSwitch();
      this.lampOn = !this.lampOn;
      this.applyLightingAndWeather();
      this.showRoomToast(this.lampOn ? 'Abajur ligado 💡' : 'Abajur desligado');
    } else if (id === 'window') {
      this.audio.playClick();
      this.isNight = !this.isNight;
      if (this.isNight) this.lampOn = true;
      this.applyLightingAndWeather();
      this.showRoomToast(this.isNight ? 'Anoiteceu lá fora 🌙' : 'Amanheceu lá fora ☀️');
    } else if (id === 'pomodoro') {
      this.audio.playClick();
      document.getElementById('pomodoro-popover')?.classList.remove('hidden');
      this.redrawPomodoroClock();
    }
  }

  showRoomToast(msg) {
    const el = document.getElementById('room-toast');
    if (!el) return;
    el.textContent = msg;
    el.classList.remove('hidden');
    clearTimeout(this.toastTimer);
    this.toastTimer = setTimeout(() => el.classList.add('hidden'), 2600);
  }

  /* ========================================================================
     TRANSIÇÃO CINEMATOGRÁFICA SENTAR <-> DESKOS <-> EXCEL <-> LEVANTAR
     (PAUSA TOTAL DO WEBGL ENQUANTO ESTIVER NO PC)
     ======================================================================== */
  enterPcMode(instant = false, { target = 'deskos', openExplorer = false, folder = null } = {}) {
    // Só atualiza standingPose se estiver vindo do quarto 3D (WebGL rodando)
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

    // Animação suave da câmera sentando diante do monitor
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

    // Retoma a partir da tela do PC e levanta suavemente para a posição em pé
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
    const tick = (now) => {
      if (this.isPaused) {
        this.rafId = null;
        return;
      }
      this.rafId = requestAnimationFrame(tick);
      const dt = Math.min(0.05, (now - this.lastTime) / 1000);
      this.lastTime = now;

      this.controls.update(dt);
      this.animateSteam(dt);
      if (!this.ecoMode) this.animateDust(dt);
      if (this.isRaining) this.animateRain(dt);
      this.renderer?.render(this.scene, this.camera);
    };
    this.rafId = requestAnimationFrame(tick);
  }

  animateSteam(dt) {
    for (const puff of this.steamParticles) {
      puff.userData.phase = (puff.userData.phase + dt * 0.42) % 1;
      const p = puff.userData.phase;
      puff.position.y = 0.14 + p * 0.24;
      puff.position.x = puff.userData.offsetX + Math.sin(p * Math.PI * 2) * 0.018;
      puff.position.z = puff.userData.offsetZ + Math.cos(p * Math.PI * 2) * 0.012;
      puff.scale.setScalar(0.65 + p * 1.15);
      puff.material.opacity = Math.sin(p * Math.PI) * 0.44;
    }
  }

  animateDust(dt) {
    for (const m of this.dustParticles) {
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
    ctx.lineWidth = 1.4;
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
