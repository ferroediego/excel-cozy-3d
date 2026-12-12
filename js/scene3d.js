/**
 * scene3d.js — Quarto 3D Low-Poly Cozy (Three.js) + Orquestrador Principal
 *
 * Recursos:
 * - Quarto acolhedor completo (cama, tapete, estante com livros, pôsteres, abajur, janela Dia/Noite, escrivaninha)
 * - 4 objetos interativos na mesa: Computador (Excel), Xícara de Café com fumaça animada, Caderno de Atalhos e Bloquinho
 * - REGRA CRÍTICA DE PERFORMANCE: pause() interrompe 100% o requestAnimationFrame do Three.js ao entrar no PC
 *   e resume() retoma instantaneamente ao clicar em "Levantar do PC".
 */

import * as THREE from 'three';
import { CozyAudioManager } from './audio.js';
import { FirstPersonControls3D } from './controls3d.js';
import { ShortcutsBook } from './shortcuts-book.js';
import { ChallengesManager } from './challenges.js';
import { ExcelDesktopApp } from './excel-app.js';
import { InputOverlay } from './input-overlay.js';

function createWoodFloorTexture() {
  const c = document.createElement('canvas');
  c.width = 256;
  c.height = 256;
  const ctx = c.getContext('2d');
  ctx.fillStyle = '#a47551';
  ctx.fillRect(0, 0, 256, 256);

  const plankH = 32;
  for (let y = 0; y < 256; y += plankH) {
    ctx.fillStyle = y % 64 === 0 ? '#9c6c49' : '#ad7d58';
    ctx.fillRect(0, y, 256, plankH - 2);
    ctx.fillStyle = '#7c5336';
    ctx.fillRect(0, y + plankH - 2, 256, 2);
    const seamX = ((y * 3) % 180) + 40;
    ctx.fillRect(seamX, y, 2, plankH);
  }
  const tex = new THREE.CanvasTexture(c);
  tex.wrapS = THREE.RepeatWrapping;
  tex.wrapT = THREE.RepeatWrapping;
  tex.repeat.set(5, 5);
  return tex;
}

function createExcelMonitorTexture() {
  const c = document.createElement('canvas');
  c.width = 320;
  c.height = 200;
  const ctx = c.getContext('2d');

  ctx.fillStyle = '#ffffff';
  ctx.fillRect(0, 0, 320, 200);
  // Barra verde do Excel
  ctx.fillStyle = '#217346';
  ctx.fillRect(0, 0, 320, 26);
  ctx.fillStyle = '#ffffff';
  ctx.font = 'bold 12px sans-serif';
  ctx.fillText('Excel · Exerc_Basico_2016.xlsx', 10, 17);

  // Ribbon cinza
  ctx.fillStyle = '#f3f3f3';
  ctx.fillRect(0, 26, 320, 22);
  ctx.fillStyle = '#d4d4d4';
  ctx.fillRect(0, 48, 320, 1);

  // Grade
  ctx.strokeStyle = '#d9e0e7';
  ctx.lineWidth = 1;
  for (let x = 24; x < 320; x += 48) {
    ctx.beginPath();
    ctx.moveTo(x, 49);
    ctx.lineTo(x, 184);
    ctx.stroke();
  }
  for (let y = 66; y < 184; y += 18) {
    ctx.beginPath();
    ctx.moveTo(0, y);
    ctx.lineTo(320, y);
    ctx.stroke();
  }

  // Cabeçalho verde claro e célula ativa
  ctx.fillStyle = '#e2f2e9';
  ctx.fillRect(24, 49, 296, 17);
  ctx.strokeStyle = '#217346';
  ctx.lineWidth = 2.5;
  ctx.strokeRect(72, 66, 48, 18);

  // Barra inferior
  ctx.fillStyle = '#217346';
  ctx.fillRect(0, 184, 320, 16);

  return new THREE.CanvasTexture(c);
}

function createPosterTexture(bg, accent, line1, line2) {
  const c = document.createElement('canvas');
  c.width = 180;
  c.height = 240;
  const ctx = c.getContext('2d');
  ctx.fillStyle = bg;
  ctx.fillRect(0, 0, 180, 240);

  // Sol / montanhas minimalistas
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

function createWindowSkyTexture(isNight) {
  const c = document.createElement('canvas');
  c.width = 256;
  c.height = 192;
  const ctx = c.getContext('2d');

  const grad = ctx.createLinearGradient(0, 0, 0, 192);
  if (isNight) {
    grad.addColorStop(0, '#0b122b');
    grad.addColorStop(0.65, '#1d2d5c');
    grad.addColorStop(1, '#2b3a67');
  } else {
    grad.addColorStop(0, '#60a5fa');
    grad.addColorStop(0.65, '#bae6fd');
    grad.addColorStop(1, '#fde68a');
  }
  ctx.fillStyle = grad;
  ctx.fillRect(0, 0, 256, 192);

  if (isNight) {
    // Lua e estrelas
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
    for (const [sx, sy] of stars) {
      ctx.fillRect(sx, sy, 2.5, 2.5);
    }
  } else {
    // Sol quente e nuvens suaves
    ctx.fillStyle = '#fef08a';
    ctx.beginPath();
    ctx.arc(196, 52, 22, 0, Math.PI * 2);
    ctx.fill();

    ctx.fillStyle = 'rgba(255,255,255,0.82)';
    const drawCloud = (x, y, s) => {
      ctx.beginPath();
      ctx.arc(x, y, 14 * s, 0, Math.PI * 2);
      ctx.arc(x + 15 * s, y - 4 * s, 17 * s, 0, Math.PI * 2);
      ctx.arc(x + 32 * s, y, 13 * s, 0, Math.PI * 2);
      ctx.fill();
    };
    drawCloud(36, 56, 1);
    drawCloud(112, 82, 0.8);
  }

  // Silhueta suave de colinas e cidade aconchegante ao fundo
  ctx.fillStyle = isNight ? '#111827' : '#65a30d';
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
    this.isPaused = false;
    this.rafId = null;
    this.lastTime = 0;

    this.interactables = [];
    this.colliders = [];
    this.steamParticles = [];
    this.toastTimer = null;

    this.scene = new THREE.Scene();
    this.camera = new THREE.PerspectiveCamera(62, window.innerWidth / window.innerHeight, 0.1, 40);
    this.camera.position.set(0, 1.54, -0.35);

    this.initRenderer();
    this.initLights();
    this.buildCozyRoom();
    this.applyLightingMode(false);

    // Módulos integrados
    this.audio = new CozyAudioManager();
    this.book = new ShortcutsBook(this.audio);
    this.challenges = new ChallengesManager(this.audio, {
      onEnterPc: () => this.enterPcMode()
    });
    this.excel = new ExcelDesktopApp({
      audio: this.audio,
      challenges: this.challenges,
      onStandUp: () => this.exitPcMode()
    });
    this.challenges.attachExcel(this.excel);
    this.input = new InputOverlay({
      excel: this.excel,
      audio: this.audio
    });
    this.excel.attachInputOverlay(this.input);

    this.controls = new FirstPersonControls3D({
      camera: this.camera,
      interactables: this.interactables,
      colliders: this.colliders,
      onInteract: (id) => this.handleObjectInteract(id)
    });

    this.bindRoomHud();
    this.bindResize();
    this.startLoop();

    // Handle global para inspeção/QA
    window.__cozyApp = {
      scene3d: this,
      controls: this.controls,
      audio: this.audio,
      book: this.book,
      challenges: this.challenges,
      excel: this.excel,
      input: this.input
    };
  }

  initRenderer() {
    try {
      this.renderer = new THREE.WebGLRenderer({
        canvas: this.canvas,
        antialias: true,
        powerPreference: 'high-performance'
      });
      this.renderer.setPixelRatio(Math.min(window.devicePixelRatio || 1, 1.5));
      this.renderer.setSize(window.innerWidth, window.innerHeight, false);
      this.renderer.shadowMap.enabled = true;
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

    this.sunLight = new THREE.DirectionalLight(0xffe9c2, 1.15);
    this.sunLight.position.set(1.8, 3.2, -4.5);
    this.sunLight.castShadow = true;
    this.sunLight.shadow.mapSize.set(512, 512);
    this.scene.add(this.sunLight);

    // Abajur quente sobre a escrivaninha
    this.lampLight = new THREE.PointLight(0xffb454, 0.75, 5.5, 1.6);
    this.lampLight.position.set(-0.98, 1.32, -2.35);
    this.scene.add(this.lampLight);

    // Brilho suave da tela do monitor
    this.screenLight = new THREE.PointLight(0x86efac, 0.25, 2.2, 2);
    this.screenLight.position.set(0, 1.18, -2.18);
    this.scene.add(this.screenLight);
  }

  buildCozyRoom() {
    const wallMat = new THREE.MeshStandardMaterial({ color: 0xf4eadc, roughness: 0.92 });
    const accentWallMat = new THREE.MeshStandardMaterial({ color: 0xe6d5c1, roughness: 0.9 });
    const woodMat = new THREE.MeshStandardMaterial({ color: 0x8b5e3c, roughness: 0.75 });
    const lightWoodMat = new THREE.MeshStandardMaterial({ color: 0xb98b63, roughness: 0.72 });
    const darkMat = new THREE.MeshStandardMaterial({ color: 0x1f2937, roughness: 0.65 });

    // Chão de madeira
    const floor = new THREE.Mesh(
      new THREE.PlaneGeometry(7.4, 6.4),
      new THREE.MeshStandardMaterial({ map: createWoodFloorTexture(), roughness: 0.85 })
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

    // Tapete aconchegante
    const rug = new THREE.Mesh(
      new THREE.BoxGeometry(3.4, 0.02, 2.5),
      new THREE.MeshStandardMaterial({ color: 0xc97b5d, roughness: 0.95 })
    );
    rug.position.set(0, 0.01, -0.5);
    rug.receiveShadow = true;
    this.scene.add(rug);

    const rugInner = new THREE.Mesh(
      new THREE.BoxGeometry(2.9, 0.024, 2.0),
      new THREE.MeshStandardMaterial({ color: 0xe6b89c, roughness: 0.95 })
    );
    rugInner.position.set(0, 0.011, -0.5);
    this.scene.add(rugInner);

    // JANELA COM CÉU DIA/NOITE (logo atrás da escrivaninha)
    this.daySkyTex = createWindowSkyTexture(false);
    this.nightSkyTex = createWindowSkyTexture(true);
    this.windowPaneMat = new THREE.MeshBasicMaterial({ map: this.daySkyTex });
    const windowGlass = new THREE.Mesh(new THREE.PlaneGeometry(2.3, 1.45), this.windowPaneMat);
    windowGlass.position.set(0, 1.88, -3.17);
    this.scene.add(windowGlass);

    // Moldura da janela
    const frameParts = [
      [2.44, 0.08, 0.08, 0, 2.62, -3.15],
      [2.44, 0.08, 0.08, 0, 1.14, -3.15],
      [0.08, 1.52, 0.08, -1.18, 1.88, -3.15],
      [0.08, 1.52, 0.08, 1.18, 1.88, -3.15],
      [0.05, 1.48, 0.06, 0, 1.88, -3.14],
      [2.32, 0.05, 0.06, 0, 1.88, -3.14]
    ];
    for (const [w, h, d, x, y, z] of frameParts) {
      const m = new THREE.Mesh(new THREE.BoxGeometry(w, h, d), woodMat);
      m.position.set(x, y, z);
      this.scene.add(m);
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
    const deskTop = new THREE.Mesh(new THREE.BoxGeometry(2.45, 0.08, 0.92), lightWoodMat);
    deskTop.position.set(0, 0.78, -2.42);
    deskTop.castShadow = true;
    deskTop.receiveShadow = true;
    deskGroup.add(deskTop);

    // Desk mat escuro
    const deskMat = new THREE.Mesh(
      new THREE.BoxGeometry(1.15, 0.012, 0.56),
      new THREE.MeshStandardMaterial({ color: 0x334155, roughness: 0.85 })
    );
    deskMat.position.set(0, 0.826, -2.32);
    deskGroup.add(deskMat);

    // Pernas da escrivaninha
    for (const [lx, lz] of [[-1.12, -2.8], [1.12, -2.8], [-1.12, -2.04], [1.12, -2.04]]) {
      const leg = new THREE.Mesh(new THREE.BoxGeometry(0.08, 0.76, 0.08), woodMat);
      leg.position.set(lx, 0.38, lz);
      deskGroup.add(leg);
    }
    this.scene.add(deskGroup);
    this.colliders.push({ minX: -1.35, maxX: 1.35, minZ: -3.0, maxZ: -1.8 });

    // Cadeira aconchegante ao lado da mesa (deixando visão livre)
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
    chairGroup.position.set(0.55, 0, 0.15);
    this.scene.add(chairGroup);

    // ABAJUR DE MESA (canto esquerdo da escrivaninha)
    const lampBase = new THREE.Mesh(new THREE.CylinderGeometry(0.09, 0.12, 0.08, 12), woodMat);
    lampBase.position.set(-1.02, 0.86, -2.55);
    const lampStem = new THREE.Mesh(new THREE.CylinderGeometry(0.02, 0.02, 0.34, 8), darkMat);
    lampStem.position.set(-1.02, 1.06, -2.55);
    this.lampShadeMat = new THREE.MeshStandardMaterial({
      color: 0xfde68a,
      emissive: 0xffa726,
      emissiveIntensity: 0.45,
      roughness: 0.7
    });
    const lampShade = new THREE.Mesh(new THREE.ConeGeometry(0.18, 0.24, 12, 1, true), this.lampShadeMat);
    lampShade.position.set(-1.02, 1.28, -2.55);
    this.scene.add(lampBase, lampStem, lampShade);

    // =========================================================================
    // 4 OBJETOS INTERATIVOS DA ESCRIVANINHA
    // =========================================================================

    // 1) COMPUTADOR (PC + Monitor + Teclado + Mouse)
    const pcGroup = new THREE.Group();
    pcGroup.userData.interactId = 'pc';

    const monitorBody = new THREE.Mesh(new THREE.BoxGeometry(0.76, 0.46, 0.05), darkMat);
    monitorBody.position.set(0, 1.16, -2.54);
    monitorBody.castShadow = true;
    pcGroup.add(monitorBody);

    const screenMesh = new THREE.Mesh(
      new THREE.PlaneGeometry(0.7, 0.4),
      new THREE.MeshBasicMaterial({ map: createExcelMonitorTexture() })
    );
    screenMesh.position.set(0, 1.16, -2.512);
    pcGroup.add(screenMesh);

    const standNeck = new THREE.Mesh(new THREE.BoxGeometry(0.08, 0.14, 0.06), darkMat);
    standNeck.position.set(0, 0.9, -2.56);
    const standFoot = new THREE.Mesh(new THREE.BoxGeometry(0.26, 0.025, 0.18), darkMat);
    standFoot.position.set(0, 0.835, -2.52);
    pcGroup.add(standNeck, standFoot);

    // Teclado & Mouse 3D
    const kb3d = new THREE.Mesh(new THREE.BoxGeometry(0.46, 0.024, 0.16), darkMat);
    kb3d.position.set(-0.04, 0.84, -2.25);
    const mouse3d = new THREE.Mesh(new THREE.BoxGeometry(0.07, 0.028, 0.11), darkMat);
    mouse3d.position.set(0.28, 0.84, -2.25);
    pcGroup.add(kb3d, mouse3d);

    // Gabinete lateral com LED verde
    const tower = new THREE.Mesh(new THREE.BoxGeometry(0.22, 0.44, 0.42), darkMat);
    tower.position.set(1.0, 1.04, -2.55);
    const led = new THREE.Mesh(
      new THREE.BoxGeometry(0.03, 0.015, 0.01),
      new THREE.MeshBasicMaterial({ color: 0x22c55e })
    );
    led.position.set(1.0, 1.18, -2.338);
    pcGroup.add(tower, led);

    this.scene.add(pcGroup);
    this.interactables.push(pcGroup);

    // 2) XÍCARA DE CAFÉ COM FUMACINHA ANIMADA
    const coffeeGroup = new THREE.Group();
    coffeeGroup.userData.interactId = 'coffee';
    coffeeGroup.position.set(0.56, 0.82, -2.18);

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

    // Hitbox levemente maior para facilitar mira no celular
    const coffeeHit = new THREE.Mesh(
      new THREE.CylinderGeometry(0.14, 0.14, 0.24, 8),
      new THREE.MeshBasicMaterial({ visible: false })
    );
    coffeeHit.position.y = 0.11;
    coffeeGroup.add(saucer, mug, handle, espresso, coffeeHit);

    // Partículas de fumacinha subindo
    const steamMat = new THREE.MeshBasicMaterial({
      color: 0xffffff,
      transparent: true,
      opacity: 0.42
    });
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

    // 3) CADERNO DE ATALHOS (ao lado esquerdo do PC)
    const notebookGroup = new THREE.Group();
    notebookGroup.userData.interactId = 'notebook';
    notebookGroup.position.set(-0.62, 0.835, -2.2);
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
    const nbSpine = new THREE.Mesh(
      new THREE.CylinderGeometry(0.014, 0.014, 0.26, 8),
      darkMat
    );
    nbSpine.rotation.x = Math.PI / 2;
    nbSpine.position.y = 0.022;
    notebookGroup.add(nbCover, nbPages, nbSpine);
    this.scene.add(notebookGroup);
    this.interactables.push(notebookGroup);

    // 4) BLOQUINHO DE DESAFIOS (post-it amarelo na direita da mesa)
    const notepadGroup = new THREE.Group();
    notepadGroup.userData.interactId = 'challenges';
    notepadGroup.position.set(0.84, 0.836, -2.14);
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

    // Cama arrumada (parede esquerda)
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

    // Estante com livros coloridos + plantinha (parede direita)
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

    // Vaso de planta no topo da estante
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

    // Pôsteres decorativos nas paredes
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

  applyLightingMode(isNight) {
    this.isNight = Boolean(isNight);
    if (this.isNight) {
      this.scene.background = new THREE.Color(0x0f172a);
      this.hemiLight.color.setHex(0x64748b);
      this.hemiLight.groundColor.setHex(0x1e293b);
      this.hemiLight.intensity = 0.48;
      this.sunLight.color.setHex(0x93c5fd);
      this.sunLight.intensity = 0.28;
      this.lampLight.intensity = 2.0;
      this.lampShadeMat.emissiveIntensity = 1.2;
      this.screenLight.intensity = 0.65;
      this.windowPaneMat.map = this.nightSkyTex;
    } else {
      this.scene.background = new THREE.Color(0xdbeafe);
      this.hemiLight.color.setHex(0xfff4e0);
      this.hemiLight.groundColor.setHex(0x6b4f3a);
      this.hemiLight.intensity = 0.92;
      this.sunLight.color.setHex(0xffe6b3);
      this.sunLight.intensity = 1.2;
      this.lampLight.intensity = 0.45;
      this.lampShadeMat.emissiveIntensity = 0.25;
      this.screenLight.intensity = 0.2;
      this.windowPaneMat.map = this.daySkyTex;
    }
    this.windowPaneMat.needsUpdate = true;

    const iconEl = document.getElementById('day-night-icon');
    const lblEl = document.getElementById('day-night-label');
    if (iconEl) iconEl.textContent = this.isNight ? '🌙' : '☀️';
    if (lblEl) lblEl.textContent = this.isNight ? 'Noite' : 'Dia';
  }

  bindRoomHud() {
    document.getElementById('btn-dismiss-portrait')?.addEventListener('click', () => {
      document.getElementById('portrait-guard')?.classList.add('dismissed');
    });

    document.getElementById('btn-day-night')?.addEventListener('click', () => {
      this.audio.playClick();
      this.applyLightingMode(!this.isNight);
      this.showRoomToast(this.isNight ? 'Modo Noite ativado · Abajur aceso 🌙' : 'Modo Dia ativado · Sol na janela ☀️');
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
      this.enterPcMode();
    } else if (id === 'coffee') {
      this.audio.playCoffeeSip();
      this.controls.triggerSipAnimation();
      this.showRoomToast('Ahhh... café quentinho! Pronto para as planilhas ☕');
    } else if (id === 'notebook') {
      this.book.open();
    } else if (id === 'challenges') {
      this.challenges.openModal();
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
     TRANSIÇÃO QUARTO 3D <-> PC EXCEL (REGRA CRÍTICA: PAUSE/RESUME WEBGL)
     ======================================================================== */
  enterPcMode() {
    this.pause();
    this.controls.setEnabled(false);
    document.getElementById('room-view')?.classList.add('hidden');
    document.getElementById('excel-view')?.classList.remove('hidden');
    this.excel.onFocusEnter();
  }

  exitPcMode() {
    this.input.hideKeyboard();
    this.input.setTrackpadActive(false);
    document.getElementById('excel-view')?.classList.add('hidden');
    document.getElementById('room-view')?.classList.remove('hidden');
    this.controls.setEnabled(true);
    this.resume();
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
      const scale = 0.65 + p * 1.15;
      puff.scale.setScalar(scale);
      puff.material.opacity = Math.sin(p * Math.PI) * 0.44;
    }
  }
}

if (typeof document !== 'undefined') {
  window.addEventListener('DOMContentLoaded', () => {
    new CozyRoomScene();
  });
}
