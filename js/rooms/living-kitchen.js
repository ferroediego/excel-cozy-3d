/**
 * rooms/living-kitchen.js (V6) — Sala de Estar + Cozinha Integrada (PBR Cozy)
 *
 * Mantém grupo 3D, colisões AABB e objetos interativos 100% isolados do Quarto.
 * Apenas 1 cômodo permanece visível na GPU por vez para preservar 60fps no celular.
 *
 * Interações:
 *  - coffee_maker    -> Cafeteira elétrica PBR (prepara café fresquinho + som + fumaça)
 *  - living_tv       -> TV 3D na sala (cicla Lofi Cozy -> Dicas de Fórmulas -> Desligada)
 *  - fridge          -> Geladeira inox escovado (som/toast aconchegante)
 *  - living_window   -> Janela panorâmica (alterna Dia/Noite sincronizado com o Quarto)
 *  - door_to_bedroom -> Porta de madeira com retorno suave para o Quarto
 */

import * as THREE from 'three';

export class LivingKitchenRoom {
  constructor({ pbr, skyTextures, rainTexture }) {
    this.pbr = pbr;
    this.skyTextures = skyTextures;
    this.rainTexture = rainTexture;

    this.group = new THREE.Group();
    this.group.visible = false;
    this.interactables = [];
    this.colliders = [];
    this.placeSurfaces = [];
    this.bounds = { minX: -3.92, maxX: 3.92, minZ: -3.02, maxZ: 3.02 };
    this.spawnPose = { pos: { x: 0, y: 1.54, z: 2.45 }, yaw: 0, pitch: -0.1 };

    this.tvMode = 'lofi'; // 'lofi' | 'tips' | 'off'
    this.tvCanvas = null;
    this.tvCtx = null;
    this.tvTexture = null;
    this.tvScreenMat = null;

    this.windowPaneMats = [];
    this.rainOverlays = [];
    this.floorLampLight = null;
    this.livingCeilingLight = null;
    this.livingBulbMat = null;
    this.kitchenLight = null;
    this.kitchenBulbMat = null;
    this.lampShadeMat = null;

    this.livingLightOn = true;
    this.kitchenLightOn = true;
    this.quality = 'high';
    this.lastIsNight = false;
    this.lastIsRaining = false;

    this.livingSwitches = [];
    this.kitchenSwitches = [];

    // Geladeira funcional (porta articulada + luz interna + prateleiras)
    this.fridgeOpen = false;
    this.fridgeDoorAngle = 0;
    this.fridgeDoorPivot = null;
    this.fridgeInteriorLight = null;
    this.fridgeShelves = [];

    this.brewSteam = [];
    this.brewTimer = 0;
    this.brewLedMat = null;

    this.build();
  }

  registerInteractable(obj, id) {
    obj.userData.interactId = id;
    obj.traverse((child) => {
      if (child.isMesh) {
        child.userData.interactId = id;
        this.interactables.push(child);
      }
    });
  }

  addCollider(minX, maxX, minZ, maxZ) {
    this.colliders.push({ minX, maxX, minZ, maxZ });
  }

  addPlaceSurface(mesh) {
    mesh.userData.placeSurface = true;
    this.placeSurfaces.push(mesh);
  }

  build() {
    const g = this.group;

    // 1) PISOS: Madeira PBR na Sala (X: -4.3..0.8) + Cerâmica Clara na Cozinha (X: 0.8..4.3)
    const livingFloor = new THREE.Mesh(
      new THREE.PlaneGeometry(5.1, 6.8),
      this.pbr.makeWood({ color: 0xe6d4be, repeat: [3.2, 4.2], roughness: 0.68 })
    );
    livingFloor.rotation.x = -Math.PI / 2;
    livingFloor.position.set(-1.75, 0, 0);
    livingFloor.receiveShadow = true;
    g.add(livingFloor);
    this.addPlaceSurface(livingFloor);

    const kitchenFloor = new THREE.Mesh(
      new THREE.PlaneGeometry(3.5, 6.8),
      this.pbr.makeCeramic({ color: 0xeae5dc, repeat: [4, 7], roughness: 0.34 })
    );
    kitchenFloor.rotation.x = -Math.PI / 2;
    kitchenFloor.position.set(2.55, 0, 0);
    kitchenFloor.receiveShadow = true;
    g.add(kitchenFloor);
    this.addPlaceSurface(kitchenFloor);

    // Teto suave (sem normalMap para evitar ruído granulado em ângulo rasante da luminária)
    const ceiling = new THREE.Mesh(
      new THREE.PlaneGeometry(8.6, 6.8),
      this.pbr.makePlaster({ color: 0xfaf5ee, repeat: [4, 3], roughness: 0.96, useNormal: false })
    );
    ceiling.rotation.x = Math.PI / 2;
    ceiling.position.y = 3.1;
    g.add(ceiling);

    // Paredes em Reboco PBR
    const wallMain = this.pbr.makePlaster({ color: 0xf4eadb, repeat: [4, 2] });
    const wallAccent = this.pbr.makePlaster({ color: 0xe7dac7, repeat: [4, 2] });
    const wallBack = new THREE.Mesh(new THREE.PlaneGeometry(8.6, 3.1), wallMain);
    wallBack.position.set(0, 1.55, -3.4);
    wallBack.receiveShadow = true;
    g.add(wallBack);

    const wallFront = new THREE.Mesh(new THREE.PlaneGeometry(8.6, 3.1), wallAccent);
    wallFront.rotation.y = Math.PI;
    wallFront.position.set(0, 1.55, 3.4);
    wallFront.receiveShadow = true;
    g.add(wallFront);

    const wallLeft = new THREE.Mesh(new THREE.PlaneGeometry(6.8, 3.1), wallAccent);
    wallLeft.rotation.y = Math.PI / 2;
    wallLeft.position.set(-4.3, 1.55, 0);
    wallLeft.receiveShadow = true;
    g.add(wallLeft);

    const wallRight = new THREE.Mesh(new THREE.PlaneGeometry(6.8, 3.1), wallMain);
    wallRight.rotation.y = -Math.PI / 2;
    wallRight.position.set(4.3, 1.55, 0);
    wallRight.receiveShadow = true;
    g.add(wallRight);

    // Rodapés
    const baseMat = this.pbr.makeWood({ color: 0x6f4a2e, repeat: [4, 1], roughness: 0.65 });
    const bb1 = new THREE.Mesh(new THREE.BoxGeometry(8.6, 0.1, 0.04), baseMat);
    bb1.position.set(0, 0.05, -3.38);
    g.add(bb1);
    const bb2 = new THREE.Mesh(new THREE.BoxGeometry(8.6, 0.1, 0.04), baseMat);
    bb2.position.set(0, 0.05, 3.38);
    g.add(bb2);

    // Luzes dedicadas do cômodo (sem PointLight castShadow cubemap 6-pass que matava o FPS mobile)
    this.floorLampLight = new THREE.PointLight(0xffb86b, 1.1, 8.5, 1.4);
    this.floorLampLight.position.set(-3.55, 1.85, -2.5);
    g.add(this.floorLampLight);

    // Luminária de Teto da Sala (posicionada em Y: 2.68 para iluminação suave sem manchar o teto)
    this.livingCeilingLight = new THREE.PointLight(0xfff0d4, 1.5, 12.0, 1.08);
    this.livingCeilingLight.position.set(-2.0, 2.68, -0.45);
    this.livingCeilingLight.castShadow = false;
    g.add(this.livingCeilingLight);

    // Luminária de Teto da Cozinha
    this.kitchenLight = new THREE.PointLight(0xfff5e4, 1.45, 12.0, 1.08);
    this.kitchenLight.position.set(2.45, 2.68, -0.6);
    this.kitchenLight.castShadow = false;
    g.add(this.kitchenLight);

    this.livingBulbMat = this.buildCeilingFixture({ x: -2.0, z: -0.45, radius: 0.3 });
    this.kitchenBulbMat = this.buildCeilingFixture({ x: 2.45, z: -0.6, radius: 0.28 });

    // 2) SALA DE ESTAR (METADE ESQUERDA)
    this.buildLivingArea();

    // 3) COZINHA INTEGRADA (METADE DIREITA)
    this.buildKitchenArea();

    // 4) JANELAS SINCRONIZADAS (DIA/NOITE + CHUVA)
    this.buildSyncedWindow({ x: -4.27, y: 1.78, z: -0.45, rotY: Math.PI / 2, w: 2.1, h: 1.25 });
    this.buildSyncedWindow({ x: 4.27, y: 1.88, z: -1.65, rotY: -Math.PI / 2, w: 1.45, h: 0.95 });

    // 5) PORTA DE VOLTA AO QUARTO (PAREDE FRONTAL Z = 3.36)
    this.buildReturnDoor();

    // 6) INTERRUPTORES ESTRATÉGICOS (AO LADO DA PORTA + PAREDE DA COZINHA)
    this.livingSwitches.push(
      this.buildWallSwitch({ x: -0.78, y: 1.28, z: 3.37, rotY: Math.PI, interactId: 'switch_living' })
    );
    this.kitchenSwitches.push(
      this.buildWallSwitch({ x: 0.78, y: 1.28, z: 3.37, rotY: Math.PI, interactId: 'switch_kitchen' }),
      this.buildWallSwitch({ x: 4.27, y: 1.28, z: 1.15, rotY: -Math.PI / 2, interactId: 'switch_kitchen' })
    );
    this.syncSwitchVisuals();
  }

  buildCeilingFixture({ x, z, radius = 0.28 }) {
    const fixture = new THREE.Group();
    fixture.position.set(x, 3.07, z);

    const rimMat = this.pbr.makeMetal({ color: 0x334155, roughness: 0.3, metalness: 0.85 });
    const rim = new THREE.Mesh(new THREE.CylinderGeometry(radius + 0.03, radius + 0.04, 0.045, 24), rimMat);
    fixture.add(rim);

    const bulbMat = new THREE.MeshStandardMaterial({
      color: 0xfff8e7,
      emissive: 0xffe4b5,
      emissiveIntensity: 0.95,
      roughness: 0.25
    });
    const diffuser = new THREE.Mesh(new THREE.CylinderGeometry(radius * 0.9, radius * 0.85, 0.035, 24), bulbMat);
    diffuser.position.y = -0.02;
    fixture.add(diffuser);

    this.group.add(fixture);
    return bulbMat;
  }

  buildWallSwitch({ x, y, z, rotY = 0, interactId }) {
    const sw = new THREE.Group();
    sw.position.set(x, y, z);
    sw.rotation.y = rotY;

    const plateMat = this.pbr.makeCeramic({ color: 0xf1f5f9, roughness: 0.25 });
    const plate = new THREE.Mesh(new THREE.BoxGeometry(0.11, 0.16, 0.022), plateMat);
    sw.add(plate);

    const rocker = new THREE.Mesh(
      new THREE.BoxGeometry(0.052, 0.082, 0.022),
      this.pbr.makeCeramic({ color: 0xffffff, roughness: 0.18 })
    );
    rocker.position.z = 0.012;
    sw.add(rocker);

    // LED guia para localizar o interruptor facilmente no escuro
    const ledMat = new THREE.MeshStandardMaterial({
      color: 0xf59e0b,
      emissive: 0xf59e0b,
      emissiveIntensity: 0.9
    });
    const led = new THREE.Mesh(new THREE.BoxGeometry(0.026, 0.008, 0.006), ledMat);
    led.position.set(0, 0.058, 0.014);
    sw.add(led);

    // Hitbox generosa para toque/mira confortável no celular
    const hit = new THREE.Mesh(
      new THREE.BoxGeometry(0.38, 0.46, 0.24),
      new THREE.MeshBasicMaterial({ visible: false })
    );
    hit.position.z = 0.05;
    sw.add(hit);

    this.group.add(sw);
    this.registerInteractable(sw, interactId);
    return { rocker, ledMat };
  }

  syncSwitchVisuals() {
    for (const sw of this.livingSwitches) {
      sw.rocker.rotation.x = this.livingLightOn ? -0.22 : 0.22;
      sw.ledMat.color.setHex(this.livingLightOn ? 0x22c55e : 0xf59e0b);
      sw.ledMat.emissive.setHex(this.livingLightOn ? 0x22c55e : 0xf59e0b);
      sw.ledMat.emissiveIntensity = this.livingLightOn ? 0.55 : 1.15;
    }
    for (const sw of this.kitchenSwitches) {
      sw.rocker.rotation.x = this.kitchenLightOn ? -0.22 : 0.22;
      sw.ledMat.color.setHex(this.kitchenLightOn ? 0x22c55e : 0xf59e0b);
      sw.ledMat.emissive.setHex(this.kitchenLightOn ? 0x22c55e : 0xf59e0b);
      sw.ledMat.emissiveIntensity = this.kitchenLightOn ? 0.55 : 1.15;
    }
  }

  buildLivingArea() {
    const g = this.group;
    const sofaFabric = this.pbr.makeFabric({ color: 0x5c7a89, repeat: [3, 2], roughness: 0.92 });
    const cushionFabric = this.pbr.makeFabric({ color: 0xe6b87d, repeat: [2, 2], roughness: 0.9 });
    const rugMat = this.pbr.makeFabric({ color: 0xd9c2a3, repeat: [4, 3], roughness: 0.95 });
    const woodWarm = this.pbr.makeWood({ color: 0xb98a60, repeat: [2, 1], roughness: 0.58 });
    const woodDark = this.pbr.makeWood({ color: 0x6b462b, repeat: [2, 1], roughness: 0.62 });
    const metalDark = this.pbr.makeMetal({ color: 0x2a3441, roughness: 0.35, metalness: 0.82 });

    // Tapete aconchegante
    const rug = new THREE.Mesh(new THREE.BoxGeometry(3.1, 0.02, 2.3), rugMat);
    rug.position.set(-2.0, 0.01, -0.45);
    rug.receiveShadow = true;
    g.add(rug);

    // Sofá aconchegante de 3 lugares + chaise (X: -2.0, Z: 0.95, voltado para -Z)
    const sofaBase = new THREE.Mesh(new THREE.BoxGeometry(2.35, 0.32, 0.92), sofaFabric);
    sofaBase.position.set(-2.0, 0.24, 0.95);
    sofaBase.castShadow = true;
    sofaBase.receiveShadow = true;
    g.add(sofaBase);

    const sofaBack = new THREE.Mesh(new THREE.BoxGeometry(2.35, 0.56, 0.24), sofaFabric);
    sofaBack.position.set(-2.0, 0.64, 1.3);
    sofaBack.castShadow = true;
    g.add(sofaBack);

    // Braços do sofá
    for (const sx of [-3.08, -0.92]) {
      const arm = new THREE.Mesh(new THREE.BoxGeometry(0.22, 0.54, 0.92), sofaFabric);
      arm.position.set(sx, 0.42, 0.95);
      arm.castShadow = true;
      g.add(arm);
    }
    // Almofadas coloridas
    for (const [px, col] of [[-2.65, 0xe8b574], [-1.35, 0x2d8a5b]]) {
      const pil = new THREE.Mesh(
        new THREE.BoxGeometry(0.38, 0.32, 0.14),
        this.pbr.makeFabric({ color: col, repeat: [1, 1] })
      );
      pil.position.set(px, 0.56, 1.12);
      pil.rotation.x = -0.18;
      pil.rotation.z = px < -2 ? 0.12 : -0.12;
      pil.castShadow = true;
      g.add(pil);
    }
    this.addCollider(-3.28, -0.74, 0.42, 1.52);

    // Mesa de Centro chanfrada (X: -2.0, Z: -0.45)
    const ctTop = new THREE.Mesh(new THREE.BoxGeometry(1.18, 0.06, 0.66), woodWarm);
    ctTop.position.set(-2.0, 0.42, -0.45);
    ctTop.castShadow = true;
    ctTop.receiveShadow = true;
    g.add(ctTop);
    this.addPlaceSurface(ctTop);
    for (const [lx, lz] of [[-2.5, -0.7], [-1.5, -0.7], [-2.5, -0.2], [-1.5, -0.2]]) {
      const leg = new THREE.Mesh(new THREE.CylinderGeometry(0.025, 0.02, 0.4, 10), metalDark);
      leg.position.set(lx, 0.2, lz);
      leg.castShadow = true;
      g.add(leg);
    }
    // Revistas + vasinho na mesa de centro
    const mag = new THREE.Mesh(
      new THREE.BoxGeometry(0.28, 0.02, 0.2),
      new THREE.MeshStandardMaterial({ color: 0x217346, roughness: 0.6 })
    );
    mag.position.set(-2.22, 0.46, -0.42);
    mag.rotation.y = 0.2;
    g.add(mag);
    this.addCollider(-2.68, -1.32, -0.86, -0.05);

    // Rack + TV 3D Interativa (X: -2.0, Z: -3.02)
    const rack = new THREE.Mesh(new THREE.BoxGeometry(2.1, 0.52, 0.5), woodDark);
    rack.position.set(-2.0, 0.26, -3.06);
    rack.castShadow = true;
    rack.receiveShadow = true;
    g.add(rack);

    const tvGroup = new THREE.Group();
    const tvFrame = new THREE.Mesh(new THREE.BoxGeometry(1.56, 0.92, 0.06), metalDark);
    tvFrame.position.set(-2.0, 1.18, -3.14);
    tvFrame.castShadow = true;
    tvGroup.add(tvFrame);

    const tvStand = new THREE.Mesh(new THREE.BoxGeometry(0.45, 0.24, 0.08), metalDark);
    tvStand.position.set(-2.0, 0.64, -3.14);
    tvGroup.add(tvStand);

    this.tvCanvas = document.createElement('canvas');
    this.tvCanvas.width = 512;
    this.tvCanvas.height = 288;
    this.tvCtx = this.tvCanvas.getContext('2d');
    this.tvTexture = new THREE.CanvasTexture(this.tvCanvas);
    this.tvTexture.colorSpace = THREE.SRGBColorSpace;
    this.tvScreenMat = new THREE.MeshStandardMaterial({
      map: this.tvTexture,
      emissive: 0xffffff,
      emissiveMap: this.tvTexture,
      emissiveIntensity: 0.42,
      roughness: 0.16,
      metalness: 0.15
    });
    const tvScreen = new THREE.Mesh(new THREE.PlaneGeometry(1.44, 0.82), this.tvScreenMat);
    tvScreen.position.set(-2.0, 1.18, -3.108);
    tvGroup.add(tvScreen);

    g.add(tvGroup);
    this.registerInteractable(tvGroup, 'living_tv');
    this.redrawTV();
    this.addCollider(-3.12, -0.88, -3.4, -2.72);

    // Luminária de Piso Cozy (X: -3.55, Z: -2.75)
    const pole = new THREE.Mesh(new THREE.CylinderGeometry(0.025, 0.03, 1.65, 10), metalDark);
    pole.position.set(-3.55, 0.825, -2.75);
    pole.castShadow = true;
    g.add(pole);

    this.lampShadeMat = new THREE.MeshStandardMaterial({
      color: 0xfff3d6,
      emissive: 0xffb347,
      emissiveIntensity: 0.65,
      roughness: 0.6
    });
    const shade = new THREE.Mesh(new THREE.CylinderGeometry(0.16, 0.26, 0.34, 16), this.lampShadeMat);
    shade.position.set(-3.55, 1.72, -2.75);
    g.add(shade);
    this.addCollider(-3.88, -3.22, -3.1, -2.45);
  }

  buildKitchenArea() {
    const g = this.group;
    const cabinetWood = this.pbr.makeWood({ color: 0xc9a37b, repeat: [2, 1], roughness: 0.56 });
    const counterStone = this.pbr.makeCeramic({ color: 0x334155, repeat: [3, 1], roughness: 0.2 });
    const stainless = this.pbr.makeMetal({ color: 0xd8e0e8, repeat: [1, 2], roughness: 0.28, metalness: 0.88 });
    const metalDark = this.pbr.makeMetal({ color: 0x1e293b, roughness: 0.3, metalness: 0.85 });

    // Bancada Fundo (X: 2.0..4.25, Z: -2.95)
    const backCab = new THREE.Mesh(new THREE.BoxGeometry(2.25, 0.88, 0.72), cabinetWood);
    backCab.position.set(3.12, 0.44, -3.02);
    backCab.castShadow = true;
    backCab.receiveShadow = true;
    g.add(backCab);

    const backTop = new THREE.Mesh(new THREE.BoxGeometry(2.3, 0.06, 0.78), counterStone);
    backTop.position.set(3.12, 0.91, -3.0);
    backTop.receiveShadow = true;
    g.add(backTop);
    this.addPlaceSurface(backTop);

    // Armário aéreo acima da bancada fundo
    const upperCab = new THREE.Mesh(new THREE.BoxGeometry(2.15, 0.64, 0.4), cabinetWood);
    upperCab.position.set(3.12, 2.15, -3.18);
    upperCab.castShadow = true;
    g.add(upperCab);

    // Bancada Lateral Direita (X: 3.9, Z: -2.6..1.1)
    const sideCab = new THREE.Mesh(new THREE.BoxGeometry(0.72, 0.88, 3.7), cabinetWood);
    sideCab.position.set(3.92, 0.44, -0.75);
    sideCab.castShadow = true;
    sideCab.receiveShadow = true;
    g.add(sideCab);

    const sideTop = new THREE.Mesh(new THREE.BoxGeometry(0.78, 0.06, 3.76), counterStone);
    sideTop.position.set(3.9, 0.91, -0.75);
    sideTop.receiveShadow = true;
    g.add(sideTop);
    this.addPlaceSurface(sideTop);

    // Pia inox + torneira curva (X: 3.9, Z: -1.65)
    const sink = new THREE.Mesh(new THREE.BoxGeometry(0.46, 0.03, 0.68), stainless);
    sink.position.set(3.88, 0.942, -1.65);
    g.add(sink);
    const faucet = new THREE.Mesh(new THREE.TorusGeometry(0.11, 0.016, 8, 16, Math.PI), stainless);
    faucet.position.set(4.06, 1.12, -1.65);
    faucet.rotation.y = Math.PI / 2;
    g.add(faucet);

    // Puxadores metálicos nas portas dos armários
    for (let i = 0; i < 4; i++) {
      const h = new THREE.Mesh(new THREE.BoxGeometry(0.02, 0.14, 0.02), stainless);
      h.position.set(3.55, 0.68, -2.0 + i * 0.85);
      g.add(h);
    }

    this.addCollider(1.9, 4.3, -3.4, -2.55);
    this.addCollider(3.42, 4.3, -2.65, 1.2);

    // =========================================================================
    // GELADEIRA FUNCIONAL OCA COM PORTA ARTICULADA + LUZ INTERNA + PRATELEIRAS
    // =========================================================================
    const innerWhite = this.pbr.makeCeramic({ color: 0xf8fafc, roughness: 0.25 });
    const glassShelfMat = new THREE.MeshStandardMaterial({
      color: 0xe0f2fe,
      transparent: true,
      opacity: 0.55,
      roughness: 0.12,
      metalness: 0.15
    });

    const fx = 1.35;
    const fz = -2.96;
    const fridgeShell = new THREE.Group();

    // Fundo, laterais, base e topo (gabinete oco)
    const fBack = new THREE.Mesh(new THREE.BoxGeometry(0.86, 1.98, 0.06), stainless);
    fBack.position.set(fx, 0.99, fz - 0.36);
    const fInnerBack = new THREE.Mesh(new THREE.PlaneGeometry(0.76, 1.84), innerWhite);
    fInnerBack.position.set(fx, 0.99, fz - 0.325);
    const fLeft = new THREE.Mesh(new THREE.BoxGeometry(0.055, 1.98, 0.76), stainless);
    fLeft.position.set(fx - 0.402, 0.99, fz);
    const fRight = new THREE.Mesh(new THREE.BoxGeometry(0.055, 1.98, 0.76), stainless);
    fRight.position.set(fx + 0.402, 0.99, fz);
    const fTop = new THREE.Mesh(new THREE.BoxGeometry(0.86, 0.06, 0.76), stainless);
    fTop.position.set(fx, 1.95, fz);
    const fBottom = new THREE.Mesh(new THREE.BoxGeometry(0.86, 0.14, 0.76), stainless);
    fBottom.position.set(fx, 0.07, fz);
    fridgeShell.add(fBack, fInnerBack, fLeft, fRight, fTop, fBottom);

    // 2 Prateleiras internas de vidro (superfícies de colocação quando aberta)
    for (const sy of [0.72, 1.24]) {
      const shelf = new THREE.Mesh(new THREE.BoxGeometry(0.74, 0.024, 0.64), glassShelfMat);
      shelf.position.set(fx, sy, fz + 0.02);
      shelf.visible = false; // visível apenas com a porta aberta para não interceptar raycast
      fridgeShell.add(shelf);
      this.fridgeShelves.push(shelf);
      this.addPlaceSurface(shelf);
    }

    // Botão interno "🛒 Reabastecer" no fundo superior da geladeira
    const restockBtn = new THREE.Mesh(
      new THREE.BoxGeometry(0.24, 0.075, 0.025),
      new THREE.MeshStandardMaterial({ color: 0x22c55e, emissive: 0x16a34a, emissiveIntensity: 0.45 })
    );
    restockBtn.position.set(fx, 1.74, fz - 0.31);
    fridgeShell.add(restockBtn);
    this.registerInteractable(restockBtn, 'fridge_restock');

    // Luz interna fria da geladeira (visible=false quando fechada para poupar shader)
    this.fridgeInteriorLight = new THREE.PointLight(0xeef6ff, 0, 3.0, 1.4);
    this.fridgeInteriorLight.position.set(fx, 1.66, fz + 0.04);
    this.fridgeInteriorLight.visible = false;
    fridgeShell.add(this.fridgeInteriorLight);

    g.add(fridgeShell);

    // Porta articulada da geladeira (dobradiça na lateral direita X = fx + 0.42, Z = fz + 0.38)
    this.fridgeDoorPivot = new THREE.Group();
    this.fridgeDoorPivot.position.set(fx + 0.42, 0, fz + 0.38);

    const doorPanel = new THREE.Mesh(new THREE.BoxGeometry(0.85, 1.94, 0.05), stainless);
    doorPanel.position.set(-0.425, 0.99, 0.025);
    doorPanel.castShadow = true;
    doorPanel.receiveShadow = true;

    const doorGap = new THREE.Mesh(new THREE.BoxGeometry(0.86, 0.02, 0.02), metalDark);
    doorGap.position.set(-0.425, 1.32, 0.052);

    for (const py of [1.55, 0.98]) {
      const handle = new THREE.Mesh(new THREE.BoxGeometry(0.032, 0.34, 0.055), metalDark);
      handle.position.set(-0.76, py, 0.075);
      this.fridgeDoorPivot.add(handle);
    }
    const disp = new THREE.Mesh(
      new THREE.BoxGeometry(0.16, 0.22, 0.02),
      new THREE.MeshStandardMaterial({ color: 0x0f172a, emissive: 0x38bdf8, emissiveIntensity: 0.55 })
    );
    disp.position.set(-0.39, 1.56, 0.052);

    this.fridgeDoorPivot.add(doorPanel, doorGap, disp);
    g.add(this.fridgeDoorPivot);
    this.registerInteractable(this.fridgeDoorPivot, 'fridge_door');
    this.addCollider(0.84, 1.88, -3.4, -2.48);

    // CAFETEIRA INTERATIVA PBR NA BANCADA (X: 3.74, Y: 0.94, Z: -0.45)
    const cmGroup = new THREE.Group();
    cmGroup.position.set(3.74, 0.94, -0.45);
    cmGroup.rotation.y = -Math.PI / 2; // Virada para o centro da cozinha (-X)

    const cmBase = new THREE.Mesh(new THREE.BoxGeometry(0.32, 0.06, 0.26), metalDark);
    cmBase.position.y = 0.03;
    cmGroup.add(cmBase);

    const cmTower = new THREE.Mesh(new THREE.BoxGeometry(0.3, 0.36, 0.14), stainless);
    cmTower.position.set(0, 0.22, -0.06);
    cmTower.castShadow = true;
    cmGroup.add(cmTower);

    const cmHead = new THREE.Mesh(new THREE.BoxGeometry(0.3, 0.1, 0.24), metalDark);
    cmHead.position.set(0, 0.36, 0.0);
    cmHead.castShadow = true;
    cmGroup.add(cmHead);

    // Jarra de vidro com café quentinho
    const carafeGlass = new THREE.Mesh(
      new THREE.CylinderGeometry(0.075, 0.085, 0.17, 14),
      new THREE.MeshStandardMaterial({
        color: 0xe2e8f0,
        transparent: true,
        opacity: 0.45,
        roughness: 0.12,
        metalness: 0.18
      })
    );
    carafeGlass.position.set(0, 0.145, 0.045);
    cmGroup.add(carafeGlass);

    const carafeLiquid = new THREE.Mesh(
      new THREE.CylinderGeometry(0.068, 0.076, 0.1, 14),
      new THREE.MeshStandardMaterial({ color: 0x3b1f0e, roughness: 0.15 })
    );
    carafeLiquid.position.set(0, 0.11, 0.045);
    cmGroup.add(carafeLiquid);

    // LED indicador da cafeteira
    this.brewLedMat = new THREE.MeshStandardMaterial({
      color: 0xf59e0b,
      emissive: 0xf59e0b,
      emissiveIntensity: 0.9
    });
    const led = new THREE.Mesh(new THREE.SphereGeometry(0.014, 10, 10), this.brewLedMat);
    led.position.set(0.1, 0.36, 0.122);
    cmGroup.add(led);

    // Fumacinha animada subindo da cafeteira
    for (let i = 0; i < 6; i++) {
      const puff = new THREE.Mesh(
        new THREE.SphereGeometry(0.024, 8, 8),
        new THREE.MeshBasicMaterial({ color: 0xffffff, transparent: true, opacity: 0.32 })
      );
      puff.userData = { phase: i / 6, ox: (i % 3 - 1) * 0.025 };
      cmGroup.add(puff);
      this.brewSteam.push(puff);
    }

    // Hitbox generosa para toque/mira confortável
    const cmHit = new THREE.Mesh(
      new THREE.BoxGeometry(0.46, 0.54, 0.42),
      new THREE.MeshBasicMaterial({ visible: false })
    );
    cmHit.position.set(0, 0.24, 0);
    cmGroup.add(cmHit);

    g.add(cmGroup);
    this.registerInteractable(cmGroup, 'coffee_maker');

    // Mesa bistrô pequena na cozinha (X: 2.15, Z: 1.35)
    const bistroTop = new THREE.Mesh(new THREE.CylinderGeometry(0.48, 0.48, 0.05, 18), cabinetWood);
    bistroTop.position.set(2.15, 0.78, 1.35);
    bistroTop.castShadow = true;
    bistroTop.receiveShadow = true;
    g.add(bistroTop);
    this.addPlaceSurface(bistroTop);
    const bistroLeg = new THREE.Mesh(new THREE.CylinderGeometry(0.04, 0.06, 0.76, 12), metalDark);
    bistroLeg.position.set(2.15, 0.38, 1.35);
    g.add(bistroLeg);
    this.addCollider(1.55, 2.75, 0.75, 1.95);
  }

  /** Constrói os 5 alimentos 3D PBR dentro da geladeira e registra no Inventory3DManager */
  registerFridgeFoods(inventory) {
    const pbr = this.pbr;

    // 1) Sanduíche Natural
    const sandwich = new THREE.Group();
    const breadMat = pbr.makeFabric({ color: 0xe6b87d, roughness: 0.86 });
    const plate = new THREE.Mesh(new THREE.CylinderGeometry(0.105, 0.09, 0.014, 16), pbr.makeCeramic({ color: 0xffffff }));
    plate.position.y = 0.007;
    const b1 = new THREE.Mesh(new THREE.BoxGeometry(0.13, 0.02, 0.12), breadMat);
    b1.position.y = 0.024;
    const lettuce = new THREE.Mesh(new THREE.BoxGeometry(0.138, 0.012, 0.128), new THREE.MeshStandardMaterial({ color: 0x22c55e, roughness: 0.7 }));
    lettuce.position.y = 0.039;
    const cheese = new THREE.Mesh(new THREE.BoxGeometry(0.13, 0.01, 0.12), new THREE.MeshStandardMaterial({ color: 0xfacc15, roughness: 0.45 }));
    cheese.position.y = 0.049;
    const tomato = new THREE.Mesh(new THREE.CylinderGeometry(0.045, 0.045, 0.01, 12), new THREE.MeshStandardMaterial({ color: 0xef4444, roughness: 0.35 }));
    tomato.position.y = 0.058;
    const b2 = new THREE.Mesh(new THREE.BoxGeometry(0.13, 0.02, 0.12), breadMat);
    b2.position.y = 0.072;
    const swHit = new THREE.Mesh(new THREE.BoxGeometry(0.22, 0.16, 0.22), new THREE.MeshBasicMaterial({ visible: false }));
    swHit.position.y = 0.06;
    sandwich.add(plate, b1, lettuce, cheese, tomato, b2, swHit);

    // 2) Maçã Vermelha
    const apple = new THREE.Group();
    const appleBody = new THREE.Mesh(new THREE.SphereGeometry(0.056, 16, 14), pbr.makeCeramic({ color: 0xdc2626, roughness: 0.18 }));
    appleBody.scale.set(1, 0.92, 1);
    appleBody.position.y = 0.052;
    const stem = new THREE.Mesh(new THREE.CylinderGeometry(0.005, 0.006, 0.028, 6), new THREE.MeshStandardMaterial({ color: 0x713f12 }));
    stem.position.y = 0.11;
    const leaf = new THREE.Mesh(new THREE.BoxGeometry(0.032, 0.006, 0.016), new THREE.MeshStandardMaterial({ color: 0x22c55e }));
    leaf.position.set(0.018, 0.114, 0);
    leaf.rotation.z = 0.35;
    const apHit = new THREE.Mesh(new THREE.BoxGeometry(0.18, 0.16, 0.18), new THREE.MeshBasicMaterial({ visible: false }));
    apHit.position.y = 0.06;
    apple.add(appleBody, stem, leaf, apHit);

    // 3) Suco de Laranja (Caixinha + canudo)
    const juice = new THREE.Group();
    const carton = new THREE.Mesh(new THREE.BoxGeometry(0.076, 0.165, 0.076), pbr.makeCeramic({ color: 0xf97316, roughness: 0.35 }));
    carton.position.y = 0.082;
    const band = new THREE.Mesh(new THREE.BoxGeometry(0.079, 0.042, 0.079), new THREE.MeshStandardMaterial({ color: 0xfef3c7, roughness: 0.5 }));
    band.position.y = 0.095;
    const straw = new THREE.Mesh(new THREE.CylinderGeometry(0.006, 0.006, 0.065, 8), new THREE.MeshStandardMaterial({ color: 0xffffff }));
    straw.position.set(0.015, 0.19, 0);
    straw.rotation.z = -0.25;
    const jHit = new THREE.Mesh(new THREE.BoxGeometry(0.16, 0.24, 0.16), new THREE.MeshBasicMaterial({ visible: false }));
    jHit.position.y = 0.11;
    juice.add(carton, band, straw, jHit);

    // 4) Fatia de Bolo com Morango
    const cake = new THREE.Group();
    const cPlate = new THREE.Mesh(new THREE.CylinderGeometry(0.1, 0.085, 0.014, 16), pbr.makeCeramic({ color: 0xfff8eb }));
    cPlate.position.y = 0.007;
    const sponge = new THREE.Mesh(new THREE.CylinderGeometry(0.075, 0.075, 0.075, 3), pbr.makeFabric({ color: 0xfde68a, roughness: 0.82 }));
    sponge.position.y = 0.052;
    const frosting = new THREE.Mesh(new THREE.CylinderGeometry(0.078, 0.078, 0.022, 3), pbr.makeCeramic({ color: 0x5c3317, roughness: 0.22 }));
    frosting.position.y = 0.096;
    const berry = new THREE.Mesh(new THREE.SphereGeometry(0.02, 10, 10), pbr.makeCeramic({ color: 0xe11d48, roughness: 0.2 }));
    berry.position.y = 0.118;
    const ckHit = new THREE.Mesh(new THREE.BoxGeometry(0.2, 0.18, 0.2), new THREE.MeshBasicMaterial({ visible: false }));
    ckHit.position.y = 0.07;
    cake.add(cPlate, sponge, frosting, berry, ckHit);

    // 5) Garrafa de Água Gelada
    const water = new THREE.Group();
    const bottle = new THREE.Mesh(
      new THREE.CylinderGeometry(0.036, 0.038, 0.18, 14),
      new THREE.MeshStandardMaterial({ color: 0xbae6fd, transparent: true, opacity: 0.72, roughness: 0.12, metalness: 0.15 })
    );
    bottle.position.y = 0.09;
    const label = new THREE.Mesh(new THREE.CylinderGeometry(0.038, 0.038, 0.055, 14), new THREE.MeshStandardMaterial({ color: 0x0284c7, roughness: 0.4 }));
    label.position.y = 0.095;
    const cap = new THREE.Mesh(new THREE.CylinderGeometry(0.018, 0.018, 0.024, 12), new THREE.MeshStandardMaterial({ color: 0x0369a1 }));
    cap.position.y = 0.192;
    const wHit = new THREE.Mesh(new THREE.BoxGeometry(0.16, 0.24, 0.16), new THREE.MeshBasicMaterial({ visible: false }));
    wHit.position.y = 0.11;
    water.add(bottle, label, cap, wHit);

    const defs = [
      { id: 'food_sandwich', name: 'Sanduíche Natural', icon: '🥪', mesh: sandwich, pos: { x: 1.14, y: 0.735, z: -2.92 }, useLabel: '🍴 Comer' },
      { id: 'food_apple', name: 'Maçã Vermelha', icon: '🍎', mesh: apple, pos: { x: 1.37, y: 0.735, z: -2.86 }, useLabel: '🍴 Comer' },
      { id: 'food_juice', name: 'Suco de Laranja', icon: '🧃', mesh: juice, pos: { x: 1.58, y: 0.735, z: -2.92 }, useLabel: '🥤 Beber' },
      { id: 'food_cake', name: 'Fatia de Bolo', icon: '🍰', mesh: cake, pos: { x: 1.18, y: 1.255, z: -2.90 }, useLabel: '🍴 Comer' },
      { id: 'food_water', name: 'Água Gelada', icon: '💧', mesh: water, pos: { x: 1.52, y: 1.255, z: -2.90 }, useLabel: '🥤 Beber' }
    ];

    for (const d of defs) {
      const item = inventory.registerPortableItem({
        id: d.id,
        name: d.name,
        icon: d.icon,
        category: 'food',
        mesh: d.mesh,
        room: 'living-kitchen',
        pos: d.pos,
        rotY: 0,
        bottomOffset: 0,
        heldScale: 0.95,
        heldOffset: [0, -0.05, 0],
        ghostSize: [0.18, 0.15, 0.18],
        useLabel: d.useLabel
      });
      inventory.attachMeshToRoom(item, 'living-kitchen', d.pos, 0);
    }
  }

  toggleFridgeDoor() {
    this.fridgeOpen = !this.fridgeOpen;
    for (const sh of this.fridgeShelves) {
      sh.visible = this.fridgeOpen;
    }
    if (this.fridgeInteriorLight) {
      this.fridgeInteriorLight.intensity = this.fridgeOpen ? 1.85 : 0;
      this.fridgeInteriorLight.visible = this.fridgeOpen;
    }
    return this.fridgeOpen;
  }

  buildSyncedWindow({ x, y, z, rotY, w, h }) {
    const winGroup = new THREE.Group();
    winGroup.position.set(x, y, z);
    winGroup.rotation.y = rotY;

    const frameMat = this.pbr.makeWood({ color: 0x6b452a, repeat: [1, 1], roughness: 0.6 });
    const paneMat = new THREE.MeshBasicMaterial({ map: this.skyTextures.dayClear });
    const pane = new THREE.Mesh(new THREE.PlaneGeometry(w, h), paneMat);
    winGroup.add(pane);
    this.windowPaneMats.push(paneMat);

    const rainOverlay = new THREE.Mesh(
      new THREE.PlaneGeometry(w - 0.06, h - 0.06),
      new THREE.MeshBasicMaterial({
        map: this.rainTexture,
        transparent: true,
        opacity: 0.85,
        depthWrite: false
      })
    );
    rainOverlay.position.z = 0.015;
    rainOverlay.visible = false;
    winGroup.add(rainOverlay);
    this.rainOverlays.push(rainOverlay);

    // Moldura 3D
    const borders = [
      [w + 0.14, 0.08, 0.08, 0, h / 2 + 0.03],
      [w + 0.14, 0.08, 0.08, 0, -h / 2 - 0.03],
      [0.08, h + 0.06, 0.08, -w / 2 - 0.03, 0],
      [0.08, h + 0.06, 0.08, w / 2 + 0.03, 0],
      [0.05, h, 0.05, 0, 0]
    ];
    for (const [bw, bh, bd, bx, by] of borders) {
      const bar = new THREE.Mesh(new THREE.BoxGeometry(bw, bh, bd), frameMat);
      bar.position.set(bx, by, 0.02);
      winGroup.add(bar);
    }

    this.group.add(winGroup);
    this.registerInteractable(winGroup, 'living_window');
  }

  buildReturnDoor() {
    const doorGroup = new THREE.Group();
    doorGroup.position.set(0, 0, 3.36);
    doorGroup.rotation.y = Math.PI;

    const woodDoor = this.pbr.makeWood({ color: 0x8b5e3c, repeat: [1, 2], roughness: 0.58 });
    const frameMat = this.pbr.makeWood({ color: 0x5c3a21, repeat: [1, 2], roughness: 0.65 });
    const handleMat = this.pbr.makeMetal({ color: 0xe2c06b, roughness: 0.25, metalness: 0.92 });

    const leaf = new THREE.Mesh(new THREE.BoxGeometry(1.02, 2.18, 0.06), woodDoor);
    leaf.position.y = 1.09;
    leaf.castShadow = true;
    doorGroup.add(leaf);

    // Batente
    const topF = new THREE.Mesh(new THREE.BoxGeometry(1.16, 0.08, 0.1), frameMat);
    topF.position.y = 2.22;
    doorGroup.add(topF);
    for (const sx of [-0.54, 0.54]) {
      const sideF = new THREE.Mesh(new THREE.BoxGeometry(0.08, 2.22, 0.1), frameMat);
      sideF.position.set(sx, 1.11, 0);
      doorGroup.add(sideF);
    }

    // Maçaneta metálica PBR
    const knob = new THREE.Mesh(new THREE.SphereGeometry(0.045, 12, 12), handleMat);
    knob.position.set(0.38, 1.04, 0.06);
    doorGroup.add(knob);

    // Plaquinha discreta "Quarto"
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
    sctx.font = 'bold 22px sans-serif';
    sctx.textAlign = 'center';
    sctx.fillText('← QUARTO', 128, 40);
    const signTex = new THREE.CanvasTexture(signCanvas);
    signTex.colorSpace = THREE.SRGBColorSpace;
    const sign = new THREE.Mesh(
      new THREE.PlaneGeometry(0.46, 0.12),
      new THREE.MeshStandardMaterial({ map: signTex, roughness: 0.4 })
    );
    sign.position.set(0, 1.56, 0.036);
    doorGroup.add(sign);

    this.group.add(doorGroup);
    this.registerInteractable(doorGroup, 'door_to_bedroom');
  }

  /* ========================================================================
     INTERAÇÕES & ANIMAÇÕES DO CÔMODO
     ======================================================================== */
  cycleTV() {
    const order = ['lofi', 'tips', 'off'];
    const idx = order.indexOf(this.tvMode);
    this.tvMode = order[(idx + 1) % order.length];
    this.redrawTV();
    if (this.tvMode === 'lofi') return '📺 TV ligada no canal Lofi Cozy 🌅';
    if (this.tvMode === 'tips') return '📺 TV ligada em Dicas de Fórmulas Excel PT-BR 📊';
    return '📺 TV em modo Standby';
  }

  redrawTV() {
    const ctx = this.tvCtx;
    if (!ctx) return;

    if (this.tvMode === 'off') {
      ctx.fillStyle = '#0a0f1a';
      ctx.fillRect(0, 0, 512, 288);
      ctx.fillStyle = '#334155';
      ctx.font = '14px sans-serif';
      ctx.textAlign = 'center';
      ctx.fillText('STANDBY', 256, 150);
      if (this.tvScreenMat) this.tvScreenMat.emissiveIntensity = 0.06;
    } else if (this.tvMode === 'lofi') {
      const grad = ctx.createLinearGradient(0, 0, 0, 288);
      grad.addColorStop(0, '#1e1b4b');
      grad.addColorStop(0.55, '#be185d');
      grad.addColorStop(1, '#f59e0b');
      ctx.fillStyle = grad;
      ctx.fillRect(0, 0, 512, 288);

      // Sol Lofi + silhueta cidade
      ctx.fillStyle = '#fde68a';
      ctx.beginPath();
      ctx.arc(256, 155, 58, 0, Math.PI * 2);
      ctx.fill();
      ctx.fillStyle = '#0f172a';
      const blds = [[0, 190, 70, 98], [75, 165, 55, 123], [135, 200, 80, 88], [310, 180, 75, 108], [390, 158, 60, 130], [452, 192, 60, 96]];
      for (const [bx, by, bw, bh] of blds) ctx.fillRect(bx, by, bw, bh);

      ctx.fillStyle = 'rgba(15, 23, 42, 0.78)';
      ctx.fillRect(16, 16, 220, 42);
      ctx.fillStyle = '#fde68a';
      ctx.textAlign = 'left';
      ctx.font = 'bold 16px sans-serif';
      ctx.fillText('🎧 LOFI COZY · 24/7', 28, 42);
      if (this.tvScreenMat) this.tvScreenMat.emissiveIntensity = 0.55;
    } else {
      ctx.fillStyle = '#0f172a';
      ctx.fillRect(0, 0, 512, 288);
      ctx.fillStyle = '#217346';
      ctx.fillRect(0, 0, 512, 48);
      ctx.fillStyle = '#ffffff';
      ctx.textAlign = 'left';
      ctx.font = 'bold 20px sans-serif';
      ctx.fillText('📊 DICAS DE OURO · EXCEL PT-BR', 20, 31);

      const tips = [
        '• PROCV(A2;Produtos!$A$2:$D$9;2;FALSO) — Busca exata',
        '• SOMASE(intervalo;critério;soma) — Soma condicional',
        '• Tecla F4 ($) — Trava referência no AutoFill ($G$1)',
        '• CTRL + B — Salvar rápido | CTRL + U — Substituir',
        '• Exibir → Congelar Painéis — Fixa cabeçalho ao rolar'
      ];
      ctx.font = '15px monospace';
      ctx.fillStyle = '#e2e8f0';
      tips.forEach((t, i) => ctx.fillText(t, 20, 88 + i * 38));
      if (this.tvScreenMat) this.tvScreenMat.emissiveIntensity = 0.48;
    }

    this.tvTexture.needsUpdate = true;
  }

  triggerBrew() {
    this.brewTimer = 3.8;
  }

  toggleLivingLight() {
    this.livingLightOn = !this.livingLightOn;
    this.syncSwitchVisuals();
    this.applyLightingAndWeather({ isNight: this.lastIsNight, isRaining: this.lastIsRaining });
    return this.livingLightOn;
  }

  toggleKitchenLight() {
    this.kitchenLightOn = !this.kitchenLightOn;
    this.syncSwitchVisuals();
    this.applyLightingAndWeather({ isNight: this.lastIsNight, isRaining: this.lastIsRaining });
    return this.kitchenLightOn;
  }

  applyQuality(quality) {
    this.quality = quality || 'high';
    this.applyLightingAndWeather({ isNight: this.lastIsNight, isRaining: this.lastIsRaining });
  }

  applyLightingAndWeather({ isNight, isRaining }) {
    this.lastIsNight = Boolean(isNight);
    this.lastIsRaining = Boolean(isRaining);

    const key = isNight
      ? (isRaining ? 'nightRain' : 'nightClear')
      : (isRaining ? 'dayRain' : 'dayClear');

    for (const mat of this.windowPaneMats) {
      mat.map = this.skyTextures[key];
      mat.needsUpdate = true;
    }
    for (const ov of this.rainOverlays) {
      ov.visible = isRaining;
    }

    const q = this.quality;
    const isEco = q === 'eco';
    const isUltra = q === 'ultra';

    // Luminária de Piso da Sala (no Eco só liga quando o teto da sala está apagado à noite para manter <= 2 PointLights ativos)
    if (this.floorLampLight) {
      this.floorLampLight.intensity = isNight
        ? (isEco ? (this.livingLightOn ? 0 : 1.75) : isUltra ? 2.15 : 1.9)
        : (isEco ? 0 : 0.6);
      this.floorLampLight.visible = this.floorLampLight.intensity > 0.01;
    }
    if (this.lampShadeMat) {
      this.lampShadeMat.emissiveIntensity = isNight ? (isUltra ? 1.35 : 1.15) : 0.4;
    }

    // Luz de Teto da Sala (controlada pelo interruptor da Sala — sem cubemap shadow 6-pass!)
    if (this.livingCeilingLight) {
      const livingBase = isNight ? (isEco ? 2.95 : isUltra ? 2.75 : 2.55) : (isEco ? 0.95 : 0.85);
      this.livingCeilingLight.intensity = this.livingLightOn ? livingBase : 0;
      this.livingCeilingLight.visible = this.livingCeilingLight.intensity > 0.01;
      this.livingCeilingLight.castShadow = false;
    }
    if (this.livingBulbMat) {
      this.livingBulbMat.emissiveIntensity = this.livingLightOn ? (isNight ? (isUltra ? 1.5 : 1.25) : 0.65) : 0.04;
      this.livingBulbMat.color.setHex(this.livingLightOn ? 0xfff8e7 : 0x94a3b8);
    }

    // Luz de Teto da Cozinha (controlada pelos interruptores da Cozinha)
    if (this.kitchenLight) {
      const kitchenBase = isNight ? (isEco ? 2.85 : isUltra ? 2.65 : 2.45) : (isEco ? 0.95 : 0.85);
      this.kitchenLight.intensity = this.kitchenLightOn ? kitchenBase : 0;
      this.kitchenLight.visible = this.kitchenLight.intensity > 0.01;
    }
    if (this.kitchenBulbMat) {
      this.kitchenBulbMat.emissiveIntensity = this.kitchenLightOn ? (isNight ? (isUltra ? 1.5 : 1.25) : 0.65) : 0.04;
      this.kitchenBulbMat.color.setHex(this.kitchenLightOn ? 0xfff8e7 : 0x94a3b8);
    }
  }

  animate(dt) {
    if (!this.group.visible) return;

    // Animação suave da porta da geladeira (0 <-> +1.72 rad)
    if (this.fridgeDoorPivot) {
      const targetAngle = this.fridgeOpen ? 1.72 : 0;
      const diff = targetAngle - this.fridgeDoorAngle;
      if (Math.abs(diff) > 0.004) {
        this.fridgeDoorAngle += diff * Math.min(1, dt * 8.5);
        this.fridgeDoorPivot.rotation.y = this.fridgeDoorAngle;
      } else if (this.fridgeDoorAngle !== targetAngle) {
        this.fridgeDoorAngle = targetAngle;
        this.fridgeDoorPivot.rotation.y = targetAngle;
      }
    }

    if (this.brewTimer > 0) {
      this.brewTimer = Math.max(0, this.brewTimer - dt);
    }
    const brewing = this.brewTimer > 0;
    if (this.brewLedMat) {
      this.brewLedMat.color.setHex(brewing ? 0x22c55e : 0xf59e0b);
      this.brewLedMat.emissive.setHex(brewing ? 0x22c55e : 0xf59e0b);
      this.brewLedMat.emissiveIntensity = brewing ? 1.45 : 0.7;
    }

    const speed = brewing ? 0.95 : 0.38;
    for (const puff of this.brewSteam) {
      puff.userData.phase = (puff.userData.phase + dt * speed) % 1;
      const p = puff.userData.phase;
      puff.position.set(
        puff.userData.ox + Math.sin(p * Math.PI * 2) * 0.02,
        0.24 + p * (brewing ? 0.34 : 0.18),
        0.045
      );
      puff.scale.setScalar((brewing ? 0.9 : 0.55) + p * 1.1);
      puff.material.opacity = Math.sin(p * Math.PI) * (brewing ? 0.55 : 0.25);
    }
  }
}
