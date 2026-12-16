/**
 * textures-pbr.js (V6) — Biblioteca de Materiais PBR Offline (512×512 PNGs) + PMREMGenerator
 *
 * Carrega os 15 mapas PNG estáticos em assets/textures/ (Albedo + Normal + Roughness)
 * para Madeira, Tecido, Reboco, Metal Escovado e Cerâmica, 100% offline (APK e GitHub Pages).
 * Também gera mapas de ambiente procedurais (Dia / Noite) via THREE.PMREMGenerator
 * para reflexos reais no monitor, cerâmica, metais e troféus PBR.
 */

import * as THREE from 'three';

const PBR_SETS = ['wood', 'fabric', 'plaster', 'metal', 'ceramic'];

export class PBRTextureLibrary {
  constructor(renderer = null) {
    this.renderer = renderer;
    this.loader = new THREE.TextureLoader();
    this.sets = {};
    this.allTextures = [];
    this.pmrem = renderer ? new THREE.PMREMGenerator(renderer) : null;
    this.envMaps = { day: null, night: null };
    this.maxAniso = renderer?.capabilities?.getMaxAnisotropy?.() || 4;

    this.preloadAllSets();
  }

  preloadAllSets() {
    for (const name of PBR_SETS) {
      const albedo = this.loadTex(`assets/textures/${name}_albedo.png`, true);
      const normal = this.loadTex(`assets/textures/${name}_normal.png`, false);
      const roughness = this.loadTex(`assets/textures/${name}_roughness.png`, false);
      this.sets[name] = { albedo, normal, roughness };
    }
  }

  loadTex(url, isColor) {
    const tex = this.loader.load(url);
    tex.wrapS = THREE.RepeatWrapping;
    tex.wrapT = THREE.RepeatWrapping;
    tex.colorSpace = isColor ? THREE.SRGBColorSpace : THREE.NoColorSpace;
    tex.anisotropy = Math.min(4, this.maxAniso);
    this.allTextures.push(tex);
    return tex;
  }

  /** Clona UV repeat de um conjunto PBR sem duplicar o buffer de imagem na GPU */
  getMaps(setName, repeat = [1, 1]) {
    const base = this.sets[setName];
    if (!base) return {};
    const [rx, ry] = repeat;
    if (rx === 1 && ry === 1) {
      return {
        map: base.albedo,
        normalMap: base.normal,
        roughnessMap: base.roughness
      };
    }
    const cloneWithRepeat = (src) => {
      const c = src.clone();
      c.wrapS = THREE.RepeatWrapping;
      c.wrapT = THREE.RepeatWrapping;
      c.repeat.set(rx, ry);
      c.anisotropy = src.anisotropy;
      c.needsUpdate = true;
      this.allTextures.push(c);
      return c;
    };
    return {
      map: cloneWithRepeat(base.albedo),
      normalMap: cloneWithRepeat(base.normal),
      roughnessMap: cloneWithRepeat(base.roughness)
    };
  }

  setAnisotropy(level) {
    const clamped = Math.max(1, Math.min(level, this.maxAniso));
    for (const tex of this.allTextures) {
      tex.anisotropy = clamped;
      tex.needsUpdate = true;
    }
  }

  makeWood({
    color = 0xffffff,
    repeat = [1, 1],
    roughness = 0.72,
    metalness = 0.04,
    normalScale = 0.75,
    envMapIntensity = 0.65
  } = {}) {
    const maps = this.getMaps('wood', repeat);
    return new THREE.MeshStandardMaterial({
      color,
      ...maps,
      roughness,
      metalness,
      normalScale: new THREE.Vector2(normalScale, normalScale),
      envMapIntensity
    });
  }

  makeFabric({
    color = 0xd9c2a3,
    repeat = [2, 2],
    roughness = 0.94,
    metalness = 0.0,
    normalScale = 0.85,
    envMapIntensity = 0.35
  } = {}) {
    const maps = this.getMaps('fabric', repeat);
    return new THREE.MeshStandardMaterial({
      color,
      ...maps,
      roughness,
      metalness,
      normalScale: new THREE.Vector2(normalScale, normalScale),
      envMapIntensity
    });
  }

  makePlaster({
    color = 0xf4eadc,
    repeat = [2, 1],
    roughness = 0.92,
    metalness = 0.0,
    normalScale = 0.48,
    envMapIntensity = 0.4,
    side = THREE.FrontSide
  } = {}) {
    const maps = this.getMaps('plaster', repeat);
    return new THREE.MeshStandardMaterial({
      color,
      ...maps,
      roughness,
      metalness,
      normalScale: new THREE.Vector2(normalScale, normalScale),
      envMapIntensity,
      side
    });
  }

  makeMetal({
    color = 0xd4dbe4,
    repeat = [1, 1],
    roughness = 0.34,
    metalness = 0.86,
    normalScale = 0.45,
    envMapIntensity = 1.05
  } = {}) {
    const maps = this.getMaps('metal', repeat);
    return new THREE.MeshStandardMaterial({
      color,
      ...maps,
      roughness,
      metalness,
      normalScale: new THREE.Vector2(normalScale, normalScale),
      envMapIntensity
    });
  }

  makeCeramic({
    color = 0xfff8ee,
    repeat = [1, 1],
    roughness = 0.16,
    metalness = 0.02,
    normalScale = 0.25,
    envMapIntensity = 1.0
  } = {}) {
    const maps = this.getMaps('ceramic', repeat);
    return new THREE.MeshPhysicalMaterial({
      color,
      ...maps,
      roughness,
      metalness,
      clearcoat: 0.78,
      clearcoatRoughness: 0.12,
      normalScale: new THREE.Vector2(normalScale, normalScale),
      envMapIntensity
    });
  }

  /** Gera mapa de ambiente procedural leve (Dia / Noite) via PMREMGenerator para reflexos reais PBR */
  getEnvMap(isNight = false) {
    if (!this.pmrem) return null;
    const key = isNight ? 'night' : 'day';
    if (this.envMaps[key]) return this.envMaps[key];

    const envScene = new THREE.Scene();
    envScene.background = new THREE.Color(isNight ? 0x0e172a : 0xd9cbb8);

    // Caixa de estúdio aconchegante com painéis emissivos (janela + abajur + bounce piso)
    const addPanel = (w, h, color, pos, rotY = 0, rotX = 0) => {
      const m = new THREE.Mesh(
        new THREE.PlaneGeometry(w, h),
        new THREE.MeshBasicMaterial({ color, side: THREE.DoubleSide })
      );
      m.position.set(pos[0], pos[1], pos[2]);
      m.rotation.set(rotX, rotY, 0);
      envScene.add(m);
    };

    // Janela (luz principal fria/quente)
    addPanel(5.2, 3.0, isNight ? 0x3b6ea5 : 0xfff4d6, [0, 1.8, -4.5], 0, 0);
    // Abajur quente lateral
    addPanel(2.4, 2.2, isNight ? 0xffb35c : 0xffe4b0, [-4.2, 1.4, -1.5], Math.PI / 2, 0);
    // Parede quente oposta
    addPanel(6.0, 3.4, isNight ? 0x1e293b : 0xf2dfc6, [4.5, 1.5, 0], -Math.PI / 2, 0);
    // Teto suave
    addPanel(8.0, 8.0, isNight ? 0x172033 : 0xfff8ec, [0, 4.4, 0], 0, Math.PI / 2);
    // Reflexo do piso de madeira
    addPanel(8.0, 8.0, isNight ? 0x2a1f18 : 0x8f6443, [0, -2.2, 0], 0, -Math.PI / 2);

    const rt = this.pmrem.fromScene(envScene, 0.045);
    this.envMaps[key] = rt.texture;
    return this.envMaps[key];
  }
}
