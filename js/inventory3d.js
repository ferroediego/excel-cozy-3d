/**
 * inventory3d.js (V7) — Sistema de Inventário (Hotbar 5 slots), Mão 3D em 1ª Pessoa,
 * Prévia Fantasma de Posicionamento com Rotação (45°) e Persistência no localStorage.
 *
 * Permite pegar objetos portáteis da mesa, alimentos da geladeira e folhas impressas,
 * transportá-los entre o Quarto e a Sala & Cozinha, posicioná-los em qualquer superfície
 * horizontal e consumir alimentos ou ler folhas diretamente da mão.
 */

import * as THREE from 'three';

const INVENTORY_STORAGE_KEY = 'excelCozy3d_v7_items';
const MAX_SLOTS = 5;

export class Inventory3DManager {
  constructor({ scene, camera, audio, controls, getActiveRoom, getRoomContainer, onToast, onSceneChanged = null }) {
    this.scene = scene;
    this.camera = camera;
    this.audio = audio;
    this.controls = controls;
    this.getActiveRoom = getActiveRoom;
    this.getRoomContainer = getRoomContainer; // (roomName) => { group, interactables, placeSurfaces }
    this.onToast = onToast;
    this.onSceneChanged = onSceneChanged;

    this.items = new Map(); // id -> item descriptor
    this.slots = new Array(MAX_SLOTS).fill(null);
    this.activeSlot = -1;
    this.placeRotationY = 0;
    this.validPlacement = null; // { point: THREE.Vector3, room: string }
    this.raycaster = new THREE.Raycaster();
    this.raycaster.far = 4.2;
    this.centerNdc = new THREE.Vector2(0, 0);
    this.normalMatrix = new THREE.Matrix3();
    this.tmpNormal = new THREE.Vector3();
    this.ghostRaycastAccum = 0;

    // Âncora de mão em 1ª pessoa (presa à câmera, canto inferior direito)
    this.handAnchor = new THREE.Group();
    this.handAnchor.position.set(0.32, -0.25, -0.56);
    this.camera.add(this.handAnchor);

    // Prévia fantasma de posicionamento (anel + caixa guia)
    this.ghostGroup = new THREE.Group();
    this.ghostGroup.visible = false;
    this.ghostRingMat = new THREE.MeshBasicMaterial({
      color: 0x22c55e,
      transparent: true,
      opacity: 0.65,
      side: THREE.DoubleSide,
      depthWrite: false
    });
    const ring = new THREE.Mesh(new THREE.RingGeometry(0.08, 0.125, 24), this.ghostRingMat);
    ring.rotation.x = -Math.PI / 2;
    ring.position.y = 0.008;
    const arrow = new THREE.Mesh(
      new THREE.ConeGeometry(0.032, 0.075, 4),
      new THREE.MeshBasicMaterial({ color: 0x4ade80, transparent: true, opacity: 0.78, depthWrite: false })
    );
    arrow.rotation.x = Math.PI / 2;
    arrow.position.set(0, 0.025, 0.14);
    this.ghostBoxMat = new THREE.MeshBasicMaterial({
      color: 0x4ade80,
      transparent: true,
      opacity: 0.24,
      wireframe: false,
      depthWrite: false
    });
    this.ghostBox = new THREE.Mesh(new THREE.BoxGeometry(0.22, 0.16, 0.22), this.ghostBoxMat);
    this.ghostBox.position.y = 0.085;
    this.ghostGroup.add(ring, arrow, this.ghostBox);
    this.scene.add(this.ghostGroup);

    this.dom = {
      hotbar: document.getElementById('hotbar'),
      heldBar: document.getElementById('held-item-bar'),
      heldName: document.getElementById('held-item-name'),
      btnPlace: document.getElementById('btn-place-item'),
      btnRotate: document.getElementById('btn-rotate-item'),
      btnUse: document.getElementById('btn-use-item'),
      btnDropCancel: document.getElementById('btn-deselect-item')
    };

    this.bindUi();
    this.renderHotbar();
  }

  bindUi() {
    this.dom.btnPlace?.addEventListener('click', () => this.placeHeldItem());
    this.dom.btnRotate?.addEventListener('click', () => {
      this.audio?.playClick();
      this.placeRotationY = (this.placeRotationY + Math.PI / 4) % (Math.PI * 2);
      this.onToast?.(`↻ Rotação: ${Math.round((this.placeRotationY * 180) / Math.PI)}°`);
    });
    this.dom.btnUse?.addEventListener('click', () => this.useHeldItem());
    this.dom.btnDropCancel?.addEventListener('click', () => {
      this.audio?.playClick();
      this.selectSlot(-1);
    });
  }

  registerPortableItem(config) {
    const {
      id,
      name,
      icon = '📦',
      category = 'prop', // 'prop' | 'food' | 'sheet'
      mesh,
      room = 'bedroom',
      pos = null,
      rotY = 0,
      bottomOffset = 0,
      heldScale = 0.62,
      heldOffset = [0, 0, 0],
      ghostSize = [0.22, 0.16, 0.22],
      useLabel = null,
      onConsume = null,
      onInspect = null,
      onMoved = null
    } = config;

    const initialPos = pos
      ? { x: pos.x, y: pos.y, z: pos.z }
      : { x: mesh.position.x, y: mesh.position.y, z: mesh.position.z };

    const item = {
      id,
      name,
      icon,
      category,
      mesh,
      defaultRoom: room,
      defaultPos: { ...initialPos },
      defaultRotY: rotY,
      currentRoom: room,
      inHotbar: false,
      consumed: false,
      bottomOffset,
      heldScale,
      heldOffset,
      ghostSize,
      useLabel,
      onConsume,
      onInspect,
      onMoved
    };

    this.tagMeshInteractId(mesh, id);
    this.items.set(id, item);
    return item;
  }

  unregisterItem(id) {
    const item = this.items.get(id);
    if (!item) return;

    const slotIdx = this.slots.indexOf(id);
    if (slotIdx >= 0) {
      this.slots[slotIdx] = null;
      if (this.activeSlot === slotIdx) this.activeSlot = -1;
    }

    this.detachMeshFromAllRooms(item.mesh);
    if (item.mesh.parent === this.handAnchor) {
      this.handAnchor.remove(item.mesh);
    }
    this.items.delete(id);
    this.syncHandVisual();
    this.renderHotbar();
    this.saveState();
  }

  tagMeshInteractId(mesh, id) {
    mesh.userData.interactId = id;
    mesh.userData.portable = true;
    mesh.traverse((child) => {
      if (child.isMesh) {
        child.userData.interactId = id;
        child.userData.portable = true;
      }
    });
  }

  isPortable(id) {
    const item = this.items.get(id);
    return Boolean(item && !item.inHotbar && !item.consumed);
  }

  getItem(id) {
    return this.items.get(id) || null;
  }

  getHeldItem() {
    if (this.activeSlot < 0 || this.activeSlot >= MAX_SLOTS) return null;
    const id = this.slots[this.activeSlot];
    return id ? this.items.get(id) || null : null;
  }

  detachMeshFromAllRooms(mesh) {
    if (mesh.parent) mesh.parent.remove(mesh);
    for (const roomName of ['bedroom', 'living-kitchen']) {
      const container = this.getRoomContainer(roomName);
      if (!container) continue;
      const arr = container.interactables;
      const toRemove = new Set([mesh]);
      mesh.traverse((c) => toRemove.add(c));
      for (let i = arr.length - 1; i >= 0; i--) {
        if (toRemove.has(arr[i])) arr.splice(i, 1);
      }
    }
  }

  attachMeshToRoom(item, roomName, pos, rotY) {
    const container = this.getRoomContainer(roomName);
    if (!container) return;

    this.detachMeshFromAllRooms(item.mesh);
    if (item.mesh.parent === this.handAnchor) {
      this.handAnchor.remove(item.mesh);
    }

    item.mesh.visible = true;
    item.mesh.scale.setScalar(1);
    item.mesh.position.set(pos.x, pos.y, pos.z);
    item.mesh.rotation.set(0, rotY, 0);
    this.tagMeshInteractId(item.mesh, item.id);

    container.group.add(item.mesh);
    container.interactables.push(item.mesh);
    item.currentRoom = roomName;
    item.inHotbar = false;
    item.consumed = false;
    item.onMoved?.(item);
  }

  pickupItem(id) {
    const item = this.items.get(id);
    if (!item || item.inHotbar || item.consumed) return false;

    const freeIdx = this.slots.indexOf(null);
    if (freeIdx === -1) {
      this.audio?.playError();
      this.onToast?.('🎒 Hotbar cheia (5/5)! Coloque ou consuma um item primeiro.');
      return false;
    }

    this.detachMeshFromAllRooms(item.mesh);
    item.inHotbar = true;
    item.currentRoom = null;
    item.mesh.visible = false;

    this.slots[freeIdx] = id;
    this.activeSlot = freeIdx;
    this.placeRotationY = item.defaultRotY || 0;

    this.audio?.playPickup();
    this.syncHandVisual();
    this.renderHotbar();
    this.controls?.updateRaycast();
    this.onSceneChanged?.();
    this.saveState();
    this.onToast?.(`✋ Você pegou: ${item.icon} ${item.name}`);
    return true;
  }

  selectSlot(idx) {
    if (idx < 0 || idx >= MAX_SLOTS || !this.slots[idx]) {
      this.activeSlot = -1;
    } else if (this.activeSlot === idx) {
      // Tocar novamente no slot ativo guarda a mão sem perder o item
      this.activeSlot = -1;
    } else {
      this.activeSlot = idx;
      const item = this.getHeldItem();
      if (item) this.placeRotationY = item.defaultRotY || 0;
    }
    this.ghostRaycastAccum = 1; // força raycast imediato ao sacar item
    this.syncHandVisual();
    this.renderHotbar();
    this.saveState();
  }

  syncHandVisual() {
    // Remove qualquer mesh anterior da mão
    while (this.handAnchor.children.length > 0) {
      const child = this.handAnchor.children[0];
      child.visible = false;
      this.handAnchor.remove(child);
    }

    const held = this.getHeldItem();
    if (!held) {
      this.ghostGroup.visible = false;
      this.validPlacement = null;
      this.dom.heldBar?.classList.add('hidden');
      return;
    }

    held.mesh.visible = true;
    held.mesh.scale.setScalar(held.heldScale);
    held.mesh.position.set(held.heldOffset[0], held.heldOffset[1], held.heldOffset[2]);
    held.mesh.rotation.set(0.08, 0.42, 0);
    this.handAnchor.add(held.mesh);

    // Atualiza tamanho da caixa guia fantasma
    const [gx, gy, gz] = held.ghostSize || [0.22, 0.16, 0.22];
    this.ghostBox.scale.set(gx / 0.22, gy / 0.16, gz / 0.22);
    this.ghostBox.position.y = gy / 2 + 0.006;

    if (this.dom.heldName) {
      this.dom.heldName.textContent = `${held.icon} ${held.name}`;
    }
    if (this.dom.btnUse) {
      const label = held.useLabel
        || (held.category === 'food' ? '🍴 Comer' : null)
        || (held.category === 'sheet' ? '📄 Ler' : null);
      if (label) {
        this.dom.btnUse.textContent = label;
        this.dom.btnUse.classList.remove('hidden');
      } else {
        this.dom.btnUse.classList.add('hidden');
      }
    }
    this.dom.heldBar?.classList.remove('hidden');
  }

  placeHeldItem() {
    const held = this.getHeldItem();
    if (!held) return false;
    if (!this.validPlacement) {
      this.audio?.playError();
      this.onToast?.('Mire em uma superfície plana (mesa, bancada, prateleira ou chão) para colocar.');
      return false;
    }

    const { point, room } = this.validPlacement;
    const placePos = {
      x: point.x,
      y: point.y + (held.bottomOffset || 0),
      z: point.z
    };

    // Evita sobrepor exatamente dentro de outro item portátil já apoiado na mesma superfície
    for (const other of this.items.values()) {
      if (other.id === held.id || other.inHotbar || other.consumed || other.currentRoom !== room) continue;
      const dx = placePos.x - other.mesh.position.x;
      const dz = placePos.z - other.mesh.position.z;
      const dy = Math.abs(placePos.y - other.mesh.position.y);
      if (Math.hypot(dx, dz) < 0.11 && dy < 0.12) {
        const toCamX = this.camera.position.x - placePos.x;
        const toCamZ = this.camera.position.z - placePos.z;
        const dist = Math.hypot(toCamX, toCamZ) || 1;
        placePos.x += (toCamX / dist) * 0.14;
        placePos.z += (toCamZ / dist) * 0.14;
        break;
      }
    }

    this.slots[this.activeSlot] = null;
    this.activeSlot = -1;
    this.attachMeshToRoom(held, room, placePos, this.placeRotationY);

    this.audio?.playPlace();
    this.syncHandVisual();
    this.renderHotbar();
    this.controls?.updateRaycast();
    this.onSceneChanged?.();
    this.saveState();
    this.onToast?.(`⬇ ${held.icon} ${held.name} posicionado!`);
    return true;
  }

  useHeldItem() {
    const held = this.getHeldItem();
    if (!held) return false;

    if (held.category === 'food') {
      return this.consumeItem(held.id);
    }
    if (held.onInspect) {
      held.onInspect(held);
      return true;
    }
    if (held.onConsume) {
      held.onConsume(held);
      return true;
    }
    return false;
  }

  consumeItem(id) {
    const item = this.items.get(id);
    if (!item || item.consumed) return false;

    const slotIdx = this.slots.indexOf(id);
    if (slotIdx >= 0) {
      this.slots[slotIdx] = null;
      if (this.activeSlot === slotIdx) this.activeSlot = -1;
    }

    this.detachMeshFromAllRooms(item.mesh);
    if (item.mesh.parent === this.handAnchor) {
      this.handAnchor.remove(item.mesh);
    }
    item.mesh.visible = false;
    item.inHotbar = false;
    item.currentRoom = null;
    item.consumed = true;

    this.audio?.playEatCrunch();
    this.controls?.triggerSipAnimation();
    this.syncHandVisual();
    this.renderHotbar();
    this.controls?.updateRaycast();
    this.onSceneChanged?.();
    this.saveState();

    if (item.onConsume) {
      item.onConsume(item);
    } else {
      this.onToast?.(`${item.icon} Delícia! Você aproveitou ${item.name}. Durma na cama para reabastecer a geladeira.`);
    }
    return true;
  }

  restockConsumedFoods() {
    let count = 0;
    for (const item of this.items.values()) {
      if (item.category !== 'food') continue;
      if (item.consumed) {
        this.attachMeshToRoom(item, item.defaultRoom, item.defaultPos, item.defaultRotY);
        count += 1;
      }
    }
    if (count > 0) {
      this.saveState();
      this.controls?.updateRaycast();
      this.onSceneChanged?.();
    }
    return count;
  }

  resetAllPositions() {
    this.slots.fill(null);
    this.activeSlot = -1;
    this.syncHandVisual();

    for (const item of this.items.values()) {
      this.attachMeshToRoom(item, item.defaultRoom, item.defaultPos, item.defaultRotY);
    }

    this.renderHotbar();
    this.controls?.updateRaycast();
    this.onSceneChanged?.();
    this.saveState();
    this.onToast?.('↺ Todos os objetos e alimentos voltaram para os lugares originais!');
  }

  /* ========================================================================
     ATUALIZAÇÃO POR FRAME: PRÉVIA FANTASMA DE POSICIONAMENTO (THROTTLED 15Hz)
     ======================================================================== */
  update(dt, isRoomActive = true) {
    const held = this.getHeldItem();
    if (!held || !isRoomActive) {
      this.ghostGroup.visible = false;
      this.validPlacement = null;
      return;
    }

    // Leve balanço aconchegante na mão + rotação suave do fantasma
    this.handAnchor.position.y = -0.25 + Math.sin(performance.now() * 0.003) * 0.006;
    if (this.ghostGroup.visible) {
      this.ghostGroup.rotation.y = this.placeRotationY;
    }

    this.ghostRaycastAccum += dt;
    if (this.ghostRaycastAccum < 0.065) return;
    this.ghostRaycastAccum = 0;

    const roomName = this.getActiveRoom();
    const container = this.getRoomContainer(roomName);
    const surfaces = container?.placeSurfaces || [];

    this.raycaster.setFromCamera(this.centerNdc, this.camera);
    const hits = this.raycaster.intersectObjects(surfaces, true);

    let chosen = null;
    for (const hit of hits) {
      if (!hit.object.visible) continue;
      // Verifica se algum ancestral está oculto (ex.: prateleira fechada)
      let hidden = false;
      let cur = hit.object;
      while (cur) {
        if (!cur.visible) {
          hidden = true;
          break;
        }
        cur = cur.parent;
      }
      if (hidden) continue;

      if (hit.face) {
        this.normalMatrix.getNormalMatrix(hit.object.matrixWorld);
        this.tmpNormal.copy(hit.face.normal).applyMatrix3(this.normalMatrix).normalize();
        if (this.tmpNormal.y < 0.65) continue;
      }
      chosen = hit;
      break;
    }

    if (chosen) {
      this.validPlacement = { point: chosen.point.clone(), room: roomName };
      this.ghostGroup.visible = true;
      this.ghostGroup.position.copy(chosen.point);
      this.ghostGroup.rotation.y = this.placeRotationY;
      if (this.dom.btnPlace) this.dom.btnPlace.disabled = false;
    } else {
      this.validPlacement = null;
      this.ghostGroup.visible = false;
      if (this.dom.btnPlace) this.dom.btnPlace.disabled = true;
    }
  }

  renderHotbar() {
    const el = this.dom.hotbar;
    if (!el) return;
    el.innerHTML = '';

    for (let i = 0; i < MAX_SLOTS; i++) {
      const id = this.slots[i];
      const item = id ? this.items.get(id) : null;
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = `hotbar-slot ${i === this.activeSlot ? 'active' : ''} ${item ? 'filled' : ''}`;
      btn.setAttribute('data-slot', String(i));
      btn.title = item ? `${item.name} (toque para segurar/guardar)` : `Slot ${i + 1} vazio`;

      if (item) {
        btn.innerHTML = `
          <span class="hotbar-icon">${item.icon}</span>
          <span class="hotbar-label">${item.name.split(' ')[0]}</span>
        `;
      } else {
        btn.innerHTML = `<span class="hotbar-num">${i + 1}</span>`;
      }

      btn.addEventListener('click', (e) => {
        e.stopPropagation();
        this.audio?.playClick();
        this.selectSlot(i);
      });
      el.appendChild(btn);
    }
  }

  /* ========================================================================
     PERSISTÊNCIA NO LOCALSTORAGE
     ======================================================================== */
  saveState() {
    try {
      const itemsObj = {};
      for (const [id, item] of this.items.entries()) {
        itemsObj[id] = {
          room: item.currentRoom,
          pos: {
            x: Number(item.mesh.position.x.toFixed(3)),
            y: Number(item.mesh.position.y.toFixed(3)),
            z: Number(item.mesh.position.z.toFixed(3))
          },
          rotY: Number(item.mesh.rotation.y.toFixed(3)),
          inHotbar: item.inHotbar,
          consumed: item.consumed
        };
      }
      localStorage.setItem(
        INVENTORY_STORAGE_KEY,
        JSON.stringify({
          slots: this.slots,
          activeSlot: this.activeSlot,
          items: itemsObj
        })
      );
    } catch {
      // ignora
    }
  }

  restoreState() {
    try {
      const raw = localStorage.getItem(INVENTORY_STORAGE_KEY);
      if (!raw) return;
      const saved = JSON.parse(raw);
      if (!saved || typeof saved !== 'object') return;

      const itemsMap = saved.items || {};
      for (const [id, st] of Object.entries(itemsMap)) {
        const item = this.items.get(id);
        if (!item || !st) continue;
        if (st.consumed) {
          this.detachMeshFromAllRooms(item.mesh);
          item.mesh.visible = false;
          item.consumed = true;
          item.inHotbar = false;
          item.currentRoom = null;
        } else if (st.inHotbar) {
          this.detachMeshFromAllRooms(item.mesh);
          item.mesh.visible = false;
          item.inHotbar = true;
          item.currentRoom = null;
        } else if (st.room && st.pos) {
          this.attachMeshToRoom(item, st.room, st.pos, st.rotY || 0);
        }
      }

      if (Array.isArray(saved.slots)) {
        this.slots = new Array(MAX_SLOTS).fill(null).map((_, i) => {
          const id = saved.slots[i];
          return id && this.items.has(id) && this.items.get(id).inHotbar ? id : null;
        });
      }
      this.activeSlot =
        typeof saved.activeSlot === 'number' && this.slots[saved.activeSlot]
          ? saved.activeSlot
          : -1;

      this.syncHandVisual();
      this.renderHotbar();
    } catch {
      // ignora estado corrompido
    }
  }
}
