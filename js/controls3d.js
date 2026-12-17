/**
 * controls3d.js (V6) — Movimentação 1ª Pessoa Mobile + Multi-Cômodo + Transição Sentar/Levantar
 * Suporte a multi-touch (joystick + câmera simultâneos), colisão AABB isolada por cômodo,
 * raycast dinâmico (Quarto + Estante de Troféus + Caixa de Som + Porta + Sala/Cozinha) e gole de café.
 */

import * as THREE from 'three';

const INTERACT_LABELS = {
  pc: 'Computador · Abrir DeskOS',
  coffee: 'Xícara de Café · Tomar gole',
  notebook: 'Caderno de Atalhos',
  challenges: 'Bloquinho de Desafios',
  lamp: 'Abajur de Mesa · Ligar/Desligar',
  window: 'Janela · Alternar Dia/Noite',
  pomodoro: 'Timer Pomodoro · Abrir',
  trophies: 'Estante de Troféus · Galeria & Certificado',
  speaker: 'Caixa de Som · Ligar/Pausar Música',
  headphones: 'Fone de Ouvido',
  desk_books: 'Livros de Estudo',
  bed: 'Cama · Dormir / Descansar',
  printer: 'Impressora 3D · Ver Impressão',
  door_to_living: 'Porta · Ir para Sala e Cozinha',
  door_to_bedroom: 'Porta · Voltar para o Quarto',
  coffee_maker: 'Cafeteira · Passar Café Fresquinho',
  living_tv: 'TV da Sala · Mudar Canal',
  fridge_door: 'Geladeira · Abrir Porta',
  fridge_restock: 'Geladeira · Reabastecer Alimentos',
  food_sandwich: 'Sanduíche Natural · Comer',
  food_apple: 'Maçã Vermelha · Comer',
  food_juice: 'Suco de Laranja · Beber',
  food_cake: 'Fatia de Bolo · Comer',
  food_water: 'Água Gelada · Beber',
  living_window: 'Janela · Alternar Dia/Noite',
  switch_bedroom: 'Interruptor do Quarto · Ligar/Desligar Luz',
  switch_living: 'Interruptor da Sala · Ligar/Desligar Luz',
  switch_kitchen: 'Interruptor da Cozinha · Ligar/Desligar Luz'
};

export class FirstPersonControls3D {
  constructor({
    camera,
    interactables,
    colliders,
    bounds = null,
    onInteract,
    onPickup = null,
    canPickup = null,
    getLabel = null
  }) {
    this.camera = camera;
    this.interactables = interactables;
    this.colliders = colliders;
    this.bounds = bounds || { minX: -3.1, maxX: 3.1, minZ: -2.65, maxZ: 2.65 };
    this.onInteract = onInteract;
    this.onPickup = onPickup;
    this.canPickup = canPickup;
    this.getLabel = getLabel;

    this.enabled = true;
    this.yaw = 0;
    this.pitch = -0.15;
    this.eyeHeight = 1.54;
    this.moveSpeed = 2.35;

    // Estado joystick
    this.joyPointerId = null;
    this.joyVec = { x: 0, y: 0 };

    // Estado arrastar câmera
    this.lookPointerId = null;
    this.lastLook = { x: 0, y: 0 };

    // Teclas opcionais desktop
    this.keys = new Set();

    // Raycast central (com throttle ~12Hz no loop contínuo para aliviar CPU mobile)
    this.raycaster = new THREE.Raycaster();
    this.raycaster.far = 4.6;
    this.centerNdc = new THREE.Vector2(0, 0);
    this.currentTargetId = null;
    this.raycastAccum = 0;

    // Animação aconchegante de beber café / comer
    this.sipTimer = 0;
    this.sipDuration = 0.9;

    // Transição suave de câmera (sentar / levantar do PC)
    this.cameraTween = null;

    this.dom = {
      joyZone: document.getElementById('joystick-zone'),
      joyBase: document.getElementById('joystick-base'),
      joyKnob: document.getElementById('joystick-knob'),
      lookZone: document.getElementById('look-zone'),
      crosshair: document.getElementById('crosshair'),
      interactPrompt: document.getElementById('interact-prompt'),
      interactLabel: document.getElementById('interact-label'),
      btnInteract: document.getElementById('btn-interact'),
      btnPickup: document.getElementById('btn-pickup')
    };

    this.camera.rotation.order = 'YXZ';
    this.applyCameraRotation();
    this.bindEvents();
  }

  setEnabled(flag) {
    this.enabled = Boolean(flag);
    if (!this.enabled) {
      this.joyPointerId = null;
      this.lookPointerId = null;
      this.joyVec = { x: 0, y: 0 };
      this.keys.clear();
      this.resetJoystickVisual();
    }
  }

  triggerSipAnimation() {
    this.sipTimer = this.sipDuration;
  }

  /** Inicia uma transição suave de câmera (ease-out cúbico) */
  startCameraTween({ toPos, toYaw, toPitch, duration = 0.38, onComplete = null }) {
    this.setEnabled(false);
    this.cameraTween = {
      fromPos: this.camera.position.clone(),
      toPos: new THREE.Vector3(toPos.x, toPos.y, toPos.z),
      fromYaw: this.yaw,
      toYaw,
      fromPitch: this.pitch,
      toPitch,
      elapsed: 0,
      duration,
      onComplete
    };
  }

  /** Direciona suavemente a mira para um ponto no mundo */
  lookAtWorldPoint(x, y, z) {
    const dx = x - this.camera.position.x;
    const dy = y - this.camera.position.y;
    const dz = z - this.camera.position.z;
    const horiz = Math.hypot(dx, dz) || 0.0001;
    this.yaw = Math.atan2(-dx, -dz);
    this.pitch = Math.max(-0.9, Math.min(0.85, Math.atan2(dy, horiz)));
    this.applyCameraRotation();
    this.updateRaycast();
  }

  bindEvents() {
    const { joyZone, joyBase, lookZone, btnInteract } = this.dom;

    // 1) Joystick Virtual (multi-touch via pointerId)
    joyZone?.addEventListener('pointerdown', (e) => {
      if (!this.enabled || this.joyPointerId !== null) return;
      this.joyPointerId = e.pointerId;
      joyZone.setPointerCapture?.(e.pointerId);
      this.updateJoystickFromEvent(e, joyBase);
    });

    joyZone?.addEventListener('pointermove', (e) => {
      if (!this.enabled || e.pointerId !== this.joyPointerId) return;
      this.updateJoystickFromEvent(e, joyBase);
    });

    const endJoy = (e) => {
      if (e.pointerId !== this.joyPointerId) return;
      this.joyPointerId = null;
      this.joyVec = { x: 0, y: 0 };
      this.resetJoystickVisual();
    };
    joyZone?.addEventListener('pointerup', endJoy);
    joyZone?.addEventListener('pointercancel', endJoy);

    // 2) Arrastar Câmera (metade direita)
    lookZone?.addEventListener('pointerdown', (e) => {
      if (!this.enabled || this.lookPointerId !== null) return;
      this.lookPointerId = e.pointerId;
      this.lastLook = { x: e.clientX, y: e.clientY };
      lookZone.setPointerCapture?.(e.pointerId);
    });

    lookZone?.addEventListener('pointermove', (e) => {
      if (!this.enabled || e.pointerId !== this.lookPointerId) return;
      const dx = e.clientX - this.lastLook.x;
      const dy = e.clientY - this.lastLook.y;
      this.lastLook = { x: e.clientX, y: e.clientY };

      const sensitivity = 0.0052;
      this.yaw -= dx * sensitivity;
      this.pitch = Math.max(-0.88, Math.min(0.82, this.pitch - dy * sensitivity));
      this.applyCameraRotation();
    });

    const endLook = (e) => {
      if (e.pointerId !== this.lookPointerId) return;
      this.lookPointerId = null;
    };
    lookZone?.addEventListener('pointerup', endLook);
    lookZone?.addEventListener('pointercancel', endLook);

    // 3) Botão Interagir & Botão Pegar
    const { btnPickup } = this.dom;
    btnInteract?.addEventListener('click', () => {
      if (!this.enabled || !this.currentTargetId) return;
      this.onInteract?.(this.currentTargetId);
    });
    btnPickup?.addEventListener('click', () => {
      if (!this.enabled || !this.currentTargetId) return;
      this.onPickup?.(this.currentTargetId);
    });

    // 4) Fallback Desktop (WASD + E + F)
    window.addEventListener('keydown', (e) => {
      if (!this.enabled) return;
      const k = e.key.toLowerCase();
      if (['w', 'a', 's', 'd', 'arrowup', 'arrowdown', 'arrowleft', 'arrowright'].includes(k)) {
        this.keys.add(k);
      } else if (k === 'e' && this.currentTargetId) {
        this.onInteract?.(this.currentTargetId);
      } else if (k === 'f' && this.currentTargetId && this.canPickup?.(this.currentTargetId)) {
        this.onPickup?.(this.currentTargetId);
      }
    });

    window.addEventListener('keyup', (e) => {
      this.keys.delete(e.key.toLowerCase());
    });
  }

  updateJoystickFromEvent(e, baseEl) {
    if (!baseEl) return;
    const rect = baseEl.getBoundingClientRect();
    const cx = rect.left + rect.width / 2;
    const cy = rect.top + rect.height / 2;
    const maxR = rect.width * 0.36;

    let dx = e.clientX - cx;
    let dy = e.clientY - cy;
    const dist = Math.hypot(dx, dy);
    if (dist > maxR) {
      dx = (dx / dist) * maxR;
      dy = (dy / dist) * maxR;
    }

    this.joyVec = { x: dx / maxR, y: dy / maxR };
    if (this.dom.joyKnob) {
      this.dom.joyKnob.style.transform = `translate(${dx.toFixed(1)}px, ${dy.toFixed(1)}px)`;
    }
  }

  resetJoystickVisual() {
    if (this.dom.joyKnob) {
      this.dom.joyKnob.style.transform = 'translate(0px, 0px)';
    }
  }

  applyCameraRotation(extraPitch = 0, extraRoll = 0) {
    this.camera.rotation.y = this.yaw;
    this.camera.rotation.x = this.pitch + extraPitch;
    this.camera.rotation.z = extraRoll;
  }

  update(dt) {
    // 1) Atualiza transição cinematográfica de sentar/levantar se ativa
    if (this.cameraTween) {
      const tw = this.cameraTween;
      tw.elapsed = Math.min(tw.duration, tw.elapsed + dt);
      const rawT = tw.elapsed / tw.duration;
      const ease = 1 - Math.pow(1 - rawT, 3);

      this.camera.position.lerpVectors(tw.fromPos, tw.toPos, ease);
      this.yaw = tw.fromYaw + (tw.toYaw - tw.fromYaw) * ease;
      this.pitch = tw.fromPitch + (tw.toPitch - tw.fromPitch) * ease;
      this.applyCameraRotation();

      if (tw.elapsed >= tw.duration) {
        const done = tw.onComplete;
        this.cameraTween = null;
        done?.();
      }
      return;
    }

    if (!this.enabled) return;

    // 2) Movimento combinado (joystick + WASD)
    let moveX = this.joyVec.x;
    let moveZ = this.joyVec.y;
    if (this.keys.has('w') || this.keys.has('arrowup')) moveZ -= 1;
    if (this.keys.has('s') || this.keys.has('arrowdown')) moveZ += 1;
    if (this.keys.has('a') || this.keys.has('arrowleft')) moveX -= 1;
    if (this.keys.has('d') || this.keys.has('arrowright')) moveX += 1;

    const len = Math.hypot(moveX, moveZ);
    if (len > 0.08) {
      const norm = Math.min(1, len);
      const nx = (moveX / len) * norm;
      const nz = (moveZ / len) * norm;

      const sinY = Math.sin(this.yaw);
      const cosY = Math.cos(this.yaw);

      const worldDx = (nx * cosY + nz * sinY) * this.moveSpeed * dt;
      const worldDz = (-nx * sinY + nz * cosY) * this.moveSpeed * dt;

      const nextX = this.camera.position.x + worldDx;
      const nextZ = this.camera.position.z + worldDz;

      if (!this.collides(nextX, this.camera.position.z)) {
        this.camera.position.x = nextX;
      }
      if (!this.collides(this.camera.position.x, nextZ)) {
        this.camera.position.z = nextZ;
      }
    }

    // 3) Animação suave de tomar café
    if (this.sipTimer > 0) {
      this.sipTimer = Math.max(0, this.sipTimer - dt);
      const t = 1 - this.sipTimer / this.sipDuration;
      const wave = Math.sin(t * Math.PI);
      this.camera.position.y = this.eyeHeight - wave * 0.08;
      this.applyCameraRotation(-wave * 0.14, wave * 0.05);
    } else {
      this.camera.position.y = this.eyeHeight;
      this.applyCameraRotation();
    }

    this.raycastAccum += dt;
    if (this.raycastAccum >= 0.08) {
      this.raycastAccum = 0;
      this.updateRaycast();
    }
  }

  setRoomData({ interactables, colliders, bounds }) {
    if (Array.isArray(interactables)) this.interactables = interactables;
    if (Array.isArray(colliders)) this.colliders = colliders;
    if (bounds) this.bounds = bounds;
    this.currentTargetId = null;
    this.syncInteractUi();
    this.updateRaycast();
  }

  setPose({ pos, yaw = 0, pitch = -0.1 }) {
    if (pos) {
      this.camera.position.set(pos.x, pos.y ?? this.eyeHeight, pos.z);
    }
    this.yaw = yaw;
    this.pitch = pitch;
    this.applyCameraRotation();
    this.updateRaycast();
  }

  collides(x, z) {
    const b = this.bounds || { minX: -3.1, maxX: 3.1, minZ: -2.65, maxZ: 2.65 };
    if (x < b.minX || x > b.maxX || z < b.minZ || z > b.maxZ) return true;
    const r = 0.34;
    for (const box of this.colliders) {
      if (x + r > box.minX && x - r < box.maxX && z + r > box.minZ && z - r < box.maxZ) {
        return true;
      }
    }
    return false;
  }

  updateRaycast() {
    this.raycaster.setFromCamera(this.centerNdc, this.camera);
    const hits = this.raycaster.intersectObjects(this.interactables, true);

    let foundId = null;
    for (const hit of hits) {
      // Ignora objetos realmente ocultos (ex.: itens já pegos ou consumidos)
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

      let obj = hit.object;
      while (obj) {
        if (obj.userData?.interactId) {
          foundId = obj.userData.interactId;
          break;
        }
        obj = obj.parent;
      }
      if (foundId) break;
    }

    if (foundId !== this.currentTargetId) {
      this.currentTargetId = foundId;
      this.syncInteractUi();
    }
  }

  refreshInteractUi() {
    this.syncInteractUi();
  }

  syncInteractUi() {
    const { crosshair, interactPrompt, interactLabel, btnPickup } = this.dom;
    if (this.currentTargetId) {
      crosshair?.classList.add('targeting');
      if (interactLabel) {
        const custom = this.getLabel?.(this.currentTargetId);
        interactLabel.textContent = custom || INTERACT_LABELS[this.currentTargetId] || 'Objeto';
      }
      if (btnPickup) {
        const portable = Boolean(this.canPickup?.(this.currentTargetId));
        btnPickup.classList.toggle('hidden', !portable);
      }
      interactPrompt?.classList.remove('hidden');
    } else {
      crosshair?.classList.remove('targeting');
      interactPrompt?.classList.add('hidden');
      btnPickup?.classList.add('hidden');
    }
  }
}
