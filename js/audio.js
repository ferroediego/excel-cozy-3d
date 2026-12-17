/**
 * audio.js (V7) — Música ambiente em loop + Playlist MP3 persistente em IndexedDB,
 * chuva suave sintetizada via Web Audio API, efeitos sonoros V7 (pegar/colocar/comer/
 * geladeira/impressora/dormir) e feedback tátil seguro (navigator.vibrate).
 */

const AUDIO_STORAGE_KEY = 'excelCozy3d_audio_v2';
const AUDIO_DB_NAME = 'ExcelCozyAudioDB';
const AUDIO_STORE_NAME = 'custom_tracks';
const DEFAULT_TRACK = {
  id: 'default',
  name: 'desk_by_the_window.mp3',
  url: 'assets/audio/bgm.mp3',
  builtin: true
};

function openAudioDB() {
  return new Promise((resolve, reject) => {
    if (typeof indexedDB === 'undefined') {
      resolve(null);
      return;
    }
    try {
      const req = indexedDB.open(AUDIO_DB_NAME, 1);
      req.onupgradeneeded = () => {
        const db = req.result;
        if (!db.objectStoreNames.contains(AUDIO_STORE_NAME)) {
          db.createObjectStore(AUDIO_STORE_NAME, { keyPath: 'id' });
        }
      };
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error);
    } catch (err) {
      reject(err);
    }
  });
}

export class CozyAudioManager {
  constructor() {
    this.prefs = this.loadPrefs();
    this.bgm = null;
    this.bgmPlaying = false;
    this.bgmUserPaused = this.prefs.bgmMuted;
    this.sfxMuted = this.prefs.sfxMuted;
    this.volume = this.prefs.volume;
    this.rainEnabled = this.prefs.rainEnabled;
    this.rainVolume = this.prefs.rainVolume;

    this.playlist = [{ ...DEFAULT_TRACK }];
    this.currentTrackIndex = 0;
    this.onTrackChanged = null;

    this.ctx = null;
    this.rainNodes = null;
    this.firstGestureBound = false;

    this.initBgmElement();
    this.bindUi();
    this.bindFirstGestureAutoplay();
    this.loadSavedCustomTracks();
  }

  loadPrefs() {
    const defaults = {
      volume: 0.35,
      bgmMuted: false,
      sfxMuted: false,
      rainEnabled: false,
      rainVolume: 0.35,
      currentTrackId: 'default'
    };
    try {
      const raw = localStorage.getItem(AUDIO_STORAGE_KEY);
      if (!raw) return defaults;
      const p = JSON.parse(raw);
      return {
        volume: typeof p.volume === 'number' ? Math.max(0, Math.min(1, p.volume)) : 0.35,
        bgmMuted: Boolean(p.bgmMuted),
        sfxMuted: Boolean(p.sfxMuted),
        rainEnabled: Boolean(p.rainEnabled),
        rainVolume: typeof p.rainVolume === 'number' ? Math.max(0, Math.min(1, p.rainVolume)) : 0.35,
        currentTrackId: typeof p.currentTrackId === 'string' ? p.currentTrackId : 'default'
      };
    } catch {
      return defaults;
    }
  }

  savePrefs() {
    try {
      const cur = this.getCurrentTrack();
      localStorage.setItem(
        AUDIO_STORAGE_KEY,
        JSON.stringify({
          volume: this.volume,
          bgmMuted: this.bgmUserPaused,
          sfxMuted: this.sfxMuted,
          rainEnabled: this.rainEnabled,
          rainVolume: this.rainVolume,
          currentTrackId: cur?.id || 'default'
        })
      );
    } catch {
      // ignora
    }
  }

  getCurrentTrack() {
    return this.playlist[this.currentTrackIndex] || this.playlist[0];
  }

  initBgmElement() {
    if (typeof Audio === 'undefined') return;
    this.bgm = new Audio(DEFAULT_TRACK.url);
    this.bgm.loop = true;
    this.bgm.preload = 'metadata';
    this.bgm.volume = this.volume;

    this.bgm.addEventListener('error', () => {
      this.bgmPlaying = false;
      this.syncUi();
    });
    this.bgm.addEventListener('play', () => {
      this.bgmPlaying = true;
      this.syncUi();
      this.onTrackChanged?.(this.getCurrentTrack(), true);
    });
    this.bgm.addEventListener('pause', () => {
      this.bgmPlaying = false;
      this.syncUi();
      this.onTrackChanged?.(this.getCurrentTrack(), false);
    });
    this.bgm.addEventListener('ended', () => {
      if (this.playlist.length > 1) {
        this.nextTrack(true);
      }
    });
  }

  /* ========================================================================
     PLAYLIST MP3 PERSISTENTE EM INDEXEDDB (SOBREVIVE AO RELOAD & APK)
     ======================================================================== */
  async loadSavedCustomTracks() {
    try {
      const db = await openAudioDB();
      if (!db) return;
      const tracks = await new Promise((resolve, reject) => {
        const tx = db.transaction(AUDIO_STORE_NAME, 'readonly');
        const req = tx.objectStore(AUDIO_STORE_NAME).getAll();
        req.onsuccess = () => resolve(req.result || []);
        req.onerror = () => reject(req.error);
      });
      tracks.sort((a, b) => (a.addedAt || 0) - (b.addedAt || 0));

      for (const rec of tracks) {
        if (!rec?.blob) continue;
        const url = URL.createObjectURL(rec.blob);
        this.playlist.push({
          id: rec.id,
          name: rec.name || 'Música Importada.mp3',
          url,
          builtin: false
        });
      }

      this.updateBgmLoopMode();
      const savedIdx = this.playlist.findIndex((t) => t.id === this.prefs.currentTrackId);
      if (savedIdx > 0) {
        this.selectTrack(savedIdx, false);
      } else {
        this.syncUi();
      }
    } catch {
      // fallback silencioso caso IndexedDB esteja indisponível
    }
  }

  async importAudioFiles(fileList) {
    const files = Array.from(fileList || []).filter((f) => f && f.size > 0);
    if (!files.length) return 0;

    let db = null;
    try {
      db = await openAudioDB();
    } catch {
      db = null;
    }

    let firstAddedIdx = -1;
    let addedCount = 0;

    for (const file of files) {
      const id = `track_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`;
      const cleanName = file.name || `Faixa_${this.playlist.length}.mp3`;
      const url = URL.createObjectURL(file);

      if (db) {
        try {
          await new Promise((resolve, reject) => {
            const tx = db.transaction(AUDIO_STORE_NAME, 'readwrite');
            tx.objectStore(AUDIO_STORE_NAME).put({
              id,
              name: cleanName,
              blob: file,
              addedAt: Date.now()
            });
            tx.oncomplete = () => resolve();
            tx.onerror = () => reject(tx.error);
          });
        } catch {
          // ainda funciona na sessão atual mesmo se quota de IndexedDB falhar
        }
      }

      const idx = this.playlist.length;
      this.playlist.push({ id, name: cleanName, url, builtin: false });
      if (firstAddedIdx < 0) firstAddedIdx = idx;
      addedCount += 1;
    }

    this.updateBgmLoopMode();
    if (firstAddedIdx >= 0) {
      this.selectTrack(firstAddedIdx, true);
    } else {
      this.syncUi();
    }
    return addedCount;
  }

  async removeCustomTrack(trackId) {
    const idx = this.playlist.findIndex((t) => t.id === trackId && !t.builtin);
    if (idx < 0) return false;

    const removed = this.playlist[idx];
    if (removed.url && removed.url.startsWith('blob:')) {
      try {
        URL.revokeObjectURL(removed.url);
      } catch {
        // ignora
      }
    }
    this.playlist.splice(idx, 1);

    try {
      const db = await openAudioDB();
      if (db) {
        await new Promise((resolve) => {
          const tx = db.transaction(AUDIO_STORE_NAME, 'readwrite');
          tx.objectStore(AUDIO_STORE_NAME).delete(trackId);
          tx.oncomplete = () => resolve();
          tx.onerror = () => resolve();
        });
      }
    } catch {
      // ignora
    }

    this.updateBgmLoopMode();
    if (this.currentTrackIndex === idx) {
      this.selectTrack(Math.min(idx, this.playlist.length - 1), !this.bgmUserPaused);
    } else if (this.currentTrackIndex > idx) {
      this.currentTrackIndex -= 1;
      this.savePrefs();
      this.syncUi();
    } else {
      this.syncUi();
    }
    return true;
  }

  updateBgmLoopMode() {
    if (!this.bgm) return;
    // Se houver apenas 1 faixa, faz loop infinito; com playlist (>1), avança ao fim da música
    this.bgm.loop = this.playlist.length <= 1;
  }

  selectTrack(index, autoplay = true) {
    if (!this.playlist.length) return;
    const clamped = ((index % this.playlist.length) + this.playlist.length) % this.playlist.length;
    this.currentTrackIndex = clamped;
    const track = this.playlist[clamped];

    if (this.bgm && track) {
      this.bgm.src = track.url;
      this.bgm.volume = this.volume;
      this.updateBgmLoopMode();
      if (autoplay) {
        this.bgmUserPaused = false;
        this.bgm.play().catch(() => {});
      }
    }
    this.savePrefs();
    this.syncUi();
    this.onTrackChanged?.(track, !this.bgmUserPaused);
  }

  nextTrack(autoplay = true) {
    if (this.playlist.length <= 1) return this.getCurrentTrack();
    this.selectTrack(this.currentTrackIndex + 1, autoplay);
    return this.getCurrentTrack();
  }

  prevTrack(autoplay = true) {
    if (this.playlist.length <= 1) return this.getCurrentTrack();
    this.selectTrack(this.currentTrackIndex - 1, autoplay);
    return this.getCurrentTrack();
  }

  bindFirstGestureAutoplay() {
    if (this.firstGestureBound || typeof window === 'undefined') return;
    this.firstGestureBound = true;

    const onFirstTouch = () => {
      if (!this.bgmUserPaused && this.bgm && this.bgm.paused) {
        this.bgm.play().catch(() => {});
      }
      if (this.rainEnabled) {
        this.startRainSound();
      }
      window.removeEventListener('pointerdown', onFirstTouch);
      window.removeEventListener('keydown', onFirstTouch);
    };

    window.addEventListener('pointerdown', onFirstTouch, { passive: true });
    window.addEventListener('keydown', onFirstTouch, { passive: true });
  }

  bindUi() {
    if (typeof document === 'undefined') return;

    const popover = document.getElementById('audio-popover');
    const btnRoom = document.getElementById('btn-audio-popover');
    const btnPc = document.getElementById('btn-pc-audio');
    const btnDesk = document.getElementById('btn-deskos-audio');
    const btnToggleBgm = document.getElementById('btn-bgm-toggle');
    const btnPrev = document.getElementById('btn-bgm-prev');
    const btnNext = document.getElementById('btn-bgm-next');
    const btnToggleSfx = document.getElementById('btn-sfx-toggle');
    const volSlider = document.getElementById('bgm-volume-slider');
    const btnRain = document.getElementById('btn-rain-audio');
    const rainSlider = document.getElementById('rain-volume-slider');
    const btnPick = document.getElementById('btn-pick-audio');
    const fileInput = document.getElementById('audio-file-input');

    const togglePopover = (e) => {
      e.stopPropagation();
      this.playClick();
      document.getElementById('pomodoro-popover')?.classList.add('hidden');
      popover?.classList.toggle('hidden');
      this.syncUi();
    };

    btnRoom?.addEventListener('click', togglePopover);
    btnPc?.addEventListener('click', togglePopover);

    document.addEventListener('pointerdown', (e) => {
      if (!popover || popover.classList.contains('hidden')) return;
      if (
        !popover.contains(e.target) &&
        e.target !== btnRoom &&
        e.target !== btnPc &&
        e.target !== btnDesk &&
        !btnRoom?.contains(e.target) &&
        !btnPc?.contains(e.target) &&
        !btnDesk?.contains(e.target)
      ) {
        popover.classList.add('hidden');
      }
    });

    btnToggleBgm?.addEventListener('click', () => this.toggleBgm());
    btnPrev?.addEventListener('click', () => {
      this.playClick();
      this.prevTrack(true);
    });
    btnNext?.addEventListener('click', () => {
      this.playClick();
      this.nextTrack(true);
    });

    btnToggleSfx?.addEventListener('click', () => {
      this.sfxMuted = !this.sfxMuted;
      this.savePrefs();
      this.syncUi();
      if (!this.sfxMuted) this.playClick();
    });

    volSlider?.addEventListener('input', (e) => this.setVolume(Number(e.target.value) / 100));

    btnRain?.addEventListener('click', () => {
      this.setRainEnabled(!this.rainEnabled);
      this.playClick();
    });

    rainSlider?.addEventListener('input', (e) => {
      this.setRainVolume(Number(e.target.value) / 100);
    });

    btnPick?.addEventListener('click', () => {
      this.playClick();
      fileInput?.click();
    });

    fileInput?.addEventListener('change', async (e) => {
      const files = e.target.files;
      if (!files || !files.length) return;
      const count = await this.importAudioFiles(files);
      e.target.value = '';
      if (count > 0) {
        this.playStepDone();
      }
    });

    this.syncUi();
  }

  toggleBgm() {
    if (!this.bgm) return false;
    if (this.bgm.paused) {
      this.bgmUserPaused = false;
      this.bgm.volume = this.volume;
      this.bgm.play().catch(() => {});
    } else {
      this.bgmUserPaused = true;
      this.bgm.pause();
    }
    this.savePrefs();
    this.syncUi();
    return !this.bgmUserPaused;
  }

  setVolume(val) {
    this.volume = Math.max(0, Math.min(1, val));
    if (this.bgm) this.bgm.volume = this.volume;
    this.savePrefs();
    this.syncUi();
  }

  /* ========================================================================
     SOM SUAVE DE CHUVA SINTETIZADO (WEB AUDIO API — ZERO MP3 EXTERNO)
     ======================================================================== */
  setRainEnabled(enabled) {
    this.rainEnabled = Boolean(enabled);
    if (this.rainEnabled) {
      this.startRainSound();
    } else {
      this.stopRainSound();
    }
    this.savePrefs();
    this.syncUi();
  }

  setRainVolume(val) {
    this.rainVolume = Math.max(0, Math.min(1, val));
    if (this.rainNodes?.gain && this.ctx) {
      this.rainNodes.gain.gain.setTargetAtTime(this.rainVolume * 0.22, this.ctx.currentTime, 0.08);
    }
    this.savePrefs();
    this.syncUi();
  }

  startRainSound() {
    const ctx = this._ctx(true);
    if (!ctx) return;
    if (this.rainNodes) {
      this.rainNodes.gain.gain.setTargetAtTime(this.rainVolume * 0.22, ctx.currentTime, 0.15);
      return;
    }

    try {
      const sampleRate = ctx.sampleRate;
      const length = sampleRate * 2;
      const buffer = ctx.createBuffer(1, length, sampleRate);
      const data = buffer.getChannelData(0);
      let b0 = 0;
      let b1 = 0;
      let b2 = 0;
      for (let i = 0; i < length; i++) {
        const white = Math.random() * 2 - 1;
        b0 = 0.997 * b0 + white * 0.029;
        b1 = 0.985 * b1 + white * 0.032;
        b2 = 0.950 * b2 + white * 0.048;
        data[i] = (b0 + b1 + b2 + white * 0.018) * 1.4;
      }

      const source = ctx.createBufferSource();
      source.buffer = buffer;
      source.loop = true;

      const lowpass = ctx.createBiquadFilter();
      lowpass.type = 'lowpass';
      lowpass.frequency.value = 1150;

      const highpass = ctx.createBiquadFilter();
      highpass.type = 'highpass';
      highpass.frequency.value = 240;

      const gain = ctx.createGain();
      gain.gain.setValueAtTime(0.0001, ctx.currentTime);
      gain.gain.linearRampToValueAtTime(this.rainVolume * 0.22, ctx.currentTime + 0.35);

      source.connect(highpass);
      highpass.connect(lowpass);
      lowpass.connect(gain);
      gain.connect(ctx.destination);
      source.start();

      this.rainNodes = { source, gain };
    } catch {
      this.rainNodes = null;
    }
  }

  stopRainSound() {
    if (!this.rainNodes || !this.ctx) return;
    try {
      const { source, gain } = this.rainNodes;
      gain.gain.setTargetAtTime(0.0001, this.ctx.currentTime, 0.12);
      setTimeout(() => {
        try {
          source.stop();
        } catch {
          // ignora
        }
      }, 280);
    } catch {
      // ignora
    }
    this.rainNodes = null;
  }

  renderPlaylistUi() {
    const listEl = document.getElementById('audio-playlist');
    if (!listEl) return;
    listEl.innerHTML = '';

    this.playlist.forEach((track, idx) => {
      const row = document.createElement('div');
      row.className = `audio-track-item ${idx === this.currentTrackIndex ? 'active' : ''}`;

      const playBtn = document.createElement('button');
      playBtn.type = 'button';
      playBtn.className = 'audio-track-play';
      playBtn.textContent = `${idx === this.currentTrackIndex ? '▶ ' : ''}${track.name}`;
      playBtn.title = track.name;
      playBtn.addEventListener('click', () => {
        this.playClick();
        this.selectTrack(idx, true);
      });
      row.appendChild(playBtn);

      if (!track.builtin) {
        const delBtn = document.createElement('button');
        delBtn.type = 'button';
        delBtn.className = 'audio-track-del';
        delBtn.textContent = '×';
        delBtn.title = 'Remover música da playlist';
        delBtn.setAttribute('aria-label', `Remover ${track.name}`);
        delBtn.addEventListener('click', (e) => {
          e.stopPropagation();
          this.playClick();
          this.removeCustomTrack(track.id);
        });
        row.appendChild(delBtn);
      }

      listEl.appendChild(row);
    });
  }

  syncUi() {
    if (typeof document === 'undefined') return;
    const btnToggleBgm = document.getElementById('btn-bgm-toggle');
    const btnPrev = document.getElementById('btn-bgm-prev');
    const btnNext = document.getElementById('btn-bgm-next');
    const btnToggleSfx = document.getElementById('btn-sfx-toggle');
    const volSlider = document.getElementById('bgm-volume-slider');
    const volPct = document.getElementById('bgm-volume-pct');
    const btnRain = document.getElementById('btn-rain-audio');
    const rainSlider = document.getElementById('rain-volume-slider');
    const rainPct = document.getElementById('rain-volume-pct');
    const hudIcon = document.getElementById('hud-audio-icon');
    const trackNameEl = document.getElementById('bgm-track-name');

    const isOn = !this.bgmUserPaused && (this.bgmPlaying || !this.bgm?.paused);
    if (btnToggleBgm) btnToggleBgm.textContent = isOn ? '⏸ Pausar' : '▶ Tocar';
    if (btnPrev) btnPrev.disabled = this.playlist.length <= 1;
    if (btnNext) btnNext.disabled = this.playlist.length <= 1;
    if (btnToggleSfx) btnToggleSfx.textContent = this.sfxMuted ? 'Efeitos: OFF' : 'Efeitos: ON';
    if (volSlider) volSlider.value = String(Math.round(this.volume * 100));
    if (volPct) volPct.textContent = `${Math.round(this.volume * 100)}%`;

    if (btnRain) {
      btnRain.textContent = this.rainEnabled ? '🌧️ Chuva: ON' : '🌧️ Chuva: OFF';
      btnRain.setAttribute('aria-pressed', String(this.rainEnabled));
    }
    if (rainSlider) rainSlider.value = String(Math.round(this.rainVolume * 100));
    if (rainPct) rainPct.textContent = `${Math.round(this.rainVolume * 100)}%`;
    if (hudIcon) hudIcon.textContent = this.bgmUserPaused && !this.rainEnabled ? '🔇' : '🎵';
    if (trackNameEl) trackNameEl.textContent = this.getCurrentTrack()?.name || DEFAULT_TRACK.name;

    this.renderPlaylistUi();
  }

  /* ========================================================================
     FEEDBACK TÁTIL (HAPTICS) + EFEITOS SONOROS WEB AUDIO
     ======================================================================== */
  vibrate(pattern) {
    if (this.sfxMuted) return;
    try {
      if (typeof navigator !== 'undefined' && typeof navigator.vibrate === 'function') {
        navigator.vibrate(pattern);
      }
    } catch {
      // ignora em navegadores sem suporte
    }
  }

  _ctx(forceEvenIfSfxMuted = false) {
    if (!forceEvenIfSfxMuted && this.sfxMuted) return null;
    if (typeof window === 'undefined') return null;
    const AudioCtx = window.AudioContext || window.webkitAudioContext;
    if (!AudioCtx) return null;
    if (!this.ctx) {
      try {
        this.ctx = new AudioCtx();
      } catch {
        return null;
      }
    }
    if (this.ctx.state === 'suspended') {
      this.ctx.resume().catch(() => {});
    }
    return this.ctx;
  }

  _tone({ freq, endFreq = null, duration = 0.05, type = 'sine', volume = 0.06, delay = 0 }) {
    const ctx = this._ctx();
    if (!ctx) return;
    try {
      const now = ctx.currentTime + delay;
      const osc = ctx.createOscillator();
      const gain = ctx.createGain();
      osc.type = type;
      osc.frequency.setValueAtTime(freq, now);
      if (endFreq !== null) {
        osc.frequency.exponentialRampToValueAtTime(Math.max(40, endFreq), now + duration);
      }
      gain.gain.setValueAtTime(0.0001, now);
      gain.gain.linearRampToValueAtTime(volume, now + 0.006);
      gain.gain.exponentialRampToValueAtTime(0.0001, now + duration);
      osc.connect(gain);
      gain.connect(ctx.destination);
      osc.start(now);
      osc.stop(now + duration + 0.015);
    } catch {
      // ignora
    }
  }

  playClick() {
    this._tone({ freq: 580, endFreq: 400, duration: 0.025, type: 'triangle', volume: 0.05 });
    this.vibrate(12);
  }

  playKey() {
    this._tone({ freq: 740, endFreq: 320, duration: 0.022, type: 'triangle', volume: 0.045 });
    this.vibrate(10);
  }

  playLongPress() {
    this._tone({ freq: 440, endFreq: 660, duration: 0.045, type: 'sine', volume: 0.055 });
    this.vibrate(28);
  }

  playLampSwitch() {
    this._tone({ freq: 920, endFreq: 520, duration: 0.03, type: 'square', volume: 0.035 });
    this.vibrate(16);
  }

  playCoffeeSip() {
    this._tone({ freq: 290, endFreq: 510, duration: 0.14, type: 'sine', volume: 0.055, delay: 0 });
    this._tone({ freq: 440, endFreq: 340, duration: 0.12, type: 'sine', volume: 0.045, delay: 0.16 });
    this._tone({ freq: 1480, endFreq: 1320, duration: 0.09, type: 'triangle', volume: 0.035, delay: 0.34 });
    this.vibrate([18, 45, 18]);
  }

  playPageFlip() {
    this._tone({ freq: 420, endFreq: 680, duration: 0.055, type: 'sine', volume: 0.04 });
    this.vibrate(12);
  }

  playStepDone() {
    this._tone({ freq: 587.33, duration: 0.075, type: 'sine', volume: 0.07, delay: 0 });
    this._tone({ freq: 880, duration: 0.12, type: 'triangle', volume: 0.065, delay: 0.07 });
    this.vibrate([20, 35, 30]);
  }

  playPomodoroBell() {
    this._tone({ freq: 880, duration: 0.28, type: 'sine', volume: 0.08, delay: 0 });
    this._tone({ freq: 1318.5, duration: 0.36, type: 'sine', volume: 0.07, delay: 0.18 });
    this.vibrate([35, 50, 35, 50, 60]);
  }

  playChallengeComplete() {
    const notes = [
      { freq: 523.25, delay: 0, duration: 0.09 },
      { freq: 659.25, delay: 0.09, duration: 0.09 },
      { freq: 783.99, delay: 0.18, duration: 0.1 },
      { freq: 1046.5, delay: 0.28, duration: 0.26 }
    ];
    for (const n of notes) {
      this._tone({ ...n, type: 'triangle', volume: 0.08 });
    }
    this.vibrate([30, 45, 30, 45, 75]);
  }

  playDoorTransition() {
    this._tone({ freq: 210, endFreq: 130, duration: 0.08, type: 'triangle', volume: 0.06, delay: 0 });
    this._tone({ freq: 320, endFreq: 480, duration: 0.14, type: 'sine', volume: 0.04, delay: 0.09 });
    this.vibrate([18, 30, 14]);
  }

  playCoffeeBrew() {
    const bubbles = [
      { freq: 340, endFreq: 520, delay: 0, duration: 0.09 },
      { freq: 420, endFreq: 660, delay: 0.11, duration: 0.09 },
      { freq: 390, endFreq: 600, delay: 0.22, duration: 0.1 },
      { freq: 520, endFreq: 760, delay: 0.34, duration: 0.11 },
      { freq: 880, endFreq: 1175, delay: 0.48, duration: 0.18 }
    ];
    for (const b of bubbles) {
      this._tone({ ...b, type: 'sine', volume: 0.055 });
    }
    this.vibrate([16, 40, 16, 40, 28]);
  }

  playFridgeHum() {
    this._tone({ freq: 240, endFreq: 195, duration: 0.09, type: 'sine', volume: 0.05, delay: 0 });
    this._tone({ freq: 620, endFreq: 740, duration: 0.08, type: 'triangle', volume: 0.035, delay: 0.09 });
    this.vibrate(18);
  }

  playFridgeDoor(opening = true) {
    if (opening) {
      this._tone({ freq: 185, endFreq: 310, duration: 0.12, type: 'triangle', volume: 0.06, delay: 0 });
      this._tone({ freq: 520, endFreq: 680, duration: 0.08, type: 'sine', volume: 0.04, delay: 0.08 });
    } else {
      this._tone({ freq: 280, endFreq: 120, duration: 0.1, type: 'triangle', volume: 0.07, delay: 0 });
    }
    this.vibrate(opening ? 18 : [14, 20, 22]);
  }

  playPickup() {
    this._tone({ freq: 440, endFreq: 660, duration: 0.065, type: 'sine', volume: 0.06, delay: 0 });
    this._tone({ freq: 660, endFreq: 840, duration: 0.055, type: 'triangle', volume: 0.045, delay: 0.055 });
    this.vibrate(18);
  }

  playPlace() {
    this._tone({ freq: 320, endFreq: 170, duration: 0.07, type: 'triangle', volume: 0.065, delay: 0 });
    this._tone({ freq: 510, endFreq: 420, duration: 0.04, type: 'sine', volume: 0.035, delay: 0.05 });
    this.vibrate([14, 20, 14]);
  }

  playEatCrunch() {
    const bites = [
      { freq: 310, endFreq: 160, delay: 0, duration: 0.06 },
      { freq: 420, endFreq: 210, delay: 0.11, duration: 0.06 },
      { freq: 360, endFreq: 190, delay: 0.22, duration: 0.07 },
      { freq: 660, endFreq: 880, delay: 0.34, duration: 0.12 }
    ];
    for (const b of bites) {
      this._tone({ ...b, type: 'triangle', volume: 0.06 });
    }
    this.vibrate([15, 35, 15, 35, 22]);
  }

  playPrinterJob() {
    for (let i = 0; i < 4; i++) {
      this._tone({ freq: 240 + (i % 2) * 80, endFreq: 300, duration: 0.07, type: 'sawtooth', volume: 0.028, delay: i * 0.11 });
    }
    this._tone({ freq: 784, endFreq: 1046.5, duration: 0.16, type: 'sine', volume: 0.065, delay: 0.48 });
    this.vibrate([20, 40, 20, 40, 35]);
  }

  playSleepChime() {
    const notes = [
      { freq: 523.25, delay: 0, duration: 0.24 },
      { freq: 659.25, delay: 0.18, duration: 0.24 },
      { freq: 783.99, delay: 0.36, duration: 0.32 }
    ];
    for (const n of notes) {
      this._tone({ ...n, type: 'sine', volume: 0.055 });
    }
    this.vibrate([20, 60, 25]);
  }

  playError() {
    this._tone({ freq: 220, endFreq: 165, duration: 0.11, type: 'triangle', volume: 0.065 });
    this.vibrate([45, 30, 45]);
  }
}
