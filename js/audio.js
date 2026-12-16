/**
 * audio.js (V2) — Música ambiente em loop (assets/audio/bgm.mp3), chuva suave sintetizada
 * via Web Audio API, efeitos sonoros sutis e feedback tátil seguro (navigator.vibrate).
 */

const AUDIO_STORAGE_KEY = 'excelCozy3d_audio_v2';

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

    this.ctx = null;
    this.rainNodes = null;
    this.customObjectUrl = null;
    this.firstGestureBound = false;

    this.initBgmElement();
    this.bindUi();
    this.bindFirstGestureAutoplay();
  }

  loadPrefs() {
    const defaults = {
      volume: 0.35,
      bgmMuted: false,
      sfxMuted: false,
      rainEnabled: false,
      rainVolume: 0.35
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
        rainVolume: typeof p.rainVolume === 'number' ? Math.max(0, Math.min(1, p.rainVolume)) : 0.35
      };
    } catch {
      return defaults;
    }
  }

  savePrefs() {
    try {
      localStorage.setItem(
        AUDIO_STORAGE_KEY,
        JSON.stringify({
          volume: this.volume,
          bgmMuted: this.bgmUserPaused,
          sfxMuted: this.sfxMuted,
          rainEnabled: this.rainEnabled,
          rainVolume: this.rainVolume
        })
      );
    } catch {
      // ignora
    }
  }

  initBgmElement() {
    if (typeof Audio === 'undefined') return;
    this.bgm = new Audio('assets/audio/bgm.mp3');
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
    });
    this.bgm.addEventListener('pause', () => {
      this.bgmPlaying = false;
      this.syncUi();
    });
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
    const btnToggleBgm = document.getElementById('btn-bgm-toggle');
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
        !btnRoom?.contains(e.target) &&
        !btnPc?.contains(e.target)
      ) {
        popover.classList.add('hidden');
      }
    });

    btnToggleBgm?.addEventListener('click', () => this.toggleBgm());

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

    fileInput?.addEventListener('change', (e) => {
      const file = e.target.files?.[0];
      if (!file || !this.bgm) return;
      if (this.customObjectUrl) URL.revokeObjectURL(this.customObjectUrl);
      this.customObjectUrl = URL.createObjectURL(file);
      this.bgm.src = this.customObjectUrl;
      this.bgmUserPaused = false;
      const trackEl = document.getElementById('bgm-track-name');
      if (trackEl) trackEl.textContent = file.name;
      this.bgm.play().catch(() => {});
      this.syncUi();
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
      // Gera 2 segundos de ruído rosa filtrado para chuva calma na janela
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

  syncUi() {
    if (typeof document === 'undefined') return;
    const btnToggleBgm = document.getElementById('btn-bgm-toggle');
    const btnToggleSfx = document.getElementById('btn-sfx-toggle');
    const volSlider = document.getElementById('bgm-volume-slider');
    const volPct = document.getElementById('bgm-volume-pct');
    const btnRain = document.getElementById('btn-rain-audio');
    const rainSlider = document.getElementById('rain-volume-slider');
    const rainPct = document.getElementById('rain-volume-pct');
    const hudIcon = document.getElementById('hud-audio-icon');

    const isOn = !this.bgmUserPaused && (this.bgmPlaying || !this.bgm?.paused);
    if (btnToggleBgm) btnToggleBgm.textContent = isOn ? 'Pausar Música' : 'Ligar Música';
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

  playError() {
    this._tone({ freq: 220, endFreq: 165, duration: 0.11, type: 'triangle', volume: 0.065 });
    this.vibrate([45, 30, 45]);
  }
}
