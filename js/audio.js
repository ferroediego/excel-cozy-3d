/**
 * audio.js — Música ambiente em loop (assets/audio/bgm.mp3) + efeitos sonoros sutis via Web Audio API
 * Respeita autoplay mobile (inicia no primeiro toque), com controle de volume, mudo e troca de faixa local.
 */

const AUDIO_STORAGE_KEY = 'excelCozy3d_audio_v1';

export class CozyAudioManager {
  constructor() {
    this.prefs = this.loadPrefs();
    this.bgm = null;
    this.bgmPlaying = false;
    this.bgmUserPaused = this.prefs.bgmMuted;
    this.sfxMuted = this.prefs.sfxMuted;
    this.volume = this.prefs.volume;
    this.ctx = null;
    this.customObjectUrl = null;
    this.firstGestureBound = false;

    this.initBgmElement();
    this.bindUi();
    this.bindFirstGestureAutoplay();
  }

  loadPrefs() {
    const defaults = { volume: 0.35, bgmMuted: false, sfxMuted: false };
    try {
      const raw = localStorage.getItem(AUDIO_STORAGE_KEY);
      if (!raw) return defaults;
      const parsed = JSON.parse(raw);
      return {
        volume: typeof parsed.volume === 'number' ? Math.max(0, Math.min(1, parsed.volume)) : 0.35,
        bgmMuted: Boolean(parsed.bgmMuted),
        sfxMuted: Boolean(parsed.sfxMuted)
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
          sfxMuted: this.sfxMuted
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

    // Tratamento silencioso caso o arquivo falhe ou esteja ausente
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
        this.bgm.play().catch(() => {
          // Navegador pode bloquear em modo headless sem interação real
        });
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
    const btnPick = document.getElementById('btn-pick-audio');
    const fileInput = document.getElementById('audio-file-input');

    const togglePopover = (e) => {
      e.stopPropagation();
      this.playClick();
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

    btnToggleBgm?.addEventListener('click', () => {
      this.toggleBgm();
    });

    btnToggleSfx?.addEventListener('click', () => {
      this.sfxMuted = !this.sfxMuted;
      this.savePrefs();
      this.syncUi();
      if (!this.sfxMuted) this.playClick();
    });

    volSlider?.addEventListener('input', (e) => {
      const pct = Number(e.target.value);
      this.setVolume(pct / 100);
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
    if (!this.bgm) return;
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
  }

  setVolume(val) {
    this.volume = Math.max(0, Math.min(1, val));
    if (this.bgm) this.bgm.volume = this.volume;
    this.savePrefs();
    this.syncUi();
  }

  syncUi() {
    if (typeof document === 'undefined') return;
    const btnToggleBgm = document.getElementById('btn-bgm-toggle');
    const btnToggleSfx = document.getElementById('btn-sfx-toggle');
    const volSlider = document.getElementById('bgm-volume-slider');
    const volPct = document.getElementById('bgm-volume-pct');
    const hudIcon = document.getElementById('hud-audio-icon');

    const isOn = !this.bgmUserPaused && (this.bgmPlaying || !this.bgm?.paused);
    if (btnToggleBgm) btnToggleBgm.textContent = isOn ? 'Pausar Música' : 'Ligar Música';
    if (btnToggleSfx) btnToggleSfx.textContent = this.sfxMuted ? 'Efeitos: OFF' : 'Efeitos: ON';
    if (volSlider) volSlider.value = String(Math.round(this.volume * 100));
    if (volPct) volPct.textContent = `${Math.round(this.volume * 100)}%`;
    if (hudIcon) hudIcon.textContent = this.bgmUserPaused ? '🔇' : '🎵';
  }

  /* ========================================================================
     EFEITOS SONOROS LEVES (WEB AUDIO API)
     ======================================================================== */
  _ctx() {
    if (this.sfxMuted || typeof window === 'undefined') return null;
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
  }

  playKey() {
    this._tone({ freq: 740, endFreq: 320, duration: 0.022, type: 'triangle', volume: 0.045 });
  }

  playCoffeeSip() {
    // Som suave aconchegante de gole + tilintar leve de porcelana
    this._tone({ freq: 290, endFreq: 510, duration: 0.14, type: 'sine', volume: 0.055, delay: 0 });
    this._tone({ freq: 440, endFreq: 340, duration: 0.12, type: 'sine', volume: 0.045, delay: 0.16 });
    this._tone({ freq: 1480, endFreq: 1320, duration: 0.09, type: 'triangle', volume: 0.035, delay: 0.34 });
  }

  playPageFlip() {
    this._tone({ freq: 420, endFreq: 680, duration: 0.055, type: 'sine', volume: 0.04 });
  }

  playStepDone() {
    this._tone({ freq: 587.33, duration: 0.075, type: 'sine', volume: 0.07, delay: 0 });
    this._tone({ freq: 880, duration: 0.12, type: 'triangle', volume: 0.065, delay: 0.07 });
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
  }

  playError() {
    this._tone({ freq: 220, endFreq: 165, duration: 0.11, type: 'triangle', volume: 0.065 });
  }
}
