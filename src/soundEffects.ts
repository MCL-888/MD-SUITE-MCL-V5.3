export interface SoundPrefs {
  enabled: boolean;
  buttonClicks: boolean;
  tabSwitch: boolean;
  uploadConfirm: boolean;
}

const SOUND_PREFS_KEY = 'md5_sound_prefs';

const DEFAULT_SOUND_PREFS: SoundPrefs = {
  enabled: true,
  buttonClicks: true,
  tabSwitch: true,
  uploadConfirm: true,
};

const TAB_BODY_FREQS: Record<string, number> = {
  existencias: 415.3,
  cobranza: 440.0,
  envios: 466.16,
  ventas: 493.88,
  clientes: 523.25,
  cargas: 554.37,
};

let audioCtx: AudioContext | null = null;
let noiseBuffer: AudioBuffer | null = null;
let lastClickStamp = 0;

export function getSoundPrefs(): SoundPrefs {
  try {
    const raw = localStorage.getItem(SOUND_PREFS_KEY);
    if (!raw) return {...DEFAULT_SOUND_PREFS};
    const parsed = JSON.parse(raw);
    return {
      enabled: parsed.enabled !== false,
      buttonClicks: parsed.buttonClicks !== false,
      tabSwitch: parsed.tabSwitch !== false,
      uploadConfirm: parsed.uploadConfirm !== false,
    };
  } catch {
    return {...DEFAULT_SOUND_PREFS};
  }
}

export function setSoundPrefs(partial: Partial<SoundPrefs>): SoundPrefs {
  const next = {...getSoundPrefs(), ...partial};
  try {
    localStorage.setItem(SOUND_PREFS_KEY, JSON.stringify(next));
  } catch {
    // Ignore storage quota issues
  }
  return next;
}

function getAudioContext(): AudioContext | null {
  if (typeof window === 'undefined') return null;
  const Ctx = window.AudioContext || (window as unknown as {webkitAudioContext?: typeof AudioContext}).webkitAudioContext;
  if (!Ctx) return null;
  if (!audioCtx) {
    try {
      audioCtx = new Ctx();
    } catch {
      return null;
    }
  }
  if (audioCtx.state === 'suspended') {
    audioCtx.resume().catch(() => {});
  }
  return audioCtx;
}

function getNoiseBuffer(ctx: AudioContext): AudioBuffer {
  if (noiseBuffer && noiseBuffer.sampleRate === ctx.sampleRate) return noiseBuffer;
  const len = Math.floor(ctx.sampleRate * 0.08);
  const buf = ctx.createBuffer(1, len, ctx.sampleRate);
  const data = buf.getChannelData(0);
  for (let i = 0; i < len; i++) {
    data[i] = Math.random() * 2 - 1;
  }
  noiseBuffer = buf;
  return buf;
}

function scheduleTone(
  ctx: AudioContext,
  opts: {
    type: OscillatorType;
    freqStart: number;
    freqEnd?: number;
    startTime: number;
    duration: number;
    peakGain: number;
    attack?: number;
    cutoffHz?: number;
  },
) {
  const {type, freqStart, freqEnd, startTime, duration, peakGain, attack = 0.004, cutoffHz = 3400} = opts;
  const osc = ctx.createOscillator();
  const gain = ctx.createGain();
  const filter = ctx.createBiquadFilter();

  filter.type = 'lowpass';
  filter.frequency.setValueAtTime(cutoffHz, startTime);

  osc.type = type;
  osc.frequency.setValueAtTime(freqStart, startTime);
  if (freqEnd && freqEnd !== freqStart) {
    osc.frequency.exponentialRampToValueAtTime(Math.max(40, freqEnd), startTime + duration);
  }

  gain.gain.setValueAtTime(0.0001, startTime);
  gain.gain.linearRampToValueAtTime(peakGain, startTime + attack);
  gain.gain.exponentialRampToValueAtTime(0.0001, startTime + duration);

  osc.connect(filter);
  filter.connect(gain);
  gain.connect(ctx.destination);

  osc.start(startTime);
  osc.stop(startTime + duration + 0.01);
}

function scheduleAirTransient(ctx: AudioContext, startTime: number, centerHz: number, duration: number, peakGain: number) {
  const src = ctx.createBufferSource();
  src.buffer = getNoiseBuffer(ctx);

  const bp = ctx.createBiquadFilter();
  bp.type = 'bandpass';
  bp.frequency.setValueAtTime(centerHz, startTime);
  bp.Q.setValueAtTime(1.8, startTime);

  const gain = ctx.createGain();
  gain.gain.setValueAtTime(0.0001, startTime);
  gain.gain.linearRampToValueAtTime(peakGain, startTime + 0.003);
  gain.gain.exponentialRampToValueAtTime(0.0001, startTime + duration);

  src.connect(bp);
  bp.connect(gain);
  gain.connect(ctx.destination);

  src.start(startTime);
  src.stop(startTime + duration + 0.01);
}

/**
 * Clic táctil suave y de alta definición para botones e interruptores.
 */
export function playButtonClickSound(force = false) {
  const prefs = getSoundPrefs();
  if (!force && (!prefs.enabled || !prefs.buttonClicks)) return;

  const nowMs = performance.now();
  if (!force && nowMs - lastClickStamp < 40) return;
  lastClickStamp = nowMs;

  const ctx = getAudioContext();
  if (!ctx) return;

  const t = ctx.currentTime;
  scheduleTone(ctx, {
    type: 'sine',
    freqStart: 940,
    freqEnd: 540,
    startTime: t,
    duration: 0.032,
    peakGain: 0.042,
    attack: 0.002,
  });
  scheduleTone(ctx, {
    type: 'triangle',
    freqStart: 1880,
    freqEnd: 1120,
    startTime: t,
    duration: 0.018,
    peakGain: 0.012,
    attack: 0.002,
  });
}

/**
 * Transición moderna tipo burbuja acústica / micro-háptica al cambiar de módulo.
 */
export function playTabSwitchSound(tabId?: string, force = false) {
  const prefs = getSoundPrefs();
  if (!force && (!prefs.enabled || !prefs.tabSwitch)) return;

  const ctx = getAudioContext();
  if (!ctx) return;

  const base = (tabId && TAB_BODY_FREQS[tabId]) || 466.16;
  const t = ctx.currentTime;

  // Cuerpo orgánico corto (efecto tap de cristal/polímero moderno)
  scheduleTone(ctx, {
    type: 'sine',
    freqStart: base * 1.28,
    freqEnd: base * 0.88,
    startTime: t,
    duration: 0.044,
    peakGain: 0.048,
    attack: 0.003,
    cutoffHz: 2200,
  });
  // Destello armónico muy suave y breve
  scheduleTone(ctx, {
    type: 'sine',
    freqStart: base * 2.0,
    freqEnd: base * 1.85,
    startTime: t + 0.006,
    duration: 0.038,
    peakGain: 0.014,
    attack: 0.003,
    cutoffHz: 2800,
  });
  // Micro-aire sutil para sensación táctil contemporánea
  scheduleAirTransient(ctx, t, 2400, 0.022, 0.014);
}

/**
 * Confirmación moderna minimalista (estilo doble timbre cristalino cálido) al cargar un archivo.
 */
export function playUploadSuccessSound(force = false) {
  const prefs = getSoundPrefs();
  if (!force && (!prefs.enabled || !prefs.uploadConfirm)) return;

  const ctx = getAudioContext();
  if (!ctx) return;

  const t = ctx.currentTime;

  // 1er pulso: F#5 cálido + sub-cuerpo F#4
  scheduleTone(ctx, {
    type: 'sine',
    freqStart: 739.99,
    freqEnd: 739.99,
    startTime: t,
    duration: 0.19,
    peakGain: 0.045,
    attack: 0.007,
    cutoffHz: 2400,
  });
  scheduleTone(ctx, {
    type: 'sine',
    freqStart: 369.99,
    freqEnd: 369.99,
    startTime: t,
    duration: 0.16,
    peakGain: 0.024,
    attack: 0.008,
    cutoffHz: 1400,
  });

  // 2do pulso (78ms después): C#6 cristalino (quinta justa limpia) + shimmer
  const t2 = t + 0.078;
  scheduleTone(ctx, {
    type: 'sine',
    freqStart: 1108.73,
    freqEnd: 1108.73,
    startTime: t2,
    duration: 0.34,
    peakGain: 0.052,
    attack: 0.007,
    cutoffHz: 2600,
  });
  scheduleTone(ctx, {
    type: 'sine',
    freqStart: 554.37,
    freqEnd: 554.37,
    startTime: t2,
    duration: 0.28,
    peakGain: 0.022,
    attack: 0.008,
    cutoffHz: 1600,
  });
  scheduleTone(ctx, {
    type: 'sine',
    freqStart: 2217.46,
    freqEnd: 2217.46,
    startTime: t2 + 0.004,
    duration: 0.11,
    peakGain: 0.009,
    attack: 0.005,
    cutoffHz: 2800,
  });
}

/**
 * Aviso suave y grave de error al fallar la lectura de un archivo.
 */
export function playUploadErrorSound() {
  const prefs = getSoundPrefs();
  if (!prefs.enabled || !prefs.uploadConfirm) return;

  const ctx = getAudioContext();
  if (!ctx) return;

  const t = ctx.currentTime;
  scheduleTone(ctx, {
    type: 'sine',
    freqStart: 220,
    freqEnd: 155,
    startTime: t,
    duration: 0.075,
    peakGain: 0.042,
    attack: 0.004,
    cutoffHz: 1100,
  });
  scheduleTone(ctx, {
    type: 'sine',
    freqStart: 175,
    freqEnd: 125,
    startTime: t + 0.085,
    duration: 0.095,
    peakGain: 0.038,
    attack: 0.004,
    cutoffHz: 950,
  });
}
