export const ID_WIDTH = 6;

export function normalizeId(value) {
  let raw = String(value ?? '');
  const query = raw.match(/[?&]c=([^&#]+)/i);
  if (query) { try { raw = decodeURIComponent(query[1].replace(/\+/g, ' ')); } catch (_) { raw = query[1]; } }
  raw = raw.replace(/\s+/g, '').replace(/^CRT-/i, '');
  return /^\d+$/.test(raw) ? raw.padStart(ID_WIDTH, '0') : null;
}

export function parseCartridgeId(value) {
  const raw = String(value || '').trim();
  const queryId = raw.match(/[?&]c=([^&#]+)/i);
  let candidate = raw;
  if (queryId) {
    try { candidate = decodeURIComponent(queryId[1].replace(/\+/g, ' ')); }
    catch (_) { candidate = queryId[1]; }
  }
  if (/^(?:CRT-)?\d+$/i.test(candidate.trim())) return normalizeId(candidate);
  const match = candidate.match(/(?:^|[^A-Z0-9])(CRT-\d{6,})(?![A-Z0-9])/i);
  return match ? normalizeId(match[1]) : null;
}

export function readScannerPreferences(key, defaults = {}) {
  try {
    const value = JSON.parse(localStorage.getItem(key) || 'null');
    return value && typeof value === 'object' ? { ...defaults, ...value } : { ...defaults };
  } catch (_) {
    return { ...defaults };
  }
}

export function writeScannerPreferences(key, value) {
  try { localStorage.setItem(key, JSON.stringify(value)); }
  catch (_) { /* Preferences stay in memory for the current page. */ }
}

function waitForFirstVideoFrame(video) {
  if (!video || video.readyState >= HTMLMediaElement.HAVE_CURRENT_DATA) return Promise.resolve();
  return new Promise(resolve => {
    const finish = () => { clearTimeout(timeout); video.removeEventListener('loadeddata', finish); resolve(); };
    const timeout = setTimeout(finish, 2500);
    video.addEventListener('loadeddata', finish, { once: true });
  });
}

export class QrCamera {
  constructor(readerId, { onDecoded, onDecodeError } = {}) {
    if (!window.Html5Qrcode) throw new Error('Не вдалося завантажити сканер камери.');
    this.readerId = readerId;
    this.scanner = new Html5Qrcode(readerId, {
      verbose: false,
      formatsToSupport: [Html5QrcodeSupportedFormats.QR_CODE],
      useBarcodeDetectorIfSupported: true,
      useBarCodeDetectorIfSupported: true
    });
    this.onDecoded = onDecoded || (() => {});
    this.onDecodeError = onDecodeError || (() => {});
    this.recentIds = new Map();
    this.startedAt = 0;
    this.firstDecoded = false;
    this.firstDecodedAt = 0;
    this.videoReadyAt = 0;
    this.frameWindowAt = 0;
    this.framesInWindow = 0;
  }

  recordProcessedFrame() {
    const now = performance.now();
    if (!this.frameWindowAt) this.frameWindowAt = now;
    this.framesInWindow++;
    const elapsed = now - this.frameWindowAt;
    if (elapsed >= 1000) {
      console.info('[камера] Фактично обробляється:', `${(this.framesInWindow * 1000 / elapsed).toFixed(1)} кадр/с`);
      this.frameWindowAt = now;
      this.framesInWindow = 0;
    }
  }

  async start() {
    this.startedAt = performance.now();
    this.firstDecoded = false;
    this.firstDecodedAt = 0;
    this.videoReadyAt = 0;
    this.frameWindowAt = 0;
    this.framesInWindow = 0;
    console.time('[камера] старт → відео готове');
    try {
      await this.scanner.start(
        { facingMode: 'environment' },
        {
          fps: 20,
          qrbox: (width, height) => {
            const size = Math.max(1, Math.round(Math.min(width, height) * 0.7));
            return { width: size, height: size };
          },
          disableFlip: true,
          videoConstraints: {
            facingMode: { ideal: 'environment' },
            width: { ideal: 1280, max: 1280 },
            height: { ideal: 720, max: 720 },
            advanced: [{ focusMode: 'continuous' }]
          }
        },
        async decodedText => {
          this.recordProcessedFrame();
          const now = performance.now();
          if (!this.firstDecoded) {
            this.firstDecoded = true;
            if (this.videoReadyAt) console.timeEnd('[камера] відео готове → перше розпізнавання');
            else this.firstDecodedAt = now;
          }
          const id = parseCartridgeId(decodedText);
          if (id) {
            const previousAt = this.recentIds.get(id) || 0;
            if (now - previousAt < 3000) return;
            this.recentIds.set(id, now);
            if (this.recentIds.size > 50) this.recentIds.delete(this.recentIds.keys().next().value);
            try { this.scanner.pause(false); } catch (_) { return; }
          }
          await this.onDecoded({
            decodedText,
            id,
            recognizedAt: now,
            startupMs: Math.round(now - this.startedAt)
          });
        },
        error => {
          this.recordProcessedFrame();
          this.onDecodeError(error);
        }
      );
      const video = document.querySelector(`#${this.readerId || ''} video`);
      await waitForFirstVideoFrame(video);
      console.timeEnd('[камера] старт → відео готове');
      this.videoReadyAt = performance.now();
      console.time('[камера] відео готове → перше розпізнавання');
      if (this.firstDecodedAt) {
        console.timeEnd('[камера] відео готове → перше розпізнавання');
        console.info('[камера] Перше розпізнавання відбулося до завершення очікування відео ready-state.');
      }
    } catch (error) {
      console.timeEnd('[камера] старт → відео готове');
      try { await this.scanner.stop(); } catch (_) { /* Start may not have acquired a stream. */ }
      try { await this.scanner.clear(); } catch (_) { /* Reader may not have been initialized. */ }
      throw error;
    }
  }

  pause() { this.scanner.pause(false); }
  resume() { this.scanner.resume(); }
  async stop() { await this.scanner.stop(); }
  async clear() { await this.scanner.clear(); }
}
