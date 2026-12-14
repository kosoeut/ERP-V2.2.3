import { Utils } from './utils.js';

let html5QrCode = null;
let isScanning = false;
let activeCallback = null;

function playBeep() {
  try {
    const ctx = new (window.AudioContext || window.webkitAudioContext)();
    const osc = ctx.createOscillator();
    const gain = ctx.createGain();
    osc.type = 'sine';
    osc.frequency.setValueAtTime(1050, ctx.currentTime);
    gain.gain.setValueAtTime(0.15, ctx.currentTime);
    osc.connect(gain);
    gain.connect(ctx.destination);
    osc.start();
    osc.stop(ctx.currentTime + 0.12);
  } catch (_) {}
}

function stopAllVideoTracks() {
  try {
    const reader = document.getElementById('qr-reader');
    if (!reader) return;
    reader.querySelectorAll('video').forEach(v => {
      try {
        const s = v.srcObject;
        if (s && typeof s.getTracks === 'function') s.getTracks().forEach(t => t.stop());
        v.srcObject = null;
      } catch (_) {}
    });
  } catch (_) {}
}

function bindScannerModalControls() {
  const modal = document.getElementById('scanner-modal');
  const closeBtn = document.getElementById('scanner-close');
  const manualForm = document.getElementById('scanner-manual-form');
  const manualInp = document.getElementById('scanner-manual-input');

  if (closeBtn && !closeBtn.dataset.bound) {
    closeBtn.dataset.bound = '1';
    closeBtn.onclick = () => Scanner.close();
  }
  if (modal && !modal.dataset.bound) {
    modal.dataset.bound = '1';
    modal.addEventListener('click', (e) => {
      if (e.target === modal) Scanner.close();
    });
  }
  if (manualForm && !manualForm.dataset.bound) {
    manualForm.dataset.bound = '1';
    manualForm.onsubmit = async (e) => {
      e.preventDefault();
      const code = String(manualInp?.value || '').trim();
      if (!code) return;
      const cb = activeCallback;
      manualInp.value = '';
      playBeep();
      await Scanner.close();
      if (cb) cb(code);
    };
  }
}

export const Scanner = {
  async open(onScanned) {
    bindScannerModalControls();
    activeCallback = onScanned;

    const modal = document.getElementById('scanner-modal');
    const manualInp = document.getElementById('scanner-manual-input');
    if (!modal) return Utils.toast('Scanner modal not found in index.html', 'error');

    modal.classList.remove('hidden');
    modal.classList.add('flex');
    if (manualInp) manualInp.value = '';

    if (!window.Html5Qrcode) {
      Utils.toast('Camera library unavailable — use manual barcode input below.', 'info');
      setTimeout(() => manualInp?.focus(), 60);
      return;
    }

    try {
      await this.stopCameraOnly();
      html5QrCode = new Html5Qrcode('qr-reader');
      isScanning = true;
      await html5QrCode.start(
        { facingMode: 'environment' },
        { fps: 10, qrbox: { width: 240, height: 150 } },
        async (decodedText) => {
          const cb = activeCallback;
          playBeep();
          await this.close();
          if (cb) cb(String(decodedText || '').trim());
        },
        () => {}
      );
    } catch (_) {
      isScanning = false;
      Utils.toast('Camera unavailable — type or USB-scan code below.', 'info');
      setTimeout(() => manualInp?.focus(), 60);
    }
  },

  async stopCameraOnly() {
    if (html5QrCode && isScanning) {
      try {
        await html5QrCode.stop();
        html5QrCode.clear();
      } catch (_) {}
    }
    stopAllVideoTracks();
    isScanning = false;
  },

  async close() {
    activeCallback = null;
    await this.stopCameraOnly();
    const modal = document.getElementById('scanner-modal');
    if (modal) {
      modal.classList.add('hidden');
      modal.classList.remove('flex');
    }
  },

  async stop() {
    return this.close();
  }
};
// === END OF scanner.js ===