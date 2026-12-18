import * as pdfjsLib from 'pdfjs-dist/legacy/build/pdf.mjs';
import pdfWorkerUrl from 'pdfjs-dist/legacy/build/pdf.worker.min.mjs?url';
import { parsePdfWithLib } from './pdfParser.js';

// Safety polyfill for Uint8Array.prototype.toHex on Electron / iOS Safari / Android WebView
if (typeof Uint8Array !== 'undefined' && typeof Uint8Array.prototype.toHex !== 'function') {
  Object.defineProperty(Uint8Array.prototype, 'toHex', {
    configurable: true,
    writable: true,
    value: function toHex() {
      let out = '';
      for (let i = 0; i < this.length; i++) {
        out += this[i].toString(16).padStart(2, '0');
      }
      return out;
    },
  });
}

let mainThreadWorkerLoaded = false;

async function ensureMainThreadWorker() {
  if (mainThreadWorkerLoaded && globalThis.pdfjsWorker?.WorkerMessageHandler) {
    return;
  }
  const mod = await import('pdfjs-dist/legacy/build/pdf.worker.min.mjs');
  if (mod?.WorkerMessageHandler) {
    globalThis.pdfjsWorker = { WorkerMessageHandler: mod.WorkerMessageHandler };
  }
  mainThreadWorkerLoaded = true;
}

// Resolve absolute worker URL relative to current page (avoids assets/assets/ relative bug)
try {
  pdfjsLib.GlobalWorkerOptions.workerSrc = new URL(pdfWorkerUrl, window.location.href).href;
} catch {
  pdfjsLib.GlobalWorkerOptions.workerSrc = pdfWorkerUrl;
}

export async function parsePdfArrayBuffer(arrayBuffer, fileName) {
  const safeBytes = new Uint8Array(arrayBuffer).slice();
  const isFileProtocol = typeof window !== 'undefined' && window.location?.protocol === 'file:';

  if (isFileProtocol) {
    await ensureMainThreadWorker();
    return parsePdfWithLib(safeBytes, fileName, pdfjsLib);
  }

  try {
    return await parsePdfWithLib(safeBytes.slice(), fileName, pdfjsLib);
  } catch (err) {
    console.warn('PDF Web Worker failed, falling back to bundled main-thread worker:', err);
    await ensureMainThreadWorker();
    return parsePdfWithLib(safeBytes, fileName, pdfjsLib);
  }
}
