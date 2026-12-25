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

// Resolve absolute worker URL relative to current page (avoids assets/assets/ relative bug)
try {
  pdfjsLib.GlobalWorkerOptions.workerSrc = new URL(pdfWorkerUrl, window.location.href).href;
} catch {
  pdfjsLib.GlobalWorkerOptions.workerSrc = pdfWorkerUrl;
}

const WORKER_RECYCLE_INTERVAL = 50; // Recycle warm Web Worker every 50 PDFs to keep mobile/web RAM flat

let mainThreadWorkerLoaded = false;
let useMainThreadFallback = false;
let workerVerified = false;
let sharedWorker = null;
let sharedWorkerUses = 0;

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

function getOrCreateSharedWorker() {
  if (sharedWorker && (sharedWorker.destroyed || sharedWorkerUses >= WORKER_RECYCLE_INTERVAL)) {
    releasePdfWorker();
  }
  if (!sharedWorker && typeof pdfjsLib.PDFWorker === 'function') {
    sharedWorker = new pdfjsLib.PDFWorker({
      name: 'sealandx-pdf-worker',
      verbosity: 0,
    });
    sharedWorkerUses = 0;
  }
  return sharedWorker;
}

/**
 * Terminate the shared PDF Web Worker (e.g., right after finishing a 100-PDF batch)
 * to immediately return worker heap memory to the browser / iOS Safari / Android WebView.
 */
export function releasePdfWorker() {
  if (sharedWorker) {
    try {
      sharedWorker.destroy();
    } catch {
      // ignore worker teardown errors
    }
    sharedWorker = null;
    sharedWorkerUses = 0;
  }
}

function toTightUint8(input) {
  if (input instanceof Uint8Array) {
    if (input.byteOffset === 0 && input.byteLength === input.buffer.byteLength) {
      return input;
    }
    return input.slice();
  }
  return new Uint8Array(input);
}

export async function parsePdfArrayBuffer(arrayBuffer, fileName) {
  const isFileProtocol = typeof window !== 'undefined' && window.location?.protocol === 'file:';

  if (isFileProtocol || useMainThreadFallback) {
    await ensureMainThreadWorker();
    return parsePdfWithLib(toTightUint8(arrayBuffer), fileName, pdfjsLib);
  }

  // Only clone a fallback buffer before the Web Worker has succeeded at least once
  // (pdf.js transfers data.buffer to the worker, detaching it on the first attempt).
  const rawView = toTightUint8(arrayBuffer);
  const primaryBytes = workerVerified ? rawView : rawView.slice();
  const backupBytes = workerVerified ? null : rawView.slice();

  try {
    const worker = getOrCreateSharedWorker();
    const result = await parsePdfWithLib(primaryBytes, fileName, pdfjsLib, { worker });
    workerVerified = true;
    sharedWorkerUses++;
    return result;
  } catch (err) {
    // If a single corrupted PDF fails on an already-verified worker, rethrow cleanly
    // instead of wrongly disabling the Web Worker for valid PDFs.
    const isPdfContentError =
      err &&
      (err.name === 'InvalidPDFException' ||
        err.name === 'PasswordException' ||
        err.name === 'MissingPDFException' ||
        err.name === 'UnexpectedResponseException');

    if (workerVerified && isPdfContentError) {
      throw err;
    }

    // Worker initialization or transport error -> recycle once or switch to bundled main-thread worker
    releasePdfWorker();

    if (!workerVerified && backupBytes) {
      console.warn('PDF Web Worker failed, falling back to bundled main-thread worker:', err);
      useMainThreadFallback = true;
      await ensureMainThreadWorker();
      return parsePdfWithLib(backupBytes, fileName, pdfjsLib);
    }

    // If an already-verified worker crashed mid-batch on a non-content error,
    // recover by trying once with main-thread worker only if buffer is still intact; otherwise rethrow.
    if (rawView.byteLength > 0) {
      console.warn('PDF Web Worker crashed mid-batch, retrying on main-thread worker:', err);
      useMainThreadFallback = true;
      await ensureMainThreadWorker();
      return parsePdfWithLib(rawView, fileName, pdfjsLib);
    }

    throw err;
  }
}
