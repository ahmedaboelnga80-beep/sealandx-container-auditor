import * as pdfjsLib from 'pdfjs-dist';
import pdfWorkerUrl from 'pdfjs-dist/build/pdf.worker.min.mjs?url';
import { parsePdfWithLib } from './pdfParser.js';

// Point PDF.js worker to the Vite-bundled local asset (100% offline — works on Web, iPhone PWA, Android Capacitor, and Electron)
pdfjsLib.GlobalWorkerOptions.workerSrc = pdfWorkerUrl;

export async function parsePdfArrayBuffer(arrayBuffer, fileName) {
  return parsePdfWithLib(arrayBuffer, fileName, pdfjsLib);
}
