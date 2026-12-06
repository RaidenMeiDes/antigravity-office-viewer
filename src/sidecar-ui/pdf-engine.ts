import * as pdfjsLib from 'pdfjs-dist/legacy/build/pdf.mjs';
import * as pdfjsWorker from 'pdfjs-dist/legacy/build/pdf.worker.mjs';

// Embed PDF.js worker directly in-process so Electron iframe sandbox never blocks Worker creation
(globalThis as any).pdfjsWorker = pdfjsWorker;

(window as any).__OFFICE_PDF_ENGINE__ = {
  getDocument: pdfjsLib.getDocument,
  TextLayer: pdfjsLib.TextLayer,
};
