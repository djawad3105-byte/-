import * as pdfjsLib from 'pdfjs-dist';
import pdfWorkerUrl from 'pdfjs-dist/build/pdf.worker.min.mjs?url';
import { PDFDocument, rgb, degrees } from 'pdf-lib';
import { PlacedAnnotation } from '../types/document';

pdfjsLib.GlobalWorkerOptions.workerSrc = pdfWorkerUrl;

export interface RenderedPdfPage {
  pageIndex: number;
  dataUrl: string;
  width: number;
  height: number;
  text: string;
}

export async function renderPdfPages(
  buffer: ArrayBuffer,
  scale = 1.6
): Promise<{ pageCount: number; pages: RenderedPdfPage[] }> {
  const safeCopy = new Uint8Array(buffer.slice(0));
  const loadingTask = pdfjsLib.getDocument({ data: safeCopy });
  const pdf = await loadingTask.promise;
  const pages: RenderedPdfPage[] = [];

  for (let i = 1; i <= pdf.numPages; i++) {
    const page = await pdf.getPage(i);
    const viewport = page.getViewport({ scale });
    const canvas = document.createElement('canvas');
    canvas.width = Math.max(1, Math.floor(viewport.width));
    canvas.height = Math.max(1, Math.floor(viewport.height));
    const ctx = canvas.getContext('2d')!;
    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(0, 0, canvas.width, canvas.height);

    await page.render({ canvasContext: ctx, viewport, canvas }).promise;

    let text = '';
    try {
      const textContent = await page.getTextContent();
      text = textContent.items
        .map((item) => ('str' in item ? item.str : ''))
        .join(' ')
        .trim();
    } catch {
      text = '';
    }

    pages.push({
      pageIndex: i - 1,
      dataUrl: canvas.toDataURL('image/png'),
      width: canvas.width,
      height: canvas.height,
      text,
    });
  }

  return { pageCount: pdf.numPages, pages };
}

export async function extractPdfText(buffer: ArrayBuffer): Promise<string> {
  try {
    const safeCopy = new Uint8Array(buffer.slice(0));
    const pdf = await pdfjsLib.getDocument({ data: safeCopy }).promise;
    const chunks: string[] = [];
    for (let i = 1; i <= pdf.numPages; i++) {
      const page = await pdf.getPage(i);
      const tc = await page.getTextContent();
      const pageText = tc.items
        .map((it) => ('str' in it ? it.str : ''))
        .join(' ')
        .replace(/\s+/g, ' ')
        .trim();
      if (pageText) chunks.push(pageText);
    }
    return chunks.join('\n\n');
  } catch {
    return '';
  }
}

export async function getPdfPageCount(buffer: ArrayBuffer): Promise<number> {
  const pdfDoc = await PDFDocument.load(buffer.slice(0), { ignoreEncryption: true });
  return pdfDoc.getPageCount();
}

export async function rotatePdfPage(
  buffer: ArrayBuffer,
  pageIndex: number,
  deltaDegrees = 90
): Promise<ArrayBuffer> {
  const pdfDoc = await PDFDocument.load(buffer.slice(0), { ignoreEncryption: true });
  const pages = pdfDoc.getPages();
  const page = pages[pageIndex];
  if (page) {
    const current = page.getRotation().angle;
    page.setRotation(degrees((current + deltaDegrees + 360) % 360));
  }
  const saved = await pdfDoc.save();
  return saved.buffer.slice(saved.byteOffset, saved.byteOffset + saved.byteLength) as ArrayBuffer;
}

export async function deletePdfPage(
  buffer: ArrayBuffer,
  pageIndex: number
): Promise<ArrayBuffer> {
  const pdfDoc = await PDFDocument.load(buffer.slice(0), { ignoreEncryption: true });
  if (pdfDoc.getPageCount() <= 1) {
    throw new Error('لا يمكن حذف الصفحة الوحيدة في المستند');
  }
  pdfDoc.removePage(pageIndex);
  const saved = await pdfDoc.save();
  return saved.buffer.slice(saved.byteOffset, saved.byteOffset + saved.byteLength) as ArrayBuffer;
}

export async function splitPdfPages(
  buffer: ArrayBuffer,
  startOneBased: number,
  endOneBased: number
): Promise<ArrayBuffer> {
  const src = await PDFDocument.load(buffer.slice(0), { ignoreEncryption: true });
  const total = src.getPageCount();
  const start = Math.max(0, Math.min(total - 1, startOneBased - 1));
  const end = Math.max(start, Math.min(total - 1, endOneBased - 1));
  const indices: number[] = [];
  for (let i = start; i <= end; i++) indices.push(i);

  const out = await PDFDocument.create();
  const copied = await out.copyPages(src, indices);
  copied.forEach((p) => out.addPage(p));
  const saved = await out.save();
  return saved.buffer.slice(saved.byteOffset, saved.byteOffset + saved.byteLength) as ArrayBuffer;
}

export async function mergePdfBuffers(buffers: ArrayBuffer[]): Promise<ArrayBuffer> {
  const merged = await PDFDocument.create();
  for (const buf of buffers) {
    const src = await PDFDocument.load(buf.slice(0), { ignoreEncryption: true });
    const indices = src.getPageIndices();
    const copied = await merged.copyPages(src, indices);
    copied.forEach((p) => merged.addPage(p));
  }
  const saved = await merged.save();
  return saved.buffer.slice(saved.byteOffset, saved.byteOffset + saved.byteLength) as ArrayBuffer;
}

export async function imagesToPdfBuffer(imageDataUrls: string[]): Promise<ArrayBuffer> {
  const pdfDoc = await PDFDocument.create();
  for (const dataUrl of imageDataUrls) {
    const img = await new Promise<HTMLImageElement>((resolve, reject) => {
      const el = new Image();
      el.onload = () => resolve(el);
      el.onerror = reject;
      el.src = dataUrl;
    });

    const isPng = /^data:image\/png/i.test(dataUrl);
    const canvas = document.createElement('canvas');
    canvas.width = img.naturalWidth || 1600;
    canvas.height = img.naturalHeight || 2260;
    const ctx = canvas.getContext('2d')!;
    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    ctx.drawImage(img, 0, 0);

    const outUrl = isPng
      ? canvas.toDataURL('image/png')
      : canvas.toDataURL('image/jpeg', 0.96);
    const bytes = await (await fetch(outUrl)).arrayBuffer();
    const embedded = isPng ? await pdfDoc.embedPng(bytes) : await pdfDoc.embedJpg(bytes);

    // Fit cleanly onto A4 portrait or landscape based on aspect ratio
    const isLandscape = canvas.width > canvas.height;
    const pageW = isLandscape ? 841.89 : 595.28;
    const pageH = isLandscape ? 595.28 : 841.89;
    const page = pdfDoc.addPage([pageW, pageH]);

    const ratio = Math.min(pageW / canvas.width, pageH / canvas.height);
    const drawW = canvas.width * ratio;
    const drawH = canvas.height * ratio;
    page.drawImage(embedded, {
      x: (pageW - drawW) / 2,
      y: (pageH - drawH) / 2,
      width: drawW,
      height: drawH,
    });
  }
  const saved = await pdfDoc.save();
  return saved.buffer.slice(saved.byteOffset, saved.byteOffset + saved.byteLength) as ArrayBuffer;
}

function renderAnnotationToPng(ann: PlacedAnnotation, targetPxW: number, targetPxH: number): string {
  const scale = 2;
  const w = Math.max(40, Math.round(targetPxW * scale));
  const h = Math.max(24, Math.round(targetPxH * scale));
  const canvas = document.createElement('canvas');
  canvas.width = w;
  canvas.height = h;
  const ctx = canvas.getContext('2d')!;
  ctx.clearRect(0, 0, w, h);

  if (ann.type === 'text' || ann.type === 'date') {
    const label = ann.text || '';
    const hasArabic = /[\u0600-\u06FF]/.test(label);
    const fontPx = Math.max(20, Math.round((ann.fontSize || 18) * scale * 1.15));
    ctx.fillStyle = ann.color || '#0F172A';
    ctx.font = `bold ${fontPx}px Cairo, system-ui, sans-serif`;
    ctx.textBaseline = 'middle';
    ctx.textAlign = hasArabic ? 'right' : 'left';
    ctx.direction = hasArabic ? 'rtl' : 'ltr';
    const xPos = hasArabic ? w - 12 : 12;
    ctx.fillText(label, xPos, h / 2, w - 24);
  } else if (ann.type === 'check') {
    ctx.strokeStyle = ann.color || '#15803D';
    ctx.lineWidth = Math.max(6, Math.min(w, h) * 0.14);
    ctx.lineCap = 'round';
    ctx.lineJoin = 'round';
    ctx.beginPath();
    ctx.moveTo(w * 0.18, h * 0.54);
    ctx.lineTo(w * 0.42, h * 0.78);
    ctx.lineTo(w * 0.84, h * 0.24);
    ctx.stroke();
  }

  return canvas.toDataURL('image/png');
}

function hexToRgbTuple(hex?: string): { r: number; g: number; b: number } {
  const clean = (hex || '#FACC15').replace('#', '');
  if (clean.length !== 6) return { r: 0.98, g: 0.8, b: 0.08 };
  const n = parseInt(clean, 16);
  return {
    r: ((n >> 16) & 255) / 255,
    g: ((n >> 8) & 255) / 255,
    b: (n & 255) / 255,
  };
}

export async function flattenAnnotationsToPdf(
  buffer: ArrayBuffer,
  annotations: PlacedAnnotation[]
): Promise<ArrayBuffer> {
  const pdfDoc = await PDFDocument.load(buffer.slice(0), { ignoreEncryption: true });
  const pages = pdfDoc.getPages();

  for (const ann of annotations) {
    const page = pages[ann.pageIndex];
    if (!page) continue;
    const { width: pageW, height: pageH } = page.getSize();

    if (ann.type === 'highlight') {
      const c = hexToRgbTuple(ann.color || '#FDE047');
      const rectW = ann.width * pageW;
      const rectH = ann.height * pageH;
      const rectX = ann.x * pageW;
      const rectY = pageH - (ann.y * pageH + rectH);
      page.drawRectangle({
        x: rectX,
        y: rectY,
        width: rectW,
        height: rectH,
        color: rgb(c.r, c.g, c.b),
        opacity: 0.36,
      });
      continue;
    }

    if (ann.type === 'draw' && ann.points && ann.points.length > 1) {
      const c = hexToRgbTuple(ann.color || '#1D4ED8');
      const thick = ann.strokeWidth || 2.5;
      for (let i = 1; i < ann.points.length; i++) {
        const p0 = ann.points[i - 1];
        const p1 = ann.points[i];
        page.drawLine({
          start: { x: p0.x * pageW, y: pageH - p0.y * pageH },
          end: { x: p1.x * pageW, y: pageH - p1.y * pageH },
          thickness: thick,
          color: rgb(c.r, c.g, c.b),
        });
      }
      continue;
    }

    const boxW = ann.width * pageW;
    const boxH = ann.height * pageH;
    const boxX = ann.x * pageW;
    const boxY = pageH - (ann.y * pageH + boxH);

    let pngUrl = ann.imageDataUrl;
    if (!pngUrl && (ann.type === 'text' || ann.type === 'date' || ann.type === 'check')) {
      pngUrl = renderAnnotationToPng(ann, boxW, boxH);
    }

    if (pngUrl) {
      const imgBytes = await (await fetch(pngUrl)).arrayBuffer();
      const embedded = await pdfDoc.embedPng(imgBytes);
      const rot = ann.rotation ? -ann.rotation : 0;
      const opacity = ann.opacity !== undefined ? Math.max(0.1, Math.min(1, ann.opacity)) : 1;
      if (rot !== 0) {
        const rad = (rot * Math.PI) / 180;
        const cx = boxX + boxW / 2;
        const cy = boxY + boxH / 2;
        const dx = (-boxW / 2) * Math.cos(rad) - (-boxH / 2) * Math.sin(rad);
        const dy = (-boxW / 2) * Math.sin(rad) + (-boxH / 2) * Math.cos(rad);
        page.drawImage(embedded, {
          x: cx + dx,
          y: cy + dy,
          width: boxW,
          height: boxH,
          rotate: degrees(rot),
          opacity,
        });
      } else {
        page.drawImage(embedded, {
          x: boxX,
          y: boxY,
          width: boxW,
          height: boxH,
          opacity,
        });
      }
    }
  }

  const saved = await pdfDoc.save();
  return saved.buffer.slice(saved.byteOffset, saved.byteOffset + saved.byteLength) as ArrayBuffer;
}
