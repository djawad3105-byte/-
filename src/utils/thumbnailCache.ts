import * as pdfjsLib from 'pdfjs-dist';
import pdfWorkerUrl from 'pdfjs-dist/build/pdf.worker.min.mjs?url';
import { StoredDocument } from '../types/document';

pdfjsLib.GlobalWorkerOptions.workerSrc = pdfWorkerUrl;

const thumbnailCache = new Map<string, string>();
const inflightRequests = new Map<string, Promise<string>>();

function stripHtmlTags(html: string): string {
  return html
    .replace(/<style[\s\S]*?<\/style>/gi, ' ')
    .replace(/<script[\s\S]*?<\/script>/gi, ' ')
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/<\/(p|div|li|h[1-6]|tr)>/gi, '\n')
    .replace(/<[^>]+>/g, ' ')
    .replace(/&nbsp;/gi, ' ')
    .replace(/&amp;/gi, '&')
    .replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>')
    .replace(/[ \t]+/g, ' ')
    .trim();
}

function hasArabicChars(text: string): boolean {
  return /[\u0600-\u06FF]/.test(text);
}

async function renderPdfFirstPageThumbnail(buffer: ArrayBuffer): Promise<string> {
  const safeCopy = new Uint8Array(buffer.slice(0));
  const pdf = await pdfjsLib.getDocument({ data: safeCopy }).promise;
  const page = await pdf.getPage(1);
  const baseViewport = page.getViewport({ scale: 1 });
  const targetWidth = 340;
  const scale = Math.max(0.25, Math.min(1.2, targetWidth / Math.max(1, baseViewport.width)));
  const viewport = page.getViewport({ scale });

  const canvas = document.createElement('canvas');
  canvas.width = Math.max(1, Math.floor(viewport.width));
  canvas.height = Math.max(1, Math.floor(viewport.height));
  const ctx = canvas.getContext('2d')!;
  ctx.fillStyle = '#FFFFFF';
  ctx.fillRect(0, 0, canvas.width, canvas.height);

  await page.render({ canvasContext: ctx, viewport, canvas }).promise;
  return canvas.toDataURL('image/jpeg', 0.84);
}

function renderPaperTextThumbnail(doc: StoredDocument): string {
  const canvas = document.createElement('canvas');
  canvas.width = 320;
  canvas.height = 440;
  const ctx = canvas.getContext('2d')!;

  // Clean crisp A4 paper background
  ctx.fillStyle = '#FFFFFF';
  ctx.fillRect(0, 0, canvas.width, canvas.height);

  // Subtle top accent bar matching document type
  const isWord = doc.format === 'docx' || doc.format === 'doc';
  ctx.fillStyle = isWord ? '#0ea5e9' : doc.format === 'rtf' ? '#8b5cf6' : '#64748b';
  ctx.fillRect(0, 0, canvas.width, 6);

  const rawText = doc.plainText || (doc.htmlContent ? stripHtmlTags(doc.htmlContent) : '');
  const cleanTitle = doc.name.replace(/\.[^.]+$/, '');
  const lines = rawText
    .split(/\r?\n/)
    .map((l) => l.trim())
    .filter(Boolean);

  const displayLines = lines.length > 0 ? lines : [cleanTitle];
  const isRtl = hasArabicChars(displayLines.slice(0, 4).join(' ') + ' ' + cleanTitle);

  ctx.direction = isRtl ? 'rtl' : 'ltr';
  ctx.textAlign = isRtl ? 'right' : 'left';
  const startX = isRtl ? canvas.width - 26 : 26;
  const maxWidth = canvas.width - 52;

  let y = 44;

  // Document heading line
  ctx.fillStyle = '#0f172a';
  ctx.font = 'bold 16px "Cairo", system-ui, sans-serif';
  const headingText = displayLines[0] || cleanTitle;
  ctx.fillText(headingText.slice(0, 38), startX, y, maxWidth);
  y += 14;

  // Thin editorial divider
  ctx.fillStyle = '#e2e8f0';
  ctx.fillRect(26, y, maxWidth, 1.5);
  y += 22;

  // Body lines wrapped nicely
  ctx.fillStyle = '#334155';
  ctx.font = '12px "Cairo", system-ui, sans-serif';

  const bodySource = displayLines.length > 1 ? displayLines.slice(1) : [cleanTitle];
  for (const para of bodySource) {
    const words = para.split(/\s+/);
    let current = '';
    for (const word of words) {
      const candidate = current ? `${current} ${word}` : word;
      if (ctx.measureText(candidate).width > maxWidth && current) {
        ctx.fillText(current, startX, y);
        y += 20;
        current = word;
        if (y > canvas.height - 64) break;
      } else {
        current = candidate;
      }
    }
    if (y > canvas.height - 64) break;
    if (current) {
      ctx.fillText(current, startX, y);
      y += 23;
    }
    if (y > canvas.height - 64) break;
  }

  // Fill remaining paper texture subtly if short document
  if (y < 230) {
    ctx.fillStyle = '#f1f5f9';
    for (let row = y + 10; row < 320; row += 22) {
      const barWidth = row % 44 === 0 ? maxWidth * 0.65 : maxWidth;
      const barX = isRtl ? canvas.width - 26 - barWidth : 26;
      ctx.fillRect(barX, row, barWidth, 7);
    }
  }

  // Signature stamp indicator if signed
  if (doc.signed || (doc.annotations && doc.annotations.some((a) => a.type === 'signature'))) {
    ctx.strokeStyle = '#0284c7';
    ctx.lineWidth = 2.2;
    ctx.beginPath();
    const sigX = isRtl ? 46 : canvas.width - 116;
    const sigY = canvas.height - 46;
    ctx.moveTo(sigX, sigY);
    ctx.bezierCurveTo(sigX + 18, sigY - 18, sigX + 32, sigY + 12, sigX + 52, sigY - 8);
    ctx.bezierCurveTo(sigX + 60, sigY - 16, sigX + 68, sigY + 6, sigX + 76, sigY - 4);
    ctx.stroke();
  }

  return canvas.toDataURL('image/jpeg', 0.85);
}

export function getDocumentThumbnailKey(doc: StoredDocument): string {
  return `${doc.id}:${doc.updatedAt}:${doc.signed ? 's' : 'u'}`;
}

async function renderEmbeddedImageThumbnail(dataUrl: string): Promise<string> {
  const img = await new Promise<HTMLImageElement>((resolve, reject) => {
    const el = new Image();
    el.onload = () => resolve(el);
    el.onerror = reject;
    el.src = dataUrl;
  });
  const canvas = document.createElement('canvas');
  canvas.width = 320;
  canvas.height = 440;
  const ctx = canvas.getContext('2d')!;
  ctx.fillStyle = '#FFFFFF';
  ctx.fillRect(0, 0, canvas.width, canvas.height);

  const scale = Math.min(canvas.width / Math.max(1, img.naturalWidth), canvas.height / Math.max(1, img.naturalHeight));
  const dw = img.naturalWidth * scale;
  const dh = img.naturalHeight * scale;
  ctx.drawImage(img, (canvas.width - dw) / 2, (canvas.height - dh) / 2, dw, dh);
  return canvas.toDataURL('image/jpeg', 0.85);
}

export async function getDocumentThumbnail(doc: StoredDocument): Promise<string> {
  const key = getDocumentThumbnailKey(doc);
  const cached = thumbnailCache.get(key);
  if (cached) return cached;

  const existing = inflightRequests.get(key);
  if (existing) return existing;

  const task = (async () => {
    try {
      let url: string;
      const embeddedImgMatch = doc.htmlContent?.match(/<img[^>]+src=["'](data:image\/[^"']+)["']/i);
      if (doc.format === 'pdf' && doc.binaryData && doc.binaryData.byteLength > 0) {
        try {
          url = await renderPdfFirstPageThumbnail(doc.binaryData);
        } catch {
          url = renderPaperTextThumbnail(doc);
        }
      } else if (embeddedImgMatch?.[1]) {
        try {
          url = await renderEmbeddedImageThumbnail(embeddedImgMatch[1]);
        } catch {
          url = renderPaperTextThumbnail(doc);
        }
      } else {
        url = renderPaperTextThumbnail(doc);
      }
      thumbnailCache.set(key, url);
      return url;
    } finally {
      inflightRequests.delete(key);
    }
  })();

  inflightRequests.set(key, task);
  return task;
}
