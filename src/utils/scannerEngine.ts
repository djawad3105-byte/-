import { Point2D, ScanAdjustments, ScanFilter } from '../types/document';
import {
  DEFAULT_SCAN_ADJUSTMENTS,
  DetectionResult,
  detectDocumentCornersFromRgba,
  enhanceDocumentRgba,
  warpPerspectiveRgba,
} from './scannerCv';
import type { WorkerRequest, WorkerResponse } from '../workers/scannerWorker';

export { DEFAULT_SCAN_ADJUSTMENTS };
export type { DetectionResult };

function loadImage(src: string): Promise<HTMLImageElement> {
  return new Promise((resolve, reject) => {
    const img = new Image();
    img.onload = () => resolve(img);
    img.onerror = reject;
    img.src = src;
  });
}

let workerInstance: Worker | null = null;
let workerFailed = false;
let reqCounter = 1;
const pendingRequests = new Map<
  number,
  { resolve: (val: WorkerResponse) => void; reject: (err: unknown) => void }
>();

function getWorker(): Worker | null {
  if (workerFailed || typeof Worker === 'undefined') return null;
  if (workerInstance) return workerInstance;
  try {
    workerInstance = new Worker(new URL('../workers/scannerWorker.ts', import.meta.url), {
      type: 'module',
    });
    workerInstance.onmessage = (ev: MessageEvent<WorkerResponse>) => {
      const handler = pendingRequests.get(ev.data.id);
      if (handler) {
        pendingRequests.delete(ev.data.id);
        handler.resolve(ev.data);
      }
    };
    workerInstance.onerror = () => {
      workerFailed = true;
      for (const [, handler] of pendingRequests) {
        handler.reject(new Error('Worker failed'));
      }
      pendingRequests.clear();
      workerInstance = null;
    };
    return workerInstance;
  } catch {
    workerFailed = true;
    return null;
  }
}

function callWorker(req: WorkerRequest, transfer: Transferable[]): Promise<WorkerResponse> {
  const w = getWorker();
  if (!w) return Promise.reject(new Error('No worker'));
  return new Promise((resolve, reject) => {
    pendingRequests.set(req.id, { resolve, reject });
    w.postMessage(req, transfer);
  });
}

/**
 * Automatically detects the 4 paper corners [TL, TR, BR, BL] (normalized 0..1) from an image URL.
 */
export async function autoDetectDocumentCorners(imageDataUrl: string): Promise<DetectionResult> {
  const img = await loadImage(imageDataUrl);
  const maxDim = 420;
  const scale = Math.min(1, maxDim / Math.max(img.naturalWidth, img.naturalHeight));
  const w = Math.max(48, Math.round(img.naturalWidth * scale));
  const h = Math.max(48, Math.round(img.naturalHeight * scale));

  const canvas = document.createElement('canvas');
  canvas.width = w;
  canvas.height = h;
  const ctx = canvas.getContext('2d')!;
  ctx.drawImage(img, 0, 0, w, h);
  const imgData = ctx.getImageData(0, 0, w, h);

  try {
    const id = reqCounter++;
    const bufCopy = imgData.data.slice().buffer;
    const res = await callWorker(
      { id, type: 'detect', buffer: bufCopy, width: w, height: h },
      [bufCopy]
    );
    if (res.ok && res.type === 'detect') {
      return {
        corners: res.corners,
        confidence: res.confidence,
        detected: res.detected,
      };
    }
  } catch {
    // Fallback to main thread below
  }

  return detectDocumentCornersFromRgba(imgData.data, w, h);
}

/**
 * Analyzes a live <video> camera frame at low resolution for real-time alignment feedback.
 */
let liveScratchCanvas: HTMLCanvasElement | null = null;
export async function analyzeLiveVideoFrame(video: HTMLVideoElement): Promise<DetectionResult | null> {
  const vw = video.videoWidth;
  const vh = video.videoHeight;
  if (!vw || !vh) return null;

  const maxDim = 240;
  const scale = Math.min(1, maxDim / Math.max(vw, vh));
  const w = Math.max(48, Math.round(vw * scale));
  const h = Math.max(48, Math.round(vh * scale));

  if (!liveScratchCanvas) {
    liveScratchCanvas = document.createElement('canvas');
  }
  liveScratchCanvas.width = w;
  liveScratchCanvas.height = h;
  const ctx = liveScratchCanvas.getContext('2d', { willReadFrequently: true });
  if (!ctx) return null;

  ctx.drawImage(video, 0, 0, w, h);
  const imgData = ctx.getImageData(0, 0, w, h);

  try {
    const id = reqCounter++;
    const bufCopy = imgData.data.slice().buffer;
    const res = await callWorker(
      { id, type: 'detect', buffer: bufCopy, width: w, height: h },
      [bufCopy]
    );
    if (res.ok && res.type === 'detect') {
      return {
        corners: res.corners,
        confidence: res.confidence,
        detected: res.detected,
      };
    }
  } catch {
    // Main thread fallback
  }
  return detectDocumentCornersFromRgba(imgData.data, w, h);
}

/**
 * Performs true 4-point 3x3 homography perspective correction and optional 90-deg rotation.
 */
export async function applyPerspectiveCrop(
  imageDataUrl: string,
  corners: [Point2D, Point2D, Point2D, Point2D],
  rotationDeg = 0
): Promise<{ dataUrl: string; width: number; height: number }> {
  const img = await loadImage(imageDataUrl);
  const srcW = img.naturalWidth;
  const srcH = img.naturalHeight;

  const srcCanvas = document.createElement('canvas');
  srcCanvas.width = srcW;
  srcCanvas.height = srcH;
  const sCtx = srcCanvas.getContext('2d')!;
  sCtx.drawImage(img, 0, 0);
  const srcData = sCtx.getImageData(0, 0, srcW, srcH);

  const absCorners: [Point2D, Point2D, Point2D, Point2D] = [
    { x: corners[0].x * srcW, y: corners[0].y * srcH },
    { x: corners[1].x * srcW, y: corners[1].y * srcH },
    { x: corners[2].x * srcW, y: corners[2].y * srcH },
    { x: corners[3].x * srcW, y: corners[3].y * srcH },
  ];

  const topW = Math.hypot(absCorners[1].x - absCorners[0].x, absCorners[1].y - absCorners[0].y);
  const botW = Math.hypot(absCorners[2].x - absCorners[3].x, absCorners[2].y - absCorners[3].y);
  const leftH = Math.hypot(absCorners[3].x - absCorners[0].x, absCorners[3].y - absCorners[0].y);
  const rightH = Math.hypot(absCorners[2].x - absCorners[1].x, absCorners[2].y - absCorners[1].y);

  let dstW = Math.max(240, Math.round(Math.max(topW, botW)));
  let dstH = Math.max(240, Math.round(Math.max(leftH, rightH)));

  // Preserve high pixel resolution up to 2400px on long edge without clipping fine text
  const maxDim = 2400;
  if (Math.max(dstW, dstH) > maxDim) {
    const scale = maxDim / Math.max(dstW, dstH);
    dstW = Math.round(dstW * scale);
    dstH = Math.round(dstH * scale);
  }

  let warpedPix: Uint8ClampedArray;
  try {
    const id = reqCounter++;
    const bufCopy = srcData.data.slice().buffer;
    const res = await callWorker(
      { id, type: 'warp', buffer: bufCopy, srcW, srcH, absCorners, dstW, dstH },
      [bufCopy]
    );
    if (res.ok && res.type === 'pixels') {
      warpedPix = new Uint8ClampedArray(res.buffer);
    } else {
      warpedPix = warpPerspectiveRgba(srcData.data, srcW, srcH, absCorners, dstW, dstH);
    }
  } catch {
    warpedPix = warpPerspectiveRgba(srcData.data, srcW, srcH, absCorners, dstW, dstH);
  }

  const dstCanvas = document.createElement('canvas');
  dstCanvas.width = dstW;
  dstCanvas.height = dstH;
  const dCtx = dstCanvas.getContext('2d')!;
  const dstImg = dCtx.createImageData(dstW, dstH);
  dstImg.data.set(warpedPix);
  dCtx.putImageData(dstImg, 0, 0);

  const normalizedRot = ((rotationDeg % 360) + 360) % 360;
  if (normalizedRot === 0) {
    return {
      dataUrl: dstCanvas.toDataURL('image/png'),
      width: dstW,
      height: dstH,
    };
  }

  const swapAxes = normalizedRot === 90 || normalizedRot === 270;
  const rotCanvas = document.createElement('canvas');
  rotCanvas.width = swapAxes ? dstH : dstW;
  rotCanvas.height = swapAxes ? dstW : dstH;
  const rCtx = rotCanvas.getContext('2d')!;
  rCtx.translate(rotCanvas.width / 2, rotCanvas.height / 2);
  rCtx.rotate((normalizedRot * Math.PI) / 180);
  rCtx.drawImage(dstCanvas, -dstW / 2, -dstH / 2);

  return {
    dataUrl: rotCanvas.toDataURL('image/png'),
    width: rotCanvas.width,
    height: rotCanvas.height,
  };
}

/**
 * Rotates an already cropped image cleanly by 90° left or right without compression loss.
 */
export async function rotateImageDataUrl90(
  dataUrl: string,
  deltaDeg: -90 | 90
): Promise<{ dataUrl: string; width: number; height: number }> {
  const img = await loadImage(dataUrl);
  const w = img.naturalWidth;
  const h = img.naturalHeight;
  const canvas = document.createElement('canvas');
  canvas.width = h;
  canvas.height = w;
  const ctx = canvas.getContext('2d')!;
  ctx.translate(canvas.width / 2, canvas.height / 2);
  ctx.rotate((deltaDeg * Math.PI) / 180);
  ctx.drawImage(img, -w / 2, -h / 2);
  return {
    dataUrl: canvas.toDataURL('image/png'),
    width: canvas.width,
    height: canvas.height,
  };
}

/**
 * Applies one of the 5 document enhancement presets + manual brightness, contrast, sharpness.
 */
export async function applyScanFilter(
  croppedDataUrl: string,
  filter: ScanFilter,
  adjustments: ScanAdjustments = DEFAULT_SCAN_ADJUSTMENTS
): Promise<string> {
  const hasManualAdjust =
    adjustments.brightness !== 0 || adjustments.contrast !== 0 || adjustments.sharpness > 0;
  if (filter === 'original' && !hasManualAdjust) return croppedDataUrl;

  const img = await loadImage(croppedDataUrl);
  const w = img.naturalWidth;
  const h = img.naturalHeight;
  const canvas = document.createElement('canvas');
  canvas.width = w;
  canvas.height = h;
  const ctx = canvas.getContext('2d')!;
  ctx.drawImage(img, 0, 0);

  const imgData = ctx.getImageData(0, 0, w, h);
  let enhancedPix: Uint8ClampedArray;

  try {
    const id = reqCounter++;
    const bufCopy = imgData.data.slice().buffer;
    const res = await callWorker(
      { id, type: 'enhance', buffer: bufCopy, width: w, height: h, filter, adjustments },
      [bufCopy]
    );
    if (res.ok && res.type === 'pixels') {
      enhancedPix = new Uint8ClampedArray(res.buffer);
    } else {
      enhancedPix = enhanceDocumentRgba(imgData.data, w, h, filter, adjustments);
    }
  } catch {
    enhancedPix = enhanceDocumentRgba(imgData.data, w, h, filter, adjustments);
  }

  const outImg = ctx.createImageData(w, h);
  outImg.data.set(enhancedPix);
  ctx.putImageData(outImg, 0, 0);
  return canvas.toDataURL('image/png');
}

export async function exportImageDataUrlAsBuffer(
  dataUrl: string,
  format: 'png' | 'jpg'
): Promise<{ buffer: ArrayBuffer; mimeType: string }> {
  const img = await loadImage(dataUrl);
  const canvas = document.createElement('canvas');
  canvas.width = img.naturalWidth;
  canvas.height = img.naturalHeight;
  const ctx = canvas.getContext('2d')!;
  if (format === 'jpg') {
    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(0, 0, canvas.width, canvas.height);
  }
  ctx.drawImage(img, 0, 0);
  const mimeType = format === 'png' ? 'image/png' : 'image/jpeg';
  const outUrl =
    format === 'png' ? canvas.toDataURL('image/png') : canvas.toDataURL('image/jpeg', 0.97);
  const buffer = await (await fetch(outUrl)).arrayBuffer();
  return { buffer, mimeType };
}

export async function removeLightBackground(
  imageDataUrl: string,
  threshold = 215
): Promise<string> {
  const img = await loadImage(imageDataUrl);
  const maxDim = 700;
  const scale = Math.min(1, maxDim / Math.max(img.naturalWidth, img.naturalHeight));
  const w = Math.max(1, Math.round(img.naturalWidth * scale));
  const h = Math.max(1, Math.round(img.naturalHeight * scale));

  const canvas = document.createElement('canvas');
  canvas.width = w;
  canvas.height = h;
  const ctx = canvas.getContext('2d')!;
  ctx.drawImage(img, 0, 0, w, h);

  const imgData = ctx.getImageData(0, 0, w, h);
  const d = imgData.data;

  for (let i = 0; i < d.length; i += 4) {
    const r = d[i];
    const g = d[i + 1];
    const b = d[i + 2];
    const lum = 0.299 * r + 0.587 * g + 0.114 * b;
    if (lum >= threshold) {
      d[i + 3] = 0;
    } else if (lum >= threshold - 35) {
      const ratio = (threshold - lum) / 35;
      d[i + 3] = Math.round(d[i + 3] * ratio);
    }
  }

  ctx.putImageData(imgData, 0, 0);
  return canvas.toDataURL('image/png');
}

export function createSimulatedCameraCapture(): string {
  // High-resolution 1500x2000 realistic skewed paper sheet with fine table grid, numerals, shadows, and stamp
  const canvas = document.createElement('canvas');
  canvas.width = 1500;
  canvas.height = 2000;
  const ctx = canvas.getContext('2d')!;

  const grad = ctx.createLinearGradient(0, 0, 1500, 2000);
  grad.addColorStop(0, '#334155');
  grad.addColorStop(1, '#1E293B');
  ctx.fillStyle = grad;
  ctx.fillRect(0, 0, 1500, 2000);

  // Skewed outer physical sheet
  ctx.save();
  ctx.fillStyle = '#F8FAFC';
  ctx.shadowColor = 'rgba(0,0,0,0.48)';
  ctx.shadowBlur = 32;
  ctx.beginPath();
  ctx.moveTo(175, 195);
  ctx.lineTo(1345, 265);
  ctx.lineTo(1290, 1785);
  ctx.lineTo(135, 1700);
  ctx.closePath();
  ctx.fill();
  ctx.restore();

  // Uneven corner shadow inside sheet
  ctx.save();
  ctx.beginPath();
  ctx.moveTo(175, 195);
  ctx.lineTo(1345, 265);
  ctx.lineTo(1290, 1785);
  ctx.lineTo(135, 1700);
  ctx.closePath();
  ctx.clip();
  const shadowGrad = ctx.createLinearGradient(135, 1700, 1345, 265);
  shadowGrad.addColorStop(0, 'rgba(100, 116, 139, 0.24)');
  shadowGrad.addColorStop(0.55, 'rgba(248, 250, 252, 0)');
  shadowGrad.addColorStop(1, 'rgba(254, 243, 199, 0.16)');
  ctx.fillStyle = shadowGrad;
  ctx.fillRect(100, 160, 1300, 1700);
  ctx.restore();

  // Document text & structured table grid inside sheet
  ctx.save();
  ctx.translate(740, 980);
  ctx.rotate(0.028);
  ctx.translate(-740, -980);

  ctx.fillStyle = '#0F172A';
  ctx.textAlign = 'right';
  ctx.direction = 'rtl';
  ctx.font = 'bold 46px Cairo, Arial, sans-serif';
  ctx.fillText('كشف استلام ومطابقة الفواتير والمستندات', 1225, 390);

  ctx.fillStyle = '#1D4ED8';
  ctx.fillRect(260, 425, 965, 5);

  ctx.fillStyle = '#334155';
  ctx.font = '28px Cairo, Arial, sans-serif';
  ctx.fillText('التاريخ: 08-12-2026   |   رقم المرجع: 2026-INV-4098', 1225, 495);

  // Inner Table (tests that outer sheet detector frames paper border, NOT this inner table!)
  const tableX = 275;
  const tableY = 560;
  const tableW = 940;
  const rowH = 92;
  ctx.strokeStyle = '#334155';
  ctx.lineWidth = 3;
  ctx.strokeRect(tableX, tableY, tableW, rowH * 5);

  for (let r = 1; r < 5; r++) {
    ctx.beginPath();
    ctx.moveTo(tableX, tableY + r * rowH);
    ctx.lineTo(tableX + tableW, tableY + r * rowH);
    ctx.stroke();
  }
  const colSplits = [tableX + 210, tableX + 430, tableX + 820];
  for (const cx of colSplits) {
    ctx.beginPath();
    ctx.moveTo(cx, tableY);
    ctx.lineTo(cx, tableY + rowH * 5);
    ctx.stroke();
  }

  const rows = [
    ['الإجمالي', 'الكمية', 'الوصف التفصيلي للبند', '#'],
    ['1,450.00', '10', 'ملفات أرشفة قياسية معتمَدة', '1'],
    ['2,820.50', '25', 'طباعة مستندات رسمية عالية الدقة', '2'],
    ['960.00', '4', 'أختام إدارية وحافظات حماية', '3'],
    ['5,230.50', '39', 'المجموع الكلي المطابق للأصل', '—'],
  ];

  rows.forEach((cols, rIdx) => {
    const yText = tableY + rIdx * rowH + 56;
    ctx.fillStyle = rIdx === 0 ? '#0F172A' : '#1E293B';
    ctx.font = rIdx === 0 || rIdx === 4 ? 'bold 24px Cairo, Arial, sans-serif' : '22px Cairo, Arial, sans-serif';
    ctx.textAlign = 'center';
    ctx.fillText(cols[0], tableX + 105, yText);
    ctx.fillText(cols[1], tableX + 320, yText);
    ctx.fillText(cols[3], tableX + 880, yText);
    ctx.textAlign = 'right';
    ctx.fillText(cols[2], tableX + 800, yText);
  });

  // Official stamp
  ctx.strokeStyle = '#DC2626';
  ctx.lineWidth = 5;
  ctx.strokeRect(295, 1140, 310, 145);
  ctx.fillStyle = '#DC2626';
  ctx.textAlign = 'center';
  ctx.font = 'bold 30px Cairo, Arial, sans-serif';
  ctx.fillText('معتمد ومطابق', 450, 1222);

  ctx.restore();
  return canvas.toDataURL('image/jpeg', 0.95);
}
