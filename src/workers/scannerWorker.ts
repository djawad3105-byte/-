import { Point2D, ScanAdjustments, ScanFilter } from '../types/document';
import {
  detectDocumentCornersFromRgba,
  enhanceDocumentRgba,
  warpPerspectiveRgba,
} from '../utils/scannerCv';

export type WorkerRequest =
  | {
      id: number;
      type: 'detect';
      buffer: ArrayBuffer;
      width: number;
      height: number;
    }
  | {
      id: number;
      type: 'warp';
      buffer: ArrayBuffer;
      srcW: number;
      srcH: number;
      absCorners: [Point2D, Point2D, Point2D, Point2D];
      dstW: number;
      dstH: number;
    }
  | {
      id: number;
      type: 'enhance';
      buffer: ArrayBuffer;
      width: number;
      height: number;
      filter: ScanFilter;
      adjustments: ScanAdjustments;
    };

export type WorkerResponse =
  | {
      id: number;
      ok: true;
      type: 'detect';
      corners: [Point2D, Point2D, Point2D, Point2D];
      confidence: number;
      detected: boolean;
    }
  | {
      id: number;
      ok: true;
      type: 'pixels';
      buffer: ArrayBuffer;
      width: number;
      height: number;
    }
  | {
      id: number;
      ok: false;
      error: string;
    };

self.onmessage = (e: MessageEvent<WorkerRequest>) => {
  const msg = e.data;
  try {
    if (msg.type === 'detect') {
      const rgba = new Uint8ClampedArray(msg.buffer);
      const res = detectDocumentCornersFromRgba(rgba, msg.width, msg.height);
      const reply: WorkerResponse = {
        id: msg.id,
        ok: true,
        type: 'detect',
        corners: res.corners,
        confidence: res.confidence,
        detected: res.detected,
      };
      self.postMessage(reply);
      return;
    }

    if (msg.type === 'warp') {
      const rgba = new Uint8ClampedArray(msg.buffer);
      const out = warpPerspectiveRgba(
        rgba,
        msg.srcW,
        msg.srcH,
        msg.absCorners,
        msg.dstW,
        msg.dstH
      );
      const buf = out.buffer as ArrayBuffer;
      const reply: WorkerResponse = {
        id: msg.id,
        ok: true,
        type: 'pixels',
        buffer: buf,
        width: msg.dstW,
        height: msg.dstH,
      };
      (self as unknown as { postMessage: (m: unknown, transfer: Transferable[]) => void }).postMessage(
        reply,
        [buf]
      );
      return;
    }

    if (msg.type === 'enhance') {
      const rgba = new Uint8ClampedArray(msg.buffer);
      const out = enhanceDocumentRgba(
        rgba,
        msg.width,
        msg.height,
        msg.filter,
        msg.adjustments
      );
      const buf = out.buffer as ArrayBuffer;
      const reply: WorkerResponse = {
        id: msg.id,
        ok: true,
        type: 'pixels',
        buffer: buf,
        width: msg.width,
        height: msg.height,
      };
      (self as unknown as { postMessage: (m: unknown, transfer: Transferable[]) => void }).postMessage(
        reply,
        [buf]
      );
    }
  } catch (err) {
    const reply: WorkerResponse = {
      id: msg.id,
      ok: false,
      error: err instanceof Error ? err.message : 'Worker processing error',
    };
    self.postMessage(reply);
  }
};
