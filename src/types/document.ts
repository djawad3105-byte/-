export type DocumentFormat = 'pdf' | 'docx' | 'doc' | 'rtf' | 'txt' | 'html';

export type DocumentFilter = 'all' | 'pdf' | 'word' | 'scanned';

export interface ConverterShortcutPreset {
  id: number;
  mode: 'docs' | 'pdf2img' | 'img2pdf';
  preferredSourceFormat?: DocumentFormat | 'word';
  targetFormat?: DocumentFormat;
}

export type AppTab = 'files' | 'scanner' | 'editor' | 'converter';

export interface StoredDocument {
  id: string;
  name: string;
  format: DocumentFormat;
  size: number;
  createdAt: number;
  updatedAt: number;
  isScanned?: boolean;
  signed?: boolean;
  pageCount?: number;
  binaryData: ArrayBuffer;
  originalBinaryData?: ArrayBuffer;
  templateDocxData?: ArrayBuffer;
  htmlContent?: string;
  plainText?: string;
  annotations?: PlacedAnnotation[];
}

export interface SavedSignature {
  id: string;
  name: string;
  kind: 'signature' | 'stamp';
  dataUrl: string;
  createdAt: number;
}

export type ScanFilter = 'original' | 'auto_lighten' | 'magic' | 'bw' | 'grayscale';

export interface ScanAdjustments {
  brightness: number; // -50..50
  contrast: number;   // -50..50
  sharpness: number;  // 0..100
}

export interface Point2D {
  x: number; // normalized 0..1
  y: number; // normalized 0..1
}

export interface ScannedPage {
  id: string;
  originalDataUrl: string;
  croppedDataUrl: string;
  filteredDataUrl: string;
  filter: ScanFilter;
  adjustments: ScanAdjustments;
  rotation: number; // 0 | 90 | 180 | 270
  corners: [Point2D, Point2D, Point2D, Point2D]; // TL, TR, BR, BL
  width: number;
  height: number;
}

export type AnnotationTool = 'select' | 'text' | 'highlight' | 'draw' | 'date' | 'check' | 'signature';

export interface PlacedAnnotation {
  id: string;
  pageIndex: number; // 0-based
  type: 'text' | 'highlight' | 'draw' | 'date' | 'check' | 'signature';
  x: number; // normalized 0..1
  y: number; // normalized 0..1
  width: number; // normalized 0..1
  height: number; // normalized 0..1
  rotation?: number; // degrees
  opacity?: number; // 0.1..1
  color?: string;
  text?: string;
  fontSize?: number;
  imageDataUrl?: string;
  points?: Array<{ x: number; y: number }>; // normalized to page for freehand
  strokeWidth?: number;
}
