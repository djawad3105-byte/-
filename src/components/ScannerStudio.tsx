import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  Camera,
  Check,
  ChevronLeft,
  ChevronRight,
  CopyCheck,
  Crop,
  Download,
  Eye,
  FilePlus2,
  FileText,
  ImagePlus,
  Maximize2,
  PenTool,
  RefreshCcw,
  RotateCcw,
  RotateCw,
  ScanLine,
  SlidersHorizontal,
  Sparkles,
  SunMedium,
  Trash2,
  VideoOff,
  Wand2,
} from 'lucide-react';
import {
  Point2D,
  ScanAdjustments,
  ScanFilter,
  ScannedPage,
  StoredDocument,
} from '../types/document';
import {
  DEFAULT_SCAN_ADJUSTMENTS,
  DetectionResult,
  analyzeLiveVideoFrame,
  applyPerspectiveCrop,
  applyScanFilter,
  autoDetectDocumentCorners,
  createSimulatedCameraCapture,
  exportImageDataUrlAsBuffer,
  rotateImageDataUrl90,
} from '../utils/scannerEngine';
import { imagesToPdfBuffer } from '../utils/pdfEngine';
import { htmlToDocxBuffer } from '../utils/wordEngine';
import { shareOrDownloadDocument } from '../utils/fileHelpers';

interface ScannerStudioProps {
  cameraLaunchKey?: number;
  onSaveDocument: (doc: StoredDocument, openInEditor?: boolean) => Promise<void>;
  onNotify: (text: string, tone?: 'success' | 'error' | 'info') => void;
}

type DragTarget =
  | { kind: 'corner'; index: number }
  | {
      kind: 'edge';
      edgeIndex: number;
      startPointer: Point2D;
      startCorners: [Point2D, Point2D, Point2D, Point2D];
    };

const FULL_FRAME_CORNERS: [Point2D, Point2D, Point2D, Point2D] = [
  { x: 0.005, y: 0.005 },
  { x: 0.995, y: 0.005 },
  { x: 0.995, y: 0.995 },
  { x: 0.005, y: 0.995 },
];

const FILTER_PRESETS: Array<{ id: ScanFilter; label: string; hint: string }> = [
  { id: 'auto_lighten', label: 'مستند نظيف', hint: 'إزالة الظلال' },
  { id: 'magic', label: 'تباين واضح', hint: 'نص وخطوط حادة' },
  { id: 'original', label: 'أصلي', hint: 'بدون تعديل' },
  { id: 'grayscale', label: 'تدرج رمادي', hint: 'رمادي ناعم' },
  { id: 'bw', label: 'حبر داكن', hint: 'تباين طباعة' },
];

function clampNorm(v: number): number {
  return Math.max(0, Math.min(1, v));
}

export const ScannerStudio: React.FC<ScannerStudioProps> = ({
  cameraLaunchKey = 0,
  onSaveDocument,
  onNotify,
}) => {
  const [mode, setMode] = useState<'camera' | 'review'>('camera');
  const [cameraError, setCameraError] = useState<string | null>(null);
  const [cameraActive, setCameraActive] = useState(false);
  const [liveDetection, setLiveDetection] = useState<DetectionResult | null>(null);

  const [pages, setPages] = useState<ScannedPage[]>([]);
  const [selectedIndex, setSelectedIndex] = useState(0);
  const [cropEditing, setCropEditing] = useState(false);
  const [draftCorners, setDraftCorners] = useState<[Point2D, Point2D, Point2D, Point2D]>(
    FULL_FRAME_CORNERS
  );
  const [autoDetectedFlag, setAutoDetectedFlag] = useState(false);
  const [dragTarget, setDragTarget] = useState<DragTarget | null>(null);
  const [loupePoint, setLoupePoint] = useState<Point2D | null>(null);
  const [comparingOriginal, setComparingOriginal] = useState(false);
  const [slidersOpen, setSlidersOpen] = useState(true);
  const [busy, setBusy] = useState(false);
  const [busyLabel, setBusyLabel] = useState('جارٍ المعالجة...');
  const [docTitle, setDocTitle] = useState(() => {
    const d = new Date();
    return `مستند ممسوح ${d.getDate()}-${d.getMonth() + 1}-${d.getFullYear()}`;
  });

  const videoRef = useRef<HTMLVideoElement>(null);
  const streamRef = useRef<MediaStream | null>(null);
  const uploadInputRef = useRef<HTMLInputElement>(null);
  const cropBoxRef = useRef<HTMLDivElement>(null);
  const loupeCanvasRef = useRef<HTMLCanvasElement>(null);
  const cachedSourceImgRef = useRef<{ url: string; img: HTMLImageElement } | null>(null);
  const enhanceTimerRef = useRef<number | null>(null);

  const currentPage = pages[selectedIndex] || null;

  const stopCamera = useCallback(() => {
    if (streamRef.current) {
      streamRef.current.getTracks().forEach((t) => t.stop());
      streamRef.current = null;
    }
    setCameraActive(false);
    setLiveDetection(null);
  }, []);

  const startCamera = useCallback(async () => {
    stopCamera();
    setCameraError(null);
    if (!navigator.mediaDevices || !navigator.mediaDevices.getUserMedia) {
      setCameraError('الكاميرا غير مدعومة في هذا المتصفح أو محظورة داخل نافذة المعاينة.');
      return;
    }
    try {
      const stream = await navigator.mediaDevices.getUserMedia({
        video: {
          facingMode: { ideal: 'environment' },
          width: { ideal: 2560 },
          height: { ideal: 1920 },
        },
        audio: false,
      });
      streamRef.current = stream;
      if (videoRef.current) {
        videoRef.current.srcObject = stream;
        await videoRef.current.play();
      }
      setCameraActive(true);
    } catch {
      setCameraError(
        'تعذر الوصول إلى الكاميرا (قد تكون الأذونات محظورة في المعاينة). يمكنك استخدام الالتقاط المحاكي أو استيراد صورة.'
      );
      setCameraActive(false);
    }
  }, [stopCamera]);

  useEffect(() => {
    if (mode === 'camera') {
      void startCamera();
    } else {
      stopCamera();
    }
    return () => {
      stopCamera();
    };
  }, [mode, startCamera, stopCamera]);

  useEffect(() => {
    if (cameraLaunchKey > 0) {
      setMode('camera');
      void startCamera();
    }
  }, [cameraLaunchKey, startCamera]);

  // Throttled real-time edge-alignment feedback while live camera is active
  useEffect(() => {
    if (mode !== 'camera' || !cameraActive) {
      setLiveDetection(null);
      return;
    }
    let cancelled = false;
    let inFlight = false;
    const timer = window.setInterval(async () => {
      if (cancelled || inFlight || !videoRef.current) return;
      inFlight = true;
      try {
        const res = await analyzeLiveVideoFrame(videoRef.current);
        if (!cancelled && res) {
          setLiveDetection(res);
        }
      } finally {
        inFlight = false;
      }
    }, 360);

    return () => {
      cancelled = true;
      window.clearInterval(timer);
    };
  }, [mode, cameraActive]);

  // Cache HTMLImageElement of currentPage.originalDataUrl for fast 60fps Magnifier Loupe rendering
  useEffect(() => {
    if (!currentPage) return;
    if (cachedSourceImgRef.current?.url === currentPage.originalDataUrl) return;
    const img = new Image();
    img.onload = () => {
      cachedSourceImgRef.current = { url: currentPage.originalDataUrl, img };
    };
    img.src = currentPage.originalDataUrl;
  }, [currentPage]);

  // Render Magnifier Loupe canvas whenever user drags a corner or edge handle
  const renderLoupe = useCallback(
    (focus: Point2D, corners: [Point2D, Point2D, Point2D, Point2D]) => {
      const canvas = loupeCanvasRef.current;
      const cached = cachedSourceImgRef.current;
      if (!canvas || !cached || !currentPage || cached.url !== currentPage.originalDataUrl) {
        return;
      }
      const img = cached.img;
      const ctx = canvas.getContext('2d');
      if (!ctx) return;

      const cw = canvas.width;
      const ch = canvas.height;
      const natW = img.naturalWidth;
      const natH = img.naturalHeight;

      // Calibrate zoom patch to ~2.75x screen magnification regardless of viewport size
      const boxWidth = cropBoxRef.current?.getBoundingClientRect().width || 360;
      const cssLoupeWidth = 112;
      const zoomFactor = 2.75;
      const rawPatch = (cssLoupeWidth / (Math.max(120, boxWidth) * zoomFactor)) * natW;
      const patchSize = Math.max(72, Math.min(Math.min(natW, natH) * 0.28, rawPatch));
      const sx = focus.x * natW - patchSize / 2;
      const sy = focus.y * natH - patchSize / 2;

      ctx.clearRect(0, 0, cw, ch);
      ctx.fillStyle = '#0b1520';
      ctx.fillRect(0, 0, cw, ch);

      const clipLeft = Math.max(0, sx);
      const clipTop = Math.max(0, sy);
      const clipRight = Math.min(natW, sx + patchSize);
      const clipBottom = Math.min(natH, sy + patchSize);
      const clipW = clipRight - clipLeft;
      const clipH = clipBottom - clipTop;
      if (clipW > 0 && clipH > 0) {
        const dx = ((clipLeft - sx) / patchSize) * cw;
        const dy = ((clipTop - sy) / patchSize) * ch;
        const dw = (clipW / patchSize) * cw;
        const dh = (clipH / patchSize) * ch;
        ctx.drawImage(img, clipLeft, clipTop, clipW, clipH, dx, dy, dw, dh);
      }

      // Draw zoomed quad polygon edges inside the loupe
      ctx.save();
      ctx.strokeStyle = '#22D3EE';
      ctx.lineWidth = 3;
      ctx.beginPath();
      corners.forEach((pt, idx) => {
        const lx = ((pt.x * natW - sx) / patchSize) * cw;
        const ly = ((pt.y * natH - sy) / patchSize) * ch;
        if (idx === 0) ctx.moveTo(lx, ly);
        else ctx.lineTo(lx, ly);
      });
      ctx.closePath();
      ctx.stroke();

      // Center precision crosshair
      const midX = cw / 2;
      const midY = ch / 2;
      ctx.strokeStyle = '#FFFFFF';
      ctx.lineWidth = 3;
      ctx.beginPath();
      ctx.moveTo(midX - 18, midY);
      ctx.lineTo(midX + 18, midY);
      ctx.moveTo(midX, midY - 18);
      ctx.lineTo(midX, midY + 18);
      ctx.stroke();

      ctx.strokeStyle = '#06B6D4';
      ctx.lineWidth = 1.6;
      ctx.beginPath();
      ctx.moveTo(midX - 18, midY);
      ctx.lineTo(midX + 18, midY);
      ctx.moveTo(midX, midY - 18);
      ctx.lineTo(midX, midY + 18);
      ctx.stroke();
      ctx.restore();
    },
    [currentPage]
  );

  useEffect(() => {
    if (cropEditing && dragTarget && loupePoint) {
      renderLoupe(loupePoint, draftCorners);
    }
  }, [cropEditing, dragTarget, loupePoint, draftCorners, renderLoupe]);

  /**
   * Adds a single captured/imported photo, automatically detects paper corners via CV,
   * creates the initial perspective crop + 'magic' filter, and opens interactive cropper.
   */
  const addSingleCapturedImage = async (dataUrl: string, openCropperImmediately = true) => {
    setBusy(true);
    setBusyLabel('جارٍ رصد حواف الورقة تلقائياً...');
    try {
      const detection = await autoDetectDocumentCorners(dataUrl);
      const initialCorners = detection.corners;
      setBusyLabel('جارٍ قص وتقويم المنظور...');
      const cropped = await applyPerspectiveCrop(dataUrl, initialCorners, 0);
      const filtered = await applyScanFilter(
        cropped.dataUrl,
        'auto_lighten',
        DEFAULT_SCAN_ADJUSTMENTS
      );

      const newPage: ScannedPage = {
        id: `scan-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
        originalDataUrl: dataUrl,
        croppedDataUrl: cropped.dataUrl,
        filteredDataUrl: filtered,
        filter: 'auto_lighten',
        adjustments: { ...DEFAULT_SCAN_ADJUSTMENTS },
        rotation: 0,
        corners: initialCorners,
        width: cropped.width,
        height: cropped.height,
      };

      setPages((prev) => {
        const next = [...prev, newPage];
        setSelectedIndex(next.length - 1);
        return next;
      });
      setDraftCorners(initialCorners);
      setAutoDetectedFlag(detection.detected);
      setMode('review');
      setCropEditing(openCropperImmediately);
      if (detection.detected) {
        onNotify('تم تحديد حواف الورقة تلقائياً — اسحب الزوايا للضبط الدقيق', 'info');
      }
    } finally {
      setBusy(false);
    }
  };

  const handleCaptureFromVideo = async () => {
    if (!videoRef.current || !cameraActive) return;
    const video = videoRef.current;
    const canvas = document.createElement('canvas');
    canvas.width = video.videoWidth || 1920;
    canvas.height = video.videoHeight || 1080;
    const ctx = canvas.getContext('2d')!;
    ctx.drawImage(video, 0, 0, canvas.width, canvas.height);
    const dataUrl = canvas.toDataURL('image/png');
    await addSingleCapturedImage(dataUrl, true);
  };

  const handleSimulatedCapture = async () => {
    const simulatedUrl = createSimulatedCameraCapture();
    await addSingleCapturedImage(simulatedUrl, true);
  };

  const handleFilesSelected = async (files: FileList) => {
    const fileList = Array.from(files);
    if (fileList.length === 0) return;

    if (fileList.length === 1) {
      const dataUrl = await new Promise<string>((resolve, reject) => {
        const r = new FileReader();
        r.onload = () => resolve(r.result as string);
        r.onerror = reject;
        r.readAsDataURL(fileList[0]);
      });
      await addSingleCapturedImage(dataUrl, true);
      return;
    }

    // Batch multi-image auto-scan
    setBusy(true);
    setBusyLabel(`جارٍ رصد ومعالجة ${fileList.length} صفحات...`);
    try {
      const added: ScannedPage[] = [];
      for (const file of fileList) {
        const dataUrl = await new Promise<string>((resolve, reject) => {
          const r = new FileReader();
          r.onload = () => resolve(r.result as string);
          r.onerror = reject;
          r.readAsDataURL(file);
        });
        const detection = await autoDetectDocumentCorners(dataUrl);
        const cropped = await applyPerspectiveCrop(dataUrl, detection.corners, 0);
        const filtered = await applyScanFilter(
          cropped.dataUrl,
          'auto_lighten',
          DEFAULT_SCAN_ADJUSTMENTS
        );
        added.push({
          id: `scan-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
          originalDataUrl: dataUrl,
          croppedDataUrl: cropped.dataUrl,
          filteredDataUrl: filtered,
          filter: 'auto_lighten',
          adjustments: { ...DEFAULT_SCAN_ADJUSTMENTS },
          rotation: 0,
          corners: detection.corners,
          width: cropped.width,
          height: cropped.height,
        });
      }
      setPages((prev) => {
        const next = [...prev, ...added];
        setSelectedIndex(next.length - 1);
        return next;
      });
      setMode('review');
      setCropEditing(false);
      onNotify(`تمت معالجة وإضافة ${added.length} صفحات بالرصد التلقائي`);
    } finally {
      setBusy(false);
    }
  };

  const reprocessCurrentFilter = useCallback(
    async (pageIdx: number, croppedUrl: string, filter: ScanFilter, adjustments: ScanAdjustments) => {
      setBusy(true);
      setBusyLabel('جارٍ تطبيق التحسين...');
      try {
        const filtered = await applyScanFilter(croppedUrl, filter, adjustments);
        setPages((prev) =>
          prev.map((p, idx) =>
            idx === pageIdx ? { ...p, filter, adjustments, filteredDataUrl: filtered } : p
          )
        );
      } finally {
        setBusy(false);
      }
    },
    []
  );

  const handleFilterChange = async (filter: ScanFilter) => {
    if (!currentPage) return;
    await reprocessCurrentFilter(selectedIndex, currentPage.croppedDataUrl, filter, currentPage.adjustments);
  };

  const handleAdjustmentChange = (key: keyof ScanAdjustments, value: number) => {
    if (!currentPage) return;
    const nextAdj: ScanAdjustments = { ...currentPage.adjustments, [key]: value };
    const pageIdx = selectedIndex;
    const targetCropped = currentPage.croppedDataUrl;
    const targetFilter = currentPage.filter;

    setPages((prev) =>
      prev.map((p, idx) => (idx === pageIdx ? { ...p, adjustments: nextAdj } : p))
    );

    if (enhanceTimerRef.current) window.clearTimeout(enhanceTimerRef.current);
    enhanceTimerRef.current = window.setTimeout(() => {
      void reprocessCurrentFilter(pageIdx, targetCropped, targetFilter, nextAdj);
    }, 95);
  };

  const handleResetAdjustments = async () => {
    if (!currentPage) return;
    const resetAdj = { ...DEFAULT_SCAN_ADJUSTMENTS };
    await reprocessCurrentFilter(selectedIndex, currentPage.croppedDataUrl, currentPage.filter, resetAdj);
  };

  const handleRotatePage = async (delta: -90 | 90) => {
    if (!currentPage) return;
    setBusy(true);
    setBusyLabel('جارٍ تدوير الصفحة...');
    try {
      const rotCropped = await rotateImageDataUrl90(currentPage.croppedDataUrl, delta);
      const filtered = await applyScanFilter(
        rotCropped.dataUrl,
        currentPage.filter,
        currentPage.adjustments
      );
      const nextRot = ((currentPage.rotation + delta) % 360 + 360) % 360;
      setPages((prev) =>
        prev.map((p, idx) =>
          idx === selectedIndex
            ? {
                ...p,
                rotation: nextRot,
                croppedDataUrl: rotCropped.dataUrl,
                filteredDataUrl: filtered,
                width: rotCropped.width,
                height: rotCropped.height,
              }
            : p
        )
      );
    } finally {
      setBusy(false);
    }
  };

  const handleApplyAllFilters = async () => {
    if (!currentPage || pages.length < 2) return;
    setBusy(true);
    setBusyLabel('جارٍ تطبيق الإعدادات على كل الصفحات...');
    try {
      const targetFilter = currentPage.filter;
      const targetAdj = { ...currentPage.adjustments };
      const updated = await Promise.all(
        pages.map(async (p) => {
          const filtered = await applyScanFilter(p.croppedDataUrl, targetFilter, targetAdj);
          return {
            ...p,
            filter: targetFilter,
            adjustments: { ...targetAdj },
            filteredDataUrl: filtered,
          };
        })
      );
      setPages(updated);
      onNotify(`تم تطبيق الفلتر والإضاءة على جميع الصفحات (${updated.length})`);
    } finally {
      setBusy(false);
    }
  };

  const handleApplyCrop = async () => {
    if (!currentPage) return;
    setBusy(true);
    setBusyLabel('جارٍ تصحيح المنظور وتنعيم الإضاءة...');
    try {
      const cropped = await applyPerspectiveCrop(
        currentPage.originalDataUrl,
        draftCorners,
        currentPage.rotation
      );
      const filtered = await applyScanFilter(
        cropped.dataUrl,
        currentPage.filter,
        currentPage.adjustments
      );
      setPages((prev) =>
        prev.map((p, idx) =>
          idx === selectedIndex
            ? {
                ...p,
                corners: draftCorners,
                croppedDataUrl: cropped.dataUrl,
                filteredDataUrl: filtered,
                width: cropped.width,
                height: cropped.height,
              }
            : p
        )
      );
      setCropEditing(false);
      onNotify('تم تصحيح المنظور وتطبيق القص بنجاح');
    } finally {
      setBusy(false);
    }
  };

  const handleRedetectCorners = async () => {
    if (!currentPage) return;
    setBusy(true);
    setBusyLabel('جارٍ إعادة رصد حواف المستند...');
    try {
      const res = await autoDetectDocumentCorners(currentPage.originalDataUrl);
      setDraftCorners(res.corners);
      setAutoDetectedFlag(res.detected);
      onNotify(
        res.detected ? 'تم تحديث الزوايا تلقائياً' : 'تم ضبط إطار افتراضي — اسحب الزوايا للضبط',
        'info'
      );
    } finally {
      setBusy(false);
    }
  };

  const dragTargetRef = useRef<DragTarget | null>(null);
  useEffect(() => {
    dragTargetRef.current = dragTarget;
  }, [dragTarget]);

  const isValidConvexQuad = (pts: [Point2D, Point2D, Point2D, Point2D]): boolean => {
    let sign = 0;
    for (let i = 0; i < 4; i++) {
      const a = pts[i];
      const b = pts[(i + 1) % 4];
      const c = pts[(i + 2) % 4];
      const abx = b.x - a.x;
      const aby = b.y - a.y;
      const bcx = c.x - b.x;
      const bcy = c.y - b.y;
      if (Math.hypot(abx, aby) < 0.08) return false;
      const cross = abx * bcy - aby * bcx;
      if (Math.abs(cross) < 0.002) return false;
      const s = cross > 0 ? 1 : -1;
      if (sign === 0) sign = s;
      else if (sign !== s) return false;
    }
    return true;
  };

  const getNormalizedClientCoords = useCallback((clientX: number, clientY: number): Point2D | null => {
    if (!cropBoxRef.current) return null;
    const rect = cropBoxRef.current.getBoundingClientRect();
    if (!rect.width || !rect.height) return null;
    return {
      x: clampNorm((clientX - rect.left) / rect.width),
      y: clampNorm((clientY - rect.top) / rect.height),
    };
  }, []);

  const getNormalizedCoords = (e: React.PointerEvent<HTMLElement>): Point2D | null =>
    getNormalizedClientCoords(e.clientX, e.clientY);

  const endCropDrag = useCallback(() => {
    setDragTarget(null);
    setLoupePoint(null);
  }, []);

  // Reliable window-level pointer tracking so fast drags outside cropBox or mobile touch never stall
  useEffect(() => {
    if (!cropEditing || !dragTarget) return;

    const onWindowMove = (ev: PointerEvent) => {
      const target = dragTargetRef.current;
      if (!target) return;
      const pt = getNormalizedClientCoords(ev.clientX, ev.clientY);
      if (!pt) return;

      if (target.kind === 'corner') {
        setDraftCorners((prev) => {
          const next = [...prev] as [Point2D, Point2D, Point2D, Point2D];
          next[target.index] = pt;
          return isValidConvexQuad(next) ? next : prev;
        });
        setLoupePoint(pt);
      } else {
        const idxA = target.edgeIndex;
        const idxB = (target.edgeIndex + 1) % 4;
        const dx = pt.x - target.startPointer.x;
        const dy = pt.y - target.startPointer.y;
        const sc = target.startCorners;

        const clampedA: Point2D = {
          x: clampNorm(sc[idxA].x + dx),
          y: clampNorm(sc[idxA].y + dy),
        };
        const clampedB: Point2D = {
          x: clampNorm(sc[idxB].x + dx),
          y: clampNorm(sc[idxB].y + dy),
        };
        const next = sc.map((p) => ({ ...p })) as [Point2D, Point2D, Point2D, Point2D];
        next[idxA] = clampedA;
        next[idxB] = clampedB;
        setDraftCorners((prev) => (isValidConvexQuad(next) ? next : prev));
        setLoupePoint({
          x: (clampedA.x + clampedB.x) * 0.5,
          y: (clampedA.y + clampedB.y) * 0.5,
        });
      }
    };

    const onWindowUp = () => {
      endCropDrag();
    };

    window.addEventListener('pointermove', onWindowMove, { passive: true });
    window.addEventListener('pointerup', onWindowUp);
    window.addEventListener('pointercancel', onWindowUp);
    return () => {
      window.removeEventListener('pointermove', onWindowMove);
      window.removeEventListener('pointerup', onWindowUp);
      window.removeEventListener('pointercancel', onWindowUp);
    };
  }, [cropEditing, dragTarget, endCropDrag, getNormalizedClientCoords]);

  const handleCropBoxPointerDown = (e: React.PointerEvent<HTMLDivElement>) => {
    const pt = getNormalizedCoords(e);
    if (!pt) return;

    // Proximity fallback: grab closest corner (<0.09) or closest edge midpoint (<0.065)
    let bestCornerIdx = -1;
    let bestCornerDist = 0.09;
    draftCorners.forEach((c, idx) => {
      const d = Math.hypot(pt.x - c.x, pt.y - c.y);
      if (d < bestCornerDist) {
        bestCornerDist = d;
        bestCornerIdx = idx;
      }
    });
    if (bestCornerIdx !== -1) {
      e.preventDefault();
      setDragTarget({ kind: 'corner', index: bestCornerIdx });
      setLoupePoint(draftCorners[bestCornerIdx]);
      return;
    }

    let bestEdgeIdx = -1;
    let bestEdgeDist = 0.075;
    for (let i = 0; i < 4; i++) {
      const a = draftCorners[i];
      const b = draftCorners[(i + 1) % 4];
      const mx = (a.x + b.x) * 0.5;
      const my = (a.y + b.y) * 0.5;
      const d = Math.hypot(pt.x - mx, pt.y - my);
      if (d < bestEdgeDist) {
        bestEdgeDist = d;
        bestEdgeIdx = i;
      }
    }
    if (bestEdgeIdx !== -1) {
      e.preventDefault();
      const a = draftCorners[bestEdgeIdx];
      const b = draftCorners[(bestEdgeIdx + 1) % 4];
      setDragTarget({
        kind: 'edge',
        edgeIndex: bestEdgeIdx,
        startPointer: pt,
        startCorners: draftCorners.map((p) => ({ ...p })) as [
          Point2D,
          Point2D,
          Point2D,
          Point2D
        ],
      });
      setLoupePoint({ x: (a.x + b.x) * 0.5, y: (a.y + b.y) * 0.5 });
    }
  };

  const movePage = (from: number, dir: -1 | 1) => {
    const to = from + dir;
    if (to < 0 || to >= pages.length) return;
    setPages((prev) => {
      const copy = [...prev];
      const [item] = copy.splice(from, 1);
      copy.splice(to, 0, item);
      return copy;
    });
    setSelectedIndex(to);
  };

  const deletePage = (idx: number) => {
    setPages((prev) => {
      const next = prev.filter((_, i) => i !== idx);
      if (next.length === 0) {
        setMode('camera');
        setSelectedIndex(0);
      } else {
        setSelectedIndex(Math.min(idx, next.length - 1));
      }
      return next;
    });
  };

  const handleExportPdf = async (openInEditor: boolean) => {
    if (pages.length === 0) return;
    setBusy(true);
    setBusyLabel('جارٍ إنشاء ملف PDF عالي الدقة...');
    try {
      const pdfBuf = await imagesToPdfBuffer(pages.map((p) => p.filteredDataUrl));
      const cleanName = docTitle.trim().replace(/\.(pdf|docx)$/i, '') || 'مستند ممسوح';
      const now = Date.now();
      const newDoc: StoredDocument = {
        id: `scan-pdf-${now}`,
        name: `${cleanName}.pdf`,
        format: 'pdf',
        size: pdfBuf.byteLength,
        createdAt: now,
        updatedAt: now,
        isScanned: true,
        pageCount: pages.length,
        binaryData: pdfBuf,
        plainText: `${cleanName} (${pages.length} صفحات ممسوحة ضوئياً)`,
      };
      await onSaveDocument(newDoc, openInEditor);
      setPages([]);
      setMode('camera');
    } finally {
      setBusy(false);
    }
  };

  const handleExportDocx = async () => {
    if (pages.length === 0) return;
    setBusy(true);
    setBusyLabel('جارٍ إنشاء مستند Word (.docx)...');
    try {
      const cleanName = docTitle.trim().replace(/\.(pdf|docx)$/i, '') || 'مستند ممسوح';
      const htmlSections = pages.map(
        (p, idx) =>
          `<p style="text-align:center"><img src="${p.filteredDataUrl}" alt="صفحة ممسوحة ${idx + 1}" /></p>`
      );
      const htmlContent = htmlSections.join('<div class="doc-page-break"></div>');
      const docxBuf = await htmlToDocxBuffer(htmlContent);
      const now = Date.now();
      const newDoc: StoredDocument = {
        id: `scan-docx-${now}`,
        name: `${cleanName}.docx`,
        format: 'docx',
        size: docxBuf.byteLength,
        createdAt: now,
        updatedAt: now,
        isScanned: true,
        pageCount: pages.length,
        binaryData: docxBuf,
        originalBinaryData: docxBuf.slice(0),
        htmlContent,
        plainText: `${cleanName} (${pages.length} صفحات ممسوحة في Word)`,
      };
      await onSaveDocument(newDoc, false);
      setPages([]);
      setMode('camera');
    } finally {
      setBusy(false);
    }
  };
  const handleExportImage = async (format: 'png' | 'jpg') => {
    if (!currentPage) return;
    setBusy(true);
    setBusyLabel(`جارٍ تجهيز صورة ${format.toUpperCase()} عالية الدقة...`);
    try {
      const cleanName = docTitle.trim().replace(/\.(pdf|docx|png|jpe?g)$/i, '') || 'مستند ممسوح';
      const suffix = pages.length > 1 ? `-p${selectedIndex + 1}` : '';
      const { buffer, mimeType } = await exportImageDataUrlAsBuffer(
        currentPage.filteredDataUrl,
        format
      );
      const res = await shareOrDownloadDocument(
        buffer,
        `${cleanName}${suffix}.${format}`,
        mimeType
      );
      onNotify(
        res === 'shared'
          ? `تمت مشاركة الصورة بصيغة ${format.toUpperCase()}`
          : `تم تصدير الصفحة بدقة كاملة (${format.toUpperCase()})`
      );
    } finally {
      setBusy(false);
    }
  };
  const edgeMidpoints = useMemo(
    () =>
      [0, 1, 2, 3].map((edgeIndex) => {
        const a = draftCorners[edgeIndex];
        const b = draftCorners[(edgeIndex + 1) % 4];
        return {
          edgeIndex,
          x: (a.x + b.x) * 0.5,
          y: (a.y + b.y) * 0.5,
        };
      }),
    [draftCorners]
  );

  const isAdjustmentsModified =
    !!currentPage &&
    (currentPage.adjustments.brightness !== DEFAULT_SCAN_ADJUSTMENTS.brightness ||
      currentPage.adjustments.contrast !== DEFAULT_SCAN_ADJUSTMENTS.contrast ||
      currentPage.adjustments.sharpness !== DEFAULT_SCAN_ADJUSTMENTS.sharpness);

  // Compute floating Magnifier Loupe position (offset above pointer, or flip below if near top)
  const loupeOverlayStyle = useMemo(() => {
    if (!loupePoint) return undefined;
    const placeBelow = loupePoint.y < 0.28;
    const clampedLeft = Math.max(14, Math.min(86, loupePoint.x * 100));
    return {
      left: `${clampedLeft}%`,
      top: `${loupePoint.y * 100}%`,
      transform: placeBelow ? 'translate(-50%, 34px)' : 'translate(-50%, calc(-100% - 34px))',
    };
  }, [loupePoint]);

  return (
    <div className="space-y-4 pb-24 md:pb-10">
      <input
        ref={uploadInputRef}
        type="file"
        accept="image/*"
        multiple
        className="hidden"
        onChange={async (e) => {
          if (e.target.files && e.target.files.length > 0) {
            await handleFilesSelected(e.target.files);
            e.target.value = '';
          }
        }}
      />

      {/* Mode Switcher */}
      <div className="flex items-center justify-between gap-3">
        <div className="flex items-center gap-1.5 p-1 rounded-2xl bg-slate-200/70 dark:bg-[#0f1d2b]">
          <button
            type="button"
            onClick={() => setMode('camera')}
            className={`min-h-[40px] px-4 rounded-xl text-xs font-bold whitespace-nowrap shrink-0 transition-colors ${
              mode === 'camera'
                ? 'bg-white dark:bg-[#0b1520] text-cyan-700 dark:text-cyan-300 shadow-xs'
                : 'text-slate-600 dark:text-slate-300'
            }`}
          >
            الكاميرا والالتقاط
          </button>
          <button
            type="button"
            onClick={() => setMode('review')}
            disabled={pages.length === 0}
            className={`min-h-[40px] px-4 rounded-xl text-xs font-bold whitespace-nowrap shrink-0 transition-colors disabled:opacity-40 ${
              mode === 'review'
                ? 'bg-white dark:bg-[#0b1520] text-cyan-700 dark:text-cyan-300 shadow-xs'
                : 'text-slate-600 dark:text-slate-300'
            }`}
          >
            معالجة الصفحات ({pages.length})
          </button>
        </div>

        <button
          type="button"
          onClick={() => uploadInputRef.current?.click()}
          disabled={busy}
          className="min-h-[44px] px-4 rounded-2xl bg-white dark:bg-[#0f1d2b] border border-slate-200 dark:border-slate-800 text-xs font-bold text-slate-800 dark:text-slate-200 flex items-center gap-2 hover:border-cyan-400 whitespace-nowrap shrink-0"
        >
          <ImagePlus className="w-4 h-4 text-cyan-600 dark:text-cyan-400 shrink-0" />
          <span>استيراد صور</span>
        </button>
      </div>

      {mode === 'camera' ? (
        <div className="rounded-3xl overflow-hidden bg-slate-950 border border-slate-800 shadow-lg">
          <div className="relative aspect-[3/4] max-h-[64vh] w-full flex items-center justify-center bg-[#0b1520] overflow-hidden">
            <video
              ref={videoRef}
              playsInline
              muted
              className={`w-full h-full object-cover ${cameraActive ? 'block' : 'hidden'}`}
            />

            {/* Smart Live Camera Framing Guide & Real-Time Edge Detection Polygon */}
            {cameraActive && (
              <div className="absolute inset-0 pointer-events-none">
                {/* Smart Outer Framing Corner Brackets */}
                <div className="absolute inset-6">
                  <span className="absolute top-0 left-0 w-7 h-7 border-t-[3px] border-l-[3px] border-cyan-400/90 rounded-tl-xl" />
                  <span className="absolute top-0 right-0 w-7 h-7 border-t-[3px] border-r-[3px] border-cyan-400/90 rounded-tr-xl" />
                  <span className="absolute bottom-0 left-0 w-7 h-7 border-b-[3px] border-l-[3px] border-cyan-400/90 rounded-bl-xl" />
                  <span className="absolute bottom-0 right-0 w-7 h-7 border-b-[3px] border-r-[3px] border-cyan-400/90 rounded-br-xl" />
                </div>

                {/* Live Detected Document Quad Overlay */}
                {liveDetection?.detected && (
                  <svg
                    viewBox="0 0 100 100"
                    preserveAspectRatio="none"
                    className="absolute inset-0 w-full h-full"
                  >
                    <polygon
                      points={liveDetection.corners
                        .map((pt) => `${pt.x * 100},${pt.y * 100}`)
                        .join(' ')}
                      fill="rgba(34, 211, 238, 0.14)"
                      stroke="#22D3EE"
                      strokeWidth="0.65"
                      strokeLinejoin="round"
                    />
                  </svg>
                )}

                {/* Real-time Alignment Feedback Pill */}
                <div className="absolute top-3 inset-x-0 flex justify-center px-4">
                  <div
                    className={`px-3.5 py-1.5 rounded-full text-[11px] font-bold backdrop-blur-md flex items-center gap-1.5 shadow-md transition-colors ${
                      liveDetection?.detected
                        ? 'bg-cyan-500/90 text-slate-950'
                        : 'bg-[#0b1520]/80 text-slate-200 border border-slate-700/70'
                    }`}
                  >
                    <ScanLine className="w-3.5 h-3.5" />
                    <span>
                      {liveDetection?.detected
                        ? 'تم رصد حواف الورقة — جاهز للالتقاط'
                        : 'ضع الورقة داخل الإطار لرصد الحواف تلقائياً'}
                    </span>
                  </div>
                </div>
              </div>
            )}

            {!cameraActive && (
              <div className="p-6 text-center max-w-md space-y-4">
                <div className="w-16 h-16 mx-auto rounded-2xl bg-[#0f1d2b] text-cyan-400 flex items-center justify-center">
                  <VideoOff className="w-8 h-8" />
                </div>
                <div className="space-y-1.5">
                  <h3 className="text-base font-bold text-white">الماسح الذكي جاهز</h3>
                  <p className="text-xs text-slate-300 leading-relaxed">
                    {cameraError ||
                      'جارٍ تهيئة الكاميرا الخلفية... يمكنك التقاط مستند تجريبي فوراً لاختبار الرصد التلقائي للحواف وعدسة التكبير.'}
                  </p>
                </div>
                <div className="flex flex-col sm:flex-row items-center justify-center gap-2.5 pt-2">
                  <button
                    type="button"
                    onClick={handleSimulatedCapture}
                    disabled={busy}
                    className="w-full sm:w-auto min-h-[44px] px-5 rounded-2xl bg-cyan-500 text-slate-950 text-xs font-bold hover:bg-cyan-400 flex items-center justify-center gap-2"
                  >
                    <Sparkles className="w-4 h-4" />
                    <span>التقاط مستند محاكي (تجربة فورية)</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => uploadInputRef.current?.click()}
                    disabled={busy}
                    className="w-full sm:w-auto min-h-[44px] px-5 rounded-2xl bg-[#0f1d2b] text-slate-100 text-xs font-bold hover:bg-slate-800 flex items-center justify-center gap-2"
                  >
                    <ImagePlus className="w-4 h-4" />
                    <span>اختيار من المعرض</span>
                  </button>
                </div>
              </div>
            )}

            {/* Processing Overlay on Camera */}
            {busy && (
              <div className="absolute inset-0 bg-[#0b1520]/80 backdrop-blur-xs flex flex-col items-center justify-center gap-2.5 z-20">
                <div className="w-9 h-9 rounded-full border-2 border-cyan-400 border-t-transparent animate-spin" />
                <span className="text-xs font-bold text-cyan-300">{busyLabel}</span>
              </div>
            )}
          </div>

          {/* Camera Shutter Bar */}
          <div className="bg-[#0b1520] px-5 py-4 flex items-center justify-between gap-4 border-t border-slate-800">
            <button
              type="button"
              onClick={handleSimulatedCapture}
              disabled={busy}
              className="min-h-[44px] px-3.5 rounded-xl bg-[#0f1d2b] text-slate-200 text-xs font-semibold hover:bg-slate-800 flex items-center gap-1.5 whitespace-nowrap shrink-0"
            >
              <Sparkles className="w-4 h-4 text-cyan-400 shrink-0" />
              <span className="hidden sm:inline">التقاط تجريبي</span>
              <span className="sm:hidden">تجريبي</span>
            </button>

            <button
              type="button"
              onClick={cameraActive ? handleCaptureFromVideo : handleSimulatedCapture}
              disabled={busy}
              aria-label="التقاط صفحة"
              className="m3-press w-16 h-16 rounded-full bg-white p-1 flex items-center justify-center shadow-lg shrink-0"
            >
              <span className="w-full h-full rounded-full border-2 border-slate-950 bg-cyan-500 flex items-center justify-center text-slate-950">
                <Camera className="w-6 h-6" />
              </span>
            </button>

            <button
              type="button"
              onClick={startCamera}
              aria-label="إعادة تشغيل الكاميرا"
              className="min-h-[44px] px-3.5 rounded-xl bg-slate-800 text-slate-200 text-xs font-semibold hover:bg-slate-700 flex items-center gap-1.5 whitespace-nowrap shrink-0"
            >
              <RefreshCcw className="w-4 h-4 shrink-0" />
              <span className="hidden sm:inline">تحديث الكاميرا</span>
            </button>
          </div>
        </div>
      ) : (
        /* Review, Loupe Cropper, Enhancement Engine & Batch Export */
        currentPage && (
          <div className="grid grid-cols-1 lg:grid-cols-12 gap-4 items-start">
            {/* Preview & Perspective Crop Viewport */}
            <div className="lg:col-span-7 rounded-3xl bg-white dark:bg-[#0f1d2b] border border-slate-200/80 dark:border-slate-800 p-4 space-y-4">
              {/* Top Viewport Action Bar */}
              <div className="flex flex-wrap items-center justify-between gap-2">
                <div className="flex items-center gap-2">
                  <span className="text-xs font-bold text-slate-700 dark:text-slate-200 font-mono-num">
                    صفحة {selectedIndex + 1} / {pages.length}
                  </span>
                  {!cropEditing && (
                    <span className="text-[11px] text-slate-500 dark:text-slate-400 font-mono-num">
                      {currentPage.width}×{currentPage.height}
                    </span>
                  )}
                  {cropEditing && autoDetectedFlag && (
                    <span className="text-[11px] font-bold text-cyan-600 dark:text-cyan-400 flex items-center gap-1">
                      <Wand2 className="w-3.5 h-3.5" />
                      <span>رصد تلقائي</span>
                    </span>
                  )}
                </div>

                <div className="flex items-center gap-1.5 overflow-x-auto no-scrollbar">
                  {cropEditing ? (
                    <>
                      <button
                        type="button"
                        onClick={handleRedetectCorners}
                        disabled={busy}
                        title="إعادة رصد الحواف تلقائياً"
                        className="min-h-[40px] px-3 rounded-xl bg-slate-100 dark:bg-[#0b1520] text-xs font-bold text-cyan-700 dark:text-cyan-300 border border-slate-200 dark:border-slate-700 flex items-center gap-1.5 whitespace-nowrap shrink-0"
                      >
                        <ScanLine className="w-3.5 h-3.5" />
                        <span>تلقائي</span>
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          setDraftCorners(FULL_FRAME_CORNERS.map((p) => ({ ...p })) as [
                            Point2D,
                            Point2D,
                            Point2D,
                            Point2D
                          ]);
                          setAutoDetectedFlag(false);
                        }}
                        title="كامل الصورة"
                        className="min-h-[40px] px-3 rounded-xl bg-slate-100 dark:bg-[#0b1520] text-xs font-bold text-slate-700 dark:text-slate-200 border border-slate-200 dark:border-slate-700 flex items-center gap-1.5 whitespace-nowrap shrink-0"
                      >
                        <Maximize2 className="w-3.5 h-3.5" />
                        <span>الكل</span>
                      </button>
                      <button
                        type="button"
                        onClick={() => setCropEditing(false)}
                        className="min-h-[40px] px-3 rounded-xl bg-slate-100 dark:bg-slate-800 text-xs font-semibold text-slate-700 dark:text-slate-200 whitespace-nowrap shrink-0"
                      >
                        إلغاء
                      </button>
                      <button
                        type="button"
                        onClick={handleApplyCrop}
                        disabled={busy}
                        className="min-h-[40px] px-4 rounded-xl bg-cyan-500 text-slate-950 text-xs font-bold hover:bg-cyan-400 flex items-center gap-1.5 whitespace-nowrap shrink-0"
                      >
                        <Check className="w-4 h-4" />
                        <span>تأكيد القص</span>
                      </button>
                    </>
                  ) : (
                    <>
                      <button
                        type="button"
                        onClick={() => handleRotatePage(-90)}
                        disabled={busy}
                        aria-label="تدوير يسار 90 درجة"
                        title="تدوير 90° يسار"
                        className="min-h-[40px] min-w-[40px] px-2.5 rounded-xl bg-slate-100 dark:bg-slate-800 text-slate-700 dark:text-slate-200 hover:bg-slate-200 dark:hover:bg-slate-700 flex items-center justify-center shrink-0"
                      >
                        <RotateCcw className="w-4 h-4" />
                      </button>
                      <button
                        type="button"
                        onClick={() => handleRotatePage(90)}
                        disabled={busy}
                        aria-label="تدوير يمين 90 درجة"
                        title="تدوير 90° يمين"
                        className="min-h-[40px] min-w-[40px] px-2.5 rounded-xl bg-slate-100 dark:bg-slate-800 text-slate-700 dark:text-slate-200 hover:bg-slate-200 dark:hover:bg-slate-700 flex items-center justify-center shrink-0"
                      >
                        <RotateCw className="w-4 h-4" />
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          setDraftCorners(currentPage.corners);
                          setCropEditing(true);
                        }}
                        className="min-h-[40px] px-3.5 rounded-xl bg-slate-100 dark:bg-slate-800 text-xs font-bold text-slate-800 dark:text-slate-200 flex items-center gap-1.5 hover:bg-slate-200 dark:hover:bg-slate-700 whitespace-nowrap shrink-0"
                      >
                        <Crop className="w-4 h-4 text-cyan-600 dark:text-cyan-400 shrink-0" />
                        <span>ضبط الحواف</span>
                      </button>
                    </>
                  )}
                </div>
              </div>

              {/* Interactive Document Viewport */}
              <div
                className={`relative w-full rounded-2xl bg-[#0b1520] flex items-center justify-center min-h-[340px] ${
                  cropEditing ? 'overflow-visible py-7 px-5 z-10' : 'overflow-hidden p-3'
                }`}
              >
                {cropEditing ? (
                  <div
                    ref={cropBoxRef}
                    onPointerDown={handleCropBoxPointerDown}
                    className="relative inline-block w-fit max-w-full select-none touch-none"
                  >
                    <img
                      src={currentPage.originalDataUrl}
                      alt="معاينة قص الحواف"
                      className="max-w-full max-h-[56vh] w-auto h-auto rounded-lg pointer-events-none block"
                    />

                    {/* Dimmed Outside Overlay + Glowing Cyan Border + 3x3 Alignment Grid */}
                    <svg
                      viewBox="0 0 100 100"
                      preserveAspectRatio="none"
                      className="absolute inset-0 w-full h-full pointer-events-none rounded-lg"
                    >
                      <defs>
                        <mask id="scanner-crop-mask">
                          <rect x="0" y="0" width="100" height="100" fill="white" />
                          <polygon
                            points={draftCorners
                              .map((pt) => `${pt.x * 100},${pt.y * 100}`)
                              .join(' ')}
                            fill="black"
                          />
                        </mask>
                      </defs>
                      <rect
                        x="0"
                        y="0"
                        width="100"
                        height="100"
                        fill="rgba(7, 13, 22, 0.58)"
                        mask="url(#scanner-crop-mask)"
                      />
                      {/* Subtle 3x3 alignment guides inside crop frame */}
                      {[1 / 3, 2 / 3].map((f) => {
                        const topX = (draftCorners[0].x + (draftCorners[1].x - draftCorners[0].x) * f) * 100;
                        const topY = (draftCorners[0].y + (draftCorners[1].y - draftCorners[0].y) * f) * 100;
                        const botX = (draftCorners[3].x + (draftCorners[2].x - draftCorners[3].x) * f) * 100;
                        const botY = (draftCorners[3].y + (draftCorners[2].y - draftCorners[3].y) * f) * 100;
                        const leftX = (draftCorners[0].x + (draftCorners[3].x - draftCorners[0].x) * f) * 100;
                        const leftY = (draftCorners[0].y + (draftCorners[3].y - draftCorners[0].y) * f) * 100;
                        const rightX = (draftCorners[1].x + (draftCorners[2].x - draftCorners[1].x) * f) * 100;
                        const rightY = (draftCorners[1].y + (draftCorners[2].y - draftCorners[1].y) * f) * 100;
                        return (
                          <g key={f} stroke="rgba(34, 211, 238, 0.25)" strokeWidth="0.35" strokeDasharray="1.5 1.5">
                            <line x1={topX} y1={topY} x2={botX} y2={botY} />
                            <line x1={leftX} y1={leftY} x2={rightX} y2={rightY} />
                          </g>
                        );
                      })}
                      <polygon
                        points={draftCorners
                          .map((pt) => `${pt.x * 100},${pt.y * 100}`)
                          .join(' ')}
                        fill="rgba(34, 211, 238, 0.05)"
                        stroke="#22D3EE"
                        strokeWidth="0.7"
                        strokeLinejoin="round"
                      />
                    </svg>

                    {/* 4 Midpoint Edge Handles (44px+ touch targets) */}
                    {edgeMidpoints.map((m) => {
                      const isActive =
                        dragTarget?.kind === 'edge' && dragTarget.edgeIndex === m.edgeIndex;
                      return (
                        <button
                          key={`edge-${m.edgeIndex}`}
                          type="button"
                          aria-label={`مقبض الحافة ${m.edgeIndex + 1}`}
                          onPointerDown={(e) => {
                            e.stopPropagation();
                            e.preventDefault();
                            const startPointer = getNormalizedCoords(e) || { x: m.x, y: m.y };
                            setDragTarget({
                              kind: 'edge',
                              edgeIndex: m.edgeIndex,
                              startPointer,
                              startCorners: draftCorners.map((p) => ({ ...p })) as [
                                Point2D,
                                Point2D,
                                Point2D,
                                Point2D
                              ],
                            });
                            setLoupePoint({ x: m.x, y: m.y });
                          }}
                          style={{
                            left: `${m.x * 100}%`,
                            top: `${m.y * 100}%`,
                            transform: 'translate(-50%, -50%)',
                          }}
                          className="absolute w-11 h-11 min-w-[44px] min-h-[44px] rounded-full cursor-move touch-none flex items-center justify-center"
                        >
                          <span
                            className={`w-5 h-5 rounded-full border-2 border-cyan-300 shadow-md transition-transform ${
                              isActive
                                ? 'scale-125 bg-cyan-400/80'
                                : 'bg-[#0b1520]/85 hover:bg-cyan-500/80'
                            }`}
                          />
                        </button>
                      );
                    })}

                    {/* 4 Hollow Precision Corner Handles (44px+ touch targets) */}
                    {draftCorners.map((pt, idx) => {
                      const isActive = dragTarget?.kind === 'corner' && dragTarget.index === idx;
                      return (
                        <button
                          key={`corner-${idx}`}
                          type="button"
                          aria-label={`مقبض الزاوية ${idx + 1}`}
                          onPointerDown={(e) => {
                            e.stopPropagation();
                            e.preventDefault();
                            setDragTarget({ kind: 'corner', index: idx });
                            setLoupePoint(pt);
                          }}
                          style={{
                            left: `${pt.x * 100}%`,
                            top: `${pt.y * 100}%`,
                            transform: 'translate(-50%, -50%)',
                          }}
                          className="absolute w-11 h-11 min-w-[44px] min-h-[44px] rounded-full cursor-grab active:cursor-grabbing touch-none flex items-center justify-center"
                        >
                          <span
                            className={`w-8 h-8 rounded-full border-[3px] border-cyan-400 bg-cyan-400/15 shadow-[0_0_0_2px_rgba(255,255,255,0.92),0_0_16px_rgba(34,211,238,0.75)] flex items-center justify-center transition-transform ${
                              isActive ? 'scale-115 border-white bg-cyan-300/25' : ''
                            }`}
                          >
                            <span className="w-1.5 h-1.5 rounded-full bg-white shadow-xs" />
                          </span>
                        </button>
                      );
                    })}

                    {/* Floating Circular Magnifier Loupe while dragging any handle */}
                    {dragTarget && loupePoint && (
                      <div
                        style={loupeOverlayStyle}
                        className="absolute z-30 pointer-events-none rounded-full p-0.5 bg-gradient-to-b from-cyan-300 to-cyan-500 shadow-[0_10px_34px_rgba(6,182,212,0.55)]"
                      >
                        <canvas
                          ref={loupeCanvasRef}
                          width={224}
                          height={224}
                          className="w-28 h-28 rounded-full block bg-[#0b1520]"
                        />
                      </div>
                    )}
                  </div>
                ) : (
                  <>
                    <img
                      src={
                        comparingOriginal
                          ? currentPage.croppedDataUrl
                          : currentPage.filteredDataUrl
                      }
                      alt={`الصفحة الممسوحة ${selectedIndex + 1}`}
                      className="max-h-[56vh] w-auto rounded-lg shadow-lg select-none"
                    />

                    {comparingOriginal && (
                      <div className="absolute top-3 right-3 px-3 py-1 rounded-full bg-amber-500 text-slate-950 text-[11px] font-extrabold shadow-md pointer-events-none">
                        الأصل قبل التحسين
                      </div>
                    )}

                    {/* Press-and-Hold Compare Before/After Button */}
                    <button
                      type="button"
                      onPointerDown={(e) => {
                        e.currentTarget.setPointerCapture(e.pointerId);
                        setComparingOriginal(true);
                      }}
                      onPointerUp={() => setComparingOriginal(false)}
                      onPointerCancel={() => setComparingOriginal(false)}
                      onPointerLeave={() => setComparingOriginal(false)}
                      className={`absolute bottom-3 left-3 min-h-[40px] px-3.5 rounded-full text-xs font-bold backdrop-blur-md border flex items-center gap-1.5 select-none touch-none transition-colors ${
                        comparingOriginal
                          ? 'bg-amber-500 border-amber-400 text-slate-950'
                          : 'bg-[#0b1520]/80 border-cyan-400/50 text-cyan-200 hover:bg-[#0f1d2b]'
                      }`}
                    >
                      <Eye className="w-3.5 h-3.5" />
                      <span>مقارنة قبل/بعد</span>
                    </button>
                  </>
                )}

                {busy && (
                  <div className="absolute inset-0 bg-[#0b1520]/75 backdrop-blur-xs flex flex-col items-center justify-center gap-2 z-20">
                    <div className="w-8 h-8 rounded-full border-2 border-cyan-400 border-t-transparent animate-spin" />
                    <span className="text-xs font-bold text-cyan-300">{busyLabel}</span>
                  </div>
                )}
              </div>

              {/* Filter Presets + Manual Brightness / Contrast / Sharpness Sliders */}
              {!cropEditing && (
                <div className="space-y-4">
                  <div className="space-y-2">
                    <div className="flex items-center justify-between gap-2">
                      <span className="text-xs font-bold text-slate-600 dark:text-slate-300">
                        فلاتر الإضاءة والتحسين الاحترافية
                      </span>
                      <div className="flex items-center gap-2">
                        {pages.length > 1 && (
                          <button
                            type="button"
                            onClick={handleApplyAllFilters}
                            disabled={busy}
                            className="text-[11px] font-bold text-cyan-600 dark:text-cyan-400 hover:underline flex items-center gap-1 whitespace-nowrap"
                          >
                            <CopyCheck className="w-3.5 h-3.5" />
                            <span>تطبيق على الكل</span>
                          </button>
                        )}
                        <button
                          type="button"
                          onClick={() => setSlidersOpen((v) => !v)}
                          className="text-[11px] font-bold text-slate-500 dark:text-slate-300 hover:text-cyan-400 flex items-center gap-1 whitespace-nowrap"
                        >
                          <SlidersHorizontal className="w-3.5 h-3.5" />
                          <span>{slidersOpen ? 'إخفاء الضبط اليدوي' : 'السطوع والتباين'}</span>
                        </button>
                      </div>
                    </div>

                    <div className="grid grid-cols-2 sm:grid-cols-5 gap-2">
                      {FILTER_PRESETS.map((f) => {
                        const active = currentPage.filter === f.id;
                        return (
                          <button
                            key={f.id}
                            type="button"
                            disabled={busy}
                            onClick={() => handleFilterChange(f.id)}
                            className={`min-h-[48px] px-2.5 py-1.5 rounded-xl text-right transition-colors border flex flex-col justify-center ${
                              active
                                ? 'bg-cyan-500 border-cyan-500 text-slate-950'
                                : 'bg-slate-50 dark:bg-[#0b1520] border-slate-200 dark:border-slate-700/80 text-slate-800 dark:text-slate-200 hover:border-cyan-400'
                            }`}
                          >
                            <span className="text-xs font-bold leading-tight whitespace-nowrap truncate">
                              {f.label}
                            </span>
                            <span
                              className={`text-[10px] leading-tight mt-0.5 truncate ${
                                active ? 'text-slate-900/80 font-semibold' : 'text-slate-400'
                              }`}
                            >
                              {f.hint}
                            </span>
                          </button>
                        );
                      })}
                    </div>
                  </div>

                  {/* Precision Brightness / Contrast / Sharpness Sliders */}
                  {slidersOpen && (
                    <div className="p-3.5 rounded-2xl bg-slate-50 dark:bg-[#0b1520] border border-slate-200/80 dark:border-slate-800 space-y-3">
                      <div className="flex items-center justify-between">
                        <div className="flex items-center gap-1.5 text-xs font-bold text-slate-700 dark:text-slate-200">
                          <SunMedium className="w-4 h-4 text-cyan-500" />
                          <span>الضبط اليدوي الدقيق</span>
                        </div>
                        {isAdjustmentsModified && (
                          <button
                            type="button"
                            onClick={handleResetAdjustments}
                            disabled={busy}
                            className="text-[11px] font-bold text-cyan-600 dark:text-cyan-400 hover:underline"
                          >
                            إعادة الضبط
                          </button>
                        )}
                      </div>

                      <div className="grid grid-cols-1 sm:grid-cols-3 gap-3.5">
                        {/* Brightness */}
                        <label className="block space-y-1">
                          <div className="flex items-center justify-between text-[11px] font-semibold text-slate-600 dark:text-slate-300">
                            <span>السطوع / الإضاءة</span>
                            <span className="font-mono-num text-cyan-600 dark:text-cyan-400">
                              {currentPage.adjustments.brightness > 0
                                ? `+${currentPage.adjustments.brightness}`
                                : currentPage.adjustments.brightness}
                            </span>
                          </div>
                          <input
                            type="range"
                            min={-50}
                            max={50}
                            step={2}
                            value={currentPage.adjustments.brightness}
                            onChange={(e) =>
                              handleAdjustmentChange('brightness', Number(e.target.value))
                            }
                            className="w-full accent-cyan-400 cursor-pointer"
                          />
                        </label>

                        {/* Contrast */}
                        <label className="block space-y-1">
                          <div className="flex items-center justify-between text-[11px] font-semibold text-slate-600 dark:text-slate-300">
                            <span>التباين</span>
                            <span className="font-mono-num text-cyan-600 dark:text-cyan-400">
                              {currentPage.adjustments.contrast > 0
                                ? `+${currentPage.adjustments.contrast}`
                                : currentPage.adjustments.contrast}
                            </span>
                          </div>
                          <input
                            type="range"
                            min={-50}
                            max={50}
                            step={2}
                            value={currentPage.adjustments.contrast}
                            onChange={(e) =>
                              handleAdjustmentChange('contrast', Number(e.target.value))
                            }
                            className="w-full accent-cyan-400 cursor-pointer"
                          />
                        </label>

                        {/* Text Clarity / Sharpness */}
                        <label className="block space-y-1">
                          <div className="flex items-center justify-between text-[11px] font-semibold text-slate-600 dark:text-slate-300">
                            <span>وضوح الكتابة</span>
                            <span className="font-mono-num text-cyan-600 dark:text-cyan-400">
                              {currentPage.adjustments.sharpness}%
                            </span>
                          </div>
                          <input
                            type="range"
                            min={0}
                            max={100}
                            step={5}
                            value={currentPage.adjustments.sharpness}
                            onChange={(e) =>
                              handleAdjustmentChange('sharpness', Number(e.target.value))
                            }
                            className="w-full accent-cyan-400 cursor-pointer"
                          />
                        </label>
                      </div>
                    </div>
                  )}
                </div>
              )}
            </div>

            {/* Batch Pages & Multi-Format Export Sidebar */}
            <div className="lg:col-span-5 space-y-4">
              {/* Batch Pages Filmstrip */}
              <div className="rounded-3xl bg-white dark:bg-[#0f1d2b] border border-slate-200/80 dark:border-slate-800 p-4 space-y-3">
                <div className="flex items-center justify-between gap-2">
                  <h3 className="text-sm font-bold text-slate-900 dark:text-slate-100">
                    صفحات الجلسة ({pages.length})
                  </h3>
                  <button
                    type="button"
                    onClick={() => setMode('camera')}
                    className="min-h-[40px] px-3 rounded-xl bg-cyan-500/15 text-cyan-700 dark:text-cyan-300 text-xs font-bold flex items-center gap-1.5 whitespace-nowrap shrink-0"
                  >
                    <FilePlus2 className="w-4 h-4 shrink-0" />
                    <span>إضافة صفحة</span>
                  </button>
                </div>

                <div className="space-y-2 max-h-60 overflow-y-auto">
                  {pages.map((p, idx) => (
                    <div
                      key={p.id}
                      onClick={() => {
                        setSelectedIndex(idx);
                        setCropEditing(false);
                      }}
                      className={`p-2 rounded-2xl border flex items-center gap-3 cursor-pointer transition-colors ${
                        idx === selectedIndex
                          ? 'bg-cyan-50/70 dark:bg-cyan-950/35 border-cyan-500'
                          : 'bg-slate-50 dark:bg-[#0b1520] border-slate-200 dark:border-slate-800'
                      }`}
                    >
                      <img
                        src={p.filteredDataUrl}
                        alt={`مصغرة ${idx + 1}`}
                        className="w-12 h-14 object-cover rounded-lg border border-slate-200 dark:border-slate-700 shrink-0"
                      />
                      <div className="flex-1 min-w-0">
                        <div className="text-xs font-bold text-slate-900 dark:text-slate-100">
                          صفحة {idx + 1}
                        </div>
                        <div className="text-[11px] text-slate-500 dark:text-slate-400 font-mono-num">
                          {p.width} × {p.height} px
                        </div>
                      </div>
                      <div
                        className="flex items-center gap-1 shrink-0"
                        onClick={(e) => e.stopPropagation()}
                      >
                        <button
                          type="button"
                          onClick={() => movePage(idx, -1)}
                          disabled={idx === 0}
                          aria-label="تحريك للأعلى"
                          className="min-h-[36px] min-w-[36px] flex items-center justify-center rounded-lg hover:bg-slate-200 dark:hover:bg-slate-700 disabled:opacity-30"
                        >
                          <ChevronRight className="w-4 h-4" />
                        </button>
                        <button
                          type="button"
                          onClick={() => movePage(idx, 1)}
                          disabled={idx === pages.length - 1}
                          aria-label="تحريك للأسفل"
                          className="min-h-[36px] min-w-[36px] flex items-center justify-center rounded-lg hover:bg-slate-200 dark:hover:bg-slate-700 disabled:opacity-30"
                        >
                          <ChevronLeft className="w-4 h-4" />
                        </button>
                        <button
                          type="button"
                          onClick={() => deletePage(idx)}
                          aria-label="حذف الصفحة"
                          className="min-h-[36px] min-w-[36px] flex items-center justify-center rounded-lg text-rose-600 hover:bg-rose-50 dark:hover:bg-rose-950/40"
                        >
                          <Trash2 className="w-4 h-4" />
                        </button>
                      </div>
                    </div>
                  ))}
                </div>
              </div>

              {/* Export Controls (PDF, Word .docx, Direct Sign) */}
              <div className="rounded-3xl bg-white dark:bg-[#0f1d2b] border border-slate-200/80 dark:border-slate-800 p-4 space-y-3">
                <label className="block text-xs font-bold text-slate-700 dark:text-slate-300">
                  اسم المستند الناتج
                </label>
                <input
                  type="text"
                  value={docTitle}
                  onChange={(e) => setDocTitle(e.target.value)}
                  className="w-full h-11 px-3.5 rounded-xl bg-slate-50 dark:bg-[#0b1520] border border-slate-200 dark:border-slate-700 text-sm text-slate-900 dark:text-slate-100 focus:outline-none focus:ring-2 focus:ring-cyan-500"
                />

                <div className="grid grid-cols-1 gap-2.5 pt-1">
                  <button
                    type="button"
                    disabled={busy}
                    onClick={() => handleExportPdf(false)}
                    className="m3-press w-full h-12 rounded-2xl bg-cyan-500 text-slate-950 text-sm font-bold hover:bg-cyan-400 disabled:opacity-50 flex items-center justify-center gap-2"
                  >
                    <Check className="w-4 h-4" />
                    <span>حفظ كـ PDF متعدد الصفحات</span>
                  </button>

                  <div className="grid grid-cols-2 gap-2">
                    <button
                      type="button"
                      disabled={busy}
                      onClick={() => handleExportImage('png')}
                      className="m3-press h-11 px-3 rounded-2xl bg-slate-100 dark:bg-[#0b1520] border border-slate-200 dark:border-slate-700 text-slate-900 dark:text-slate-100 text-xs font-bold hover:border-cyan-400 disabled:opacity-50 flex items-center justify-center gap-1.5 whitespace-nowrap"
                    >
                      <Download className="w-4 h-4 text-emerald-500 shrink-0" />
                      <span>تصدير PNG</span>
                    </button>
                    <button
                      type="button"
                      disabled={busy}
                      onClick={() => handleExportImage('jpg')}
                      className="m3-press h-11 px-3 rounded-2xl bg-slate-100 dark:bg-[#0b1520] border border-slate-200 dark:border-slate-700 text-slate-900 dark:text-slate-100 text-xs font-bold hover:border-cyan-400 disabled:opacity-50 flex items-center justify-center gap-1.5 whitespace-nowrap"
                    >
                      <Download className="w-4 h-4 text-amber-500 shrink-0" />
                      <span>تصدير JPG</span>
                    </button>
                  </div>

                  <div className="grid grid-cols-2 gap-2">
                    <button
                      type="button"
                      disabled={busy}
                      onClick={handleExportDocx}
                      className="m3-press h-11 px-3 rounded-2xl bg-slate-100 dark:bg-[#0b1520] border border-slate-200 dark:border-slate-700 text-slate-900 dark:text-slate-100 text-xs font-bold hover:border-cyan-400 disabled:opacity-50 flex items-center justify-center gap-1.5 whitespace-nowrap"
                    >
                      <FileText className="w-4 h-4 text-sky-500 shrink-0" />
                      <span>حفظ كـ Word</span>
                    </button>
                    <button
                      type="button"
                      disabled={busy}
                      onClick={() => handleExportPdf(true)}
                      className="m3-press h-11 px-3 rounded-2xl bg-slate-100 dark:bg-[#0b1520] border border-slate-200 dark:border-slate-700 text-slate-900 dark:text-slate-100 text-xs font-bold hover:border-cyan-400 disabled:opacity-50 flex items-center justify-center gap-1.5 whitespace-nowrap"
                    >
                      <PenTool className="w-4 h-4 text-cyan-500 shrink-0" />
                      <span>حفظ وتوقيع</span>
                    </button>
                  </div>
                </div>
              </div>
            </div>
          </div>
        )
      )}
    </div>
  );
};
