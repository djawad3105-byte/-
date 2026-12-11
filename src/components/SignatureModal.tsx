import React, { useEffect, useRef, useState } from 'react';
import { Check, Eraser, ImagePlus, PenTool, Stamp, Trash2 } from 'lucide-react';
import { SavedSignature } from '../types/document';
import { removeLightBackground } from '../utils/scannerEngine';
import { BottomSheet } from './BottomSheet';

interface SignatureModalProps {
  open: boolean;
  onClose: () => void;
  signatures: SavedSignature[];
  onSaveSignature: (sig: SavedSignature) => Promise<void>;
  onDeleteSignature: (id: string) => Promise<void>;
  onSelectSignature: (sig: SavedSignature) => void;
}

const INK_COLORS = [
  { id: 'black', label: 'أسود', value: '#0F172A' },
  { id: 'royal', label: 'أزرق ملكي', value: '#1D4ED8' },
  { id: 'red', label: 'أحمر', value: '#DC2626' },
];

export const SignatureModal: React.FC<SignatureModalProps> = ({
  open,
  onClose,
  signatures,
  onSaveSignature,
  onDeleteSignature,
  onSelectSignature,
}) => {
  const [tab, setTab] = useState<'library' | 'draw' | 'upload'>('library');
  const [inkColor, setInkColor] = useState('#1D4ED8');
  const [strokeWidth, setStrokeWidth] = useState(4);
  const [sigName, setSigName] = useState('توقيعي الشخصي');
  const [hasStroke, setHasStroke] = useState(false);

  const [rawUploadUrl, setRawUploadUrl] = useState<string | null>(null);
  const [cleanedUploadUrl, setCleanedUploadUrl] = useState<string | null>(null);
  const [cleanThreshold, setCleanThreshold] = useState(215);
  const [uploadKind, setUploadKind] = useState<'signature' | 'stamp'>('stamp');
  const [uploadName, setUploadName] = useState('ختم رسمي');

  const canvasRef = useRef<HTMLCanvasElement>(null);
  const drawingRef = useRef(false);
  const lastPtRef = useRef<{ x: number; y: number } | null>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    if (open && signatures.length === 0) {
      setTab('draw');
    }
  }, [open, signatures.length]);

  useEffect(() => {
    if (!rawUploadUrl) return;
    let cancelled = false;
    removeLightBackground(rawUploadUrl, cleanThreshold).then((url) => {
      if (!cancelled) setCleanedUploadUrl(url);
    });
    return () => {
      cancelled = true;
    };
  }, [rawUploadUrl, cleanThreshold]);

  const getCanvasPoint = (e: React.PointerEvent<HTMLCanvasElement>) => {
    const canvas = canvasRef.current!;
    const rect = canvas.getBoundingClientRect();
    const scaleX = canvas.width / rect.width;
    const scaleY = canvas.height / rect.height;
    return {
      x: (e.clientX - rect.left) * scaleX,
      y: (e.clientY - rect.top) * scaleY,
    };
  };

  const handlePointerDown = (e: React.PointerEvent<HTMLCanvasElement>) => {
    const canvas = canvasRef.current;
    if (!canvas) return;
    canvas.setPointerCapture(e.pointerId);
    drawingRef.current = true;
    const pt = getCanvasPoint(e);
    lastPtRef.current = pt;
    const ctx = canvas.getContext('2d')!;
    ctx.fillStyle = inkColor;
    ctx.beginPath();
    ctx.arc(pt.x, pt.y, strokeWidth / 2, 0, Math.PI * 2);
    ctx.fill();
    setHasStroke(true);
  };

  const handlePointerMove = (e: React.PointerEvent<HTMLCanvasElement>) => {
    if (!drawingRef.current || !canvasRef.current || !lastPtRef.current) return;
    const canvas = canvasRef.current;
    const ctx = canvas.getContext('2d')!;
    const pt = getCanvasPoint(e);
    const pressure = e.pressure && e.pressure > 0 ? 0.65 + e.pressure * 0.7 : 1;
    ctx.strokeStyle = inkColor;
    ctx.lineWidth = strokeWidth * pressure;
    ctx.lineCap = 'round';
    ctx.lineJoin = 'round';
    ctx.beginPath();
    ctx.moveTo(lastPtRef.current.x, lastPtRef.current.y);
    ctx.lineTo(pt.x, pt.y);
    ctx.stroke();
    lastPtRef.current = pt;
  };

  const handlePointerUp = () => {
    drawingRef.current = false;
    lastPtRef.current = null;
  };

  const clearCanvas = () => {
    const canvas = canvasRef.current;
    if (!canvas) return;
    const ctx = canvas.getContext('2d')!;
    ctx.clearRect(0, 0, canvas.width, canvas.height);
    setHasStroke(false);
  };

  const trimTransparentCanvas = (canvas: HTMLCanvasElement): string => {
    const ctx = canvas.getContext('2d')!;
    const { width, height } = canvas;
    const data = ctx.getImageData(0, 0, width, height).data;
    let minX = width;
    let minY = height;
    let maxX = 0;
    let maxY = 0;

    for (let y = 0; y < height; y++) {
      for (let x = 0; x < width; x++) {
        if (data[(y * width + x) * 4 + 3] > 10) {
          if (x < minX) minX = x;
          if (x > maxX) maxX = x;
          if (y < minY) minY = y;
          if (y > maxY) maxY = y;
        }
      }
    }

    if (maxX <= minX || maxY <= minY) {
      return canvas.toDataURL('image/png');
    }

    const pad = 14;
    const sx = Math.max(0, minX - pad);
    const sy = Math.max(0, minY - pad);
    const sw = Math.min(width - sx, maxX - minX + pad * 2);
    const sh = Math.min(height - sy, maxY - minY + pad * 2);

    const out = document.createElement('canvas');
    out.width = sw;
    out.height = sh;
    out.getContext('2d')!.drawImage(canvas, sx, sy, sw, sh, 0, 0, sw, sh);
    return out.toDataURL('image/png');
  };

  const handleSaveDrawn = async () => {
    if (!canvasRef.current || !hasStroke) return;
    const dataUrl = trimTransparentCanvas(canvasRef.current);
    const newSig: SavedSignature = {
      id: `sig-${Date.now()}`,
      name: sigName.trim() || 'توقيع',
      kind: 'signature',
      dataUrl,
      createdAt: Date.now(),
    };
    await onSaveSignature(newSig);
    onSelectSignature(newSig);
    clearCanvas();
    onClose();
  };

  const handleSaveUploaded = async () => {
    if (!cleanedUploadUrl) return;
    const newSig: SavedSignature = {
      id: `stamp-${Date.now()}`,
      name: uploadName.trim() || 'ختم',
      kind: uploadKind,
      dataUrl: cleanedUploadUrl,
      createdAt: Date.now(),
    };
    await onSaveSignature(newSig);
    onSelectSignature(newSig);
    setRawUploadUrl(null);
    setCleanedUploadUrl(null);
    onClose();
  };

  return (
    <BottomSheet
      open={open}
      onClose={onClose}
      title="استوديو التوقيع الإلكتروني والأختام"
      subtitle="ارسم توقيعك أو ارفع صورة ختم لإزالة خلفيته تلقائياً"
    >
      <div className="space-y-4">
        <div className="grid grid-cols-3 gap-1 p-1 rounded-2xl bg-slate-100 dark:bg-[#0b1520]">
          <button
            type="button"
            onClick={() => setTab('library')}
            className={`min-h-[40px] rounded-xl text-xs font-bold transition-colors ${
              tab === 'library'
                ? 'bg-white dark:bg-[#0f1d2b] text-cyan-700 dark:text-cyan-300 shadow-xs'
                : 'text-slate-600 dark:text-slate-300'
            }`}
          >
            المحفوظة ({signatures.length})
          </button>
          <button
            type="button"
            onClick={() => setTab('draw')}
            className={`min-h-[40px] rounded-xl text-xs font-bold transition-colors ${
              tab === 'draw'
                ? 'bg-white dark:bg-[#0f1d2b] text-cyan-700 dark:text-cyan-300 shadow-xs'
                : 'text-slate-600 dark:text-slate-300'
            }`}
          >
            رسم توقيع
          </button>
          <button
            type="button"
            onClick={() => setTab('upload')}
            className={`min-h-[40px] rounded-xl text-xs font-bold transition-colors ${
              tab === 'upload'
                ? 'bg-white dark:bg-[#0f1d2b] text-cyan-700 dark:text-cyan-300 shadow-xs'
                : 'text-slate-600 dark:text-slate-300'
            }`}
          >
            استيراد ختم
          </button>
        </div>

        {tab === 'library' && (
          <div className="space-y-3">
            {signatures.length === 0 ? (
              <div className="p-6 text-center rounded-2xl bg-slate-50 dark:bg-[#0b1520] border border-slate-200 dark:border-slate-800">
                <p className="text-xs text-slate-600 dark:text-slate-300 mb-3">
                  لا توجد توقيعات أو أختام محفوظة بعد.
                </p>
                <button
                  type="button"
                  onClick={() => setTab('draw')}
                  className="min-h-[40px] px-4 rounded-xl bg-cyan-500 text-slate-950 text-xs font-bold hover:bg-cyan-400"
                >
                  إنشاء توقيع الآن
                </button>
              </div>
            ) : (
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5">
                {signatures.map((sig) => (
                  <div
                    key={sig.id}
                    className="rounded-2xl border border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-[#0b1520] p-3 flex flex-col justify-between gap-2"
                  >
                    <div
                      onClick={() => {
                        onSelectSignature(sig);
                        onClose();
                      }}
                      role="button"
                      tabIndex={0}
                      onKeyDown={(e) => {
                        if (e.key === 'Enter' || e.key === ' ') {
                          onSelectSignature(sig);
                          onClose();
                        }
                      }}
                      className="h-24 rounded-xl bg-white flex items-center justify-center p-2 cursor-pointer border border-slate-200/70 hover:border-cyan-500"
                    >
                      <img
                        src={sig.dataUrl}
                        alt={sig.name}
                        className="max-h-20 max-w-full object-contain"
                      />
                    </div>
                    <div className="flex items-center justify-between gap-2">
                      <button
                        type="button"
                        onClick={() => {
                          onSelectSignature(sig);
                          onClose();
                        }}
                        className="text-xs font-bold text-cyan-700 dark:text-cyan-400 hover:underline truncate"
                      >
                        إدراج: {sig.name}
                      </button>
                      <button
                        type="button"
                        onClick={() => onDeleteSignature(sig.id)}
                        aria-label={`حذف ${sig.name}`}
                        className="min-h-[36px] min-w-[36px] flex items-center justify-center rounded-lg text-rose-500 hover:bg-rose-50 dark:hover:bg-rose-950/40"
                      >
                        <Trash2 className="w-4 h-4" />
                      </button>
                    </div>
                  </div>
                ))}
              </div>
            )}
          </div>
        )}

        {tab === 'draw' && (
          <div className="space-y-3">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div className="flex items-center gap-2">
                {INK_COLORS.map((c) => (
                  <button
                    key={c.id}
                    type="button"
                    onClick={() => setInkColor(c.value)}
                    aria-label={c.label}
                    className={`min-h-[36px] px-3 rounded-xl border text-xs font-semibold flex items-center gap-1.5 ${
                      inkColor === c.value
                        ? 'border-cyan-500 bg-cyan-500/15 text-cyan-700 dark:text-cyan-200'
                        : 'border-slate-200 dark:border-slate-700 text-slate-600 dark:text-slate-300'
                    }`}
                  >
                    <span
                      className="w-3 h-3 rounded-full"
                      style={{ backgroundColor: c.value }}
                    />
                    <span>{c.label}</span>
                  </button>
                ))}
              </div>

              <button
                type="button"
                onClick={clearCanvas}
                className="min-h-[36px] px-3 rounded-xl bg-slate-100 dark:bg-slate-800 text-xs font-semibold text-slate-700 dark:text-slate-200 flex items-center gap-1"
              >
                <Eraser className="w-3.5 h-3.5" />
                <span>مسح</span>
              </button>
            </div>

            <div className="flex items-center gap-3">
              <label className="text-xs font-semibold text-slate-600 dark:text-slate-300 whitespace-nowrap">
                سُمك القلم ({strokeWidth})
              </label>
              <input
                type="range"
                min={2}
                max={10}
                value={strokeWidth}
                onChange={(e) => setStrokeWidth(Number(e.target.value))}
                className="flex-1 accent-cyan-500"
              />
            </div>

            <div className="rounded-2xl border-2 border-dashed border-slate-300 dark:border-slate-700 bg-white overflow-hidden">
              <canvas
                ref={canvasRef}
                width={640}
                height={260}
                onPointerDown={handlePointerDown}
                onPointerMove={handlePointerMove}
                onPointerUp={handlePointerUp}
                onPointerCancel={handlePointerUp}
                className="w-full h-44 touch-none cursor-crosshair block"
              />
            </div>

            <div className="flex items-center gap-2">
              <input
                type="text"
                value={sigName}
                onChange={(e) => setSigName(e.target.value)}
                placeholder="اسم التوقيع"
                className="flex-1 h-11 px-3.5 rounded-xl bg-slate-50 dark:bg-[#0b1520] border border-slate-200 dark:border-slate-700 text-sm text-slate-900 dark:text-slate-100"
              />
              <button
                type="button"
                disabled={!hasStroke}
                onClick={handleSaveDrawn}
                className="h-11 px-5 rounded-xl bg-cyan-500 text-slate-950 text-xs font-bold hover:bg-cyan-400 disabled:opacity-40 flex items-center gap-1.5 shrink-0"
              >
                <PenTool className="w-4 h-4" />
                <span>حفظ وإدراج</span>
              </button>
            </div>
          </div>
        )}

        {tab === 'upload' && (
          <div className="space-y-3">
            <input
              ref={fileInputRef}
              type="file"
              accept="image/*"
              className="hidden"
              onChange={(e) => {
                const file = e.target.files?.[0];
                if (!file) return;
                const reader = new FileReader();
                reader.onload = () => setRawUploadUrl(reader.result as string);
                reader.readAsDataURL(file);
                e.target.value = '';
              }}
            />

            <button
              type="button"
              onClick={() => fileInputRef.current?.click()}
              className="w-full min-h-[52px] rounded-2xl border-2 border-dashed border-cyan-500/60 bg-cyan-500/10 text-cyan-700 dark:text-cyan-300 text-xs font-bold flex items-center justify-center gap-2"
            >
              <ImagePlus className="w-4 h-4" />
              <span>رفع صورة توقيع ورقي أو ختم رسمي</span>
            </button>

            {cleanedUploadUrl && (
              <div className="space-y-3">
                <div
                  className="h-36 rounded-2xl border border-slate-200 dark:border-slate-700 flex items-center justify-center p-3"
                  style={{
                    backgroundImage:
                      'linear-gradient(45deg, #e2e8f0 25%, transparent 25%), linear-gradient(-45deg, #e2e8f0 25%, transparent 25%), linear-gradient(45deg, transparent 75%, #e2e8f0 75%), linear-gradient(-45deg, transparent 75%, #e2e8f0 75%)',
                    backgroundSize: '16px 16px',
                    backgroundPosition: '0 0, 0 8px, 8px -8px, -8px 0px',
                    backgroundColor: '#f8fafc',
                  }}
                >
                  <img
                    src={cleanedUploadUrl}
                    alt="معاينة الختم الشفاف"
                    className="max-h-28 max-w-full object-contain"
                  />
                </div>

                <div className="flex items-center gap-3">
                  <label className="text-xs font-semibold text-slate-600 dark:text-slate-300 whitespace-nowrap">
                    إزالة الخلفية ({cleanThreshold})
                  </label>
                  <input
                    type="range"
                    min={130}
                    max={250}
                    value={cleanThreshold}
                    onChange={(e) => setCleanThreshold(Number(e.target.value))}
                    className="flex-1 accent-cyan-500"
                  />
                </div>

                <div className="flex items-center gap-2">
                  <select
                    value={uploadKind}
                    onChange={(e) => setUploadKind(e.target.value as 'signature' | 'stamp')}
                    className="h-11 px-3 rounded-xl bg-slate-50 dark:bg-[#0b1520] border border-slate-200 dark:border-slate-700 text-xs font-semibold text-slate-800 dark:text-slate-200"
                  >
                    <option value="stamp">ختم</option>
                    <option value="signature">توقيع</option>
                  </select>
                  <input
                    type="text"
                    value={uploadName}
                    onChange={(e) => setUploadName(e.target.value)}
                    placeholder="اسم الختم"
                    className="flex-1 h-11 px-3 rounded-xl bg-slate-50 dark:bg-[#0b1520] border border-slate-200 dark:border-slate-700 text-sm text-slate-900 dark:text-slate-100"
                  />
                  <button
                    type="button"
                    onClick={handleSaveUploaded}
                    className="h-11 px-4 rounded-xl bg-cyan-500 text-slate-950 text-xs font-bold hover:bg-cyan-400 flex items-center gap-1.5 shrink-0"
                  >
                    <Check className="w-4 h-4" />
                    <Stamp className="w-3.5 h-3.5 hidden sm:inline" />
                    <span>حفظ وإدراج</span>
                  </button>
                </div>
              </div>
            )}
          </div>
        )}
      </div>
    </BottomSheet>
  );
};
