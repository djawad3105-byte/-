import React, { useRef, useState } from 'react';
import { Check, Copy, Layers, RotateCw, Trash2 } from 'lucide-react';
import { PlacedAnnotation } from '../types/document';

interface TransformOverlayProps {
  containerRef: React.RefObject<HTMLDivElement | null>;
  annotations: PlacedAnnotation[];
  selectedId: string | null;
  disabled?: boolean;
  onSelect: (id: string | null) => void;
  onChange: (updater: (prev: PlacedAnnotation[]) => PlacedAnnotation[]) => void;
  onDuplicate: (ann: PlacedAnnotation) => void;
  onBringToFront: (id: string) => void;
  onDelete: (id: string) => void;
}

type HandleDir = 'nw' | 'ne' | 'sw' | 'se';

export const TransformOverlay: React.FC<TransformOverlayProps> = ({
  containerRef,
  annotations,
  selectedId,
  disabled = false,
  onSelect,
  onChange,
  onDuplicate,
  onBringToFront,
  onDelete,
}) => {
  const [rotatingAngle, setRotatingAngle] = useState<number | null>(null);
  const activePointersRef = useRef<Map<number, { x: number; y: number }>>(new Map());
  const pinchStartRef = useRef<{
    annId: string;
    dist: number;
    origW: number;
    origH: number;
    cx: number;
    cy: number;
  } | null>(null);

  const actionRef = useRef<{
    mode: 'move' | 'resize' | 'rotate';
    annId: string;
    handle?: HandleDir;
    startX: number;
    startY: number;
    origX: number;
    origY: number;
    origW: number;
    origH: number;
    keepAspect: boolean;
    centerPxX: number;
    centerPxY: number;
  } | null>(null);

  const startMove = (e: React.PointerEvent<HTMLDivElement>, ann: PlacedAnnotation) => {
    if (disabled || !containerRef.current) return;
    e.stopPropagation();
    onSelect(ann.id);

    const el = e.currentTarget;
    el.setPointerCapture(e.pointerId);
    activePointersRef.current.set(e.pointerId, { x: e.clientX, y: e.clientY });

    // If 2 fingers touch the bounding box -> enter pinch-to-resize mode
    if (activePointersRef.current.size === 2) {
      const pts = Array.from(activePointersRef.current.values());
      const dist = Math.hypot(pts[1].x - pts[0].x, pts[1].y - pts[0].y);
      pinchStartRef.current = {
        annId: ann.id,
        dist: Math.max(10, dist),
        origW: ann.width,
        origH: ann.height,
        cx: ann.x + ann.width / 2,
        cy: ann.y + ann.height / 2,
      };
      actionRef.current = null;
      return;
    }

    const rect = containerRef.current.getBoundingClientRect();
    actionRef.current = {
      mode: 'move',
      annId: ann.id,
      startX: (e.clientX - rect.left) / rect.width,
      startY: (e.clientY - rect.top) / rect.height,
      origX: ann.x,
      origY: ann.y,
      origW: ann.width,
      origH: ann.height,
      keepAspect: ann.type === 'signature',
      centerPxX: 0,
      centerPxY: 0,
    };
  };

  const startResize = (
    e: React.PointerEvent<HTMLButtonElement>,
    ann: PlacedAnnotation,
    handle: HandleDir
  ) => {
    if (disabled || !containerRef.current) return;
    e.stopPropagation();
    e.currentTarget.setPointerCapture(e.pointerId);
    const rect = containerRef.current.getBoundingClientRect();
    actionRef.current = {
      mode: 'resize',
      annId: ann.id,
      handle,
      startX: (e.clientX - rect.left) / rect.width,
      startY: (e.clientY - rect.top) / rect.height,
      origX: ann.x,
      origY: ann.y,
      origW: ann.width,
      origH: ann.height,
      keepAspect: ann.type === 'signature',
      centerPxX: 0,
      centerPxY: 0,
    };
  };

  const startRotate = (e: React.PointerEvent<HTMLButtonElement>, ann: PlacedAnnotation) => {
    if (disabled || !containerRef.current) return;
    e.stopPropagation();
    e.currentTarget.setPointerCapture(e.pointerId);
    const rect = containerRef.current.getBoundingClientRect();
    const centerPxX = rect.left + (ann.x + ann.width / 2) * rect.width;
    const centerPxY = rect.top + (ann.y + ann.height / 2) * rect.height;
    actionRef.current = {
      mode: 'rotate',
      annId: ann.id,
      startX: 0,
      startY: 0,
      origX: ann.x,
      origY: ann.y,
      origW: ann.width,
      origH: ann.height,
      keepAspect: false,
      centerPxX,
      centerPxY,
    };
    setRotatingAngle(Math.round(ann.rotation || 0));
  };

  const handlePointerMove = (e: React.PointerEvent) => {
    if (!containerRef.current) return;

    if (activePointersRef.current.has(e.pointerId)) {
      activePointersRef.current.set(e.pointerId, { x: e.clientX, y: e.clientY });
    }

    // Pinch-to-resize with 2 touch pointers
    if (pinchStartRef.current && activePointersRef.current.size >= 2) {
      const pinch = pinchStartRef.current;
      const pts = Array.from(activePointersRef.current.values());
      const dist = Math.hypot(pts[1].x - pts[0].x, pts[1].y - pts[0].y);
      const scale = Math.max(0.35, Math.min(3.5, dist / pinch.dist));
      const newW = Math.max(0.06, Math.min(0.95, pinch.origW * scale));
      const newH = Math.max(0.04, Math.min(0.95, pinch.origH * scale));
      const newX = Math.max(0, Math.min(1 - newW, pinch.cx - newW / 2));
      const newY = Math.max(0, Math.min(1 - newH, pinch.cy - newH / 2));

      onChange((prev) =>
        prev.map((a) =>
          a.id === pinch.annId ? { ...a, x: newX, y: newY, width: newW, height: newH } : a
        )
      );
      return;
    }

    const act = actionRef.current;
    if (!act) return;

    if (act.mode === 'rotate') {
      const angleRad = Math.atan2(e.clientY - act.centerPxY, e.clientX - act.centerPxX);
      let deg = Math.round((angleRad * 180) / Math.PI + 90);
      if (deg > 180) deg -= 360;
      if (deg < -180) deg += 360;
      // Snap gently near 0, 90, -90, 180
      if (Math.abs(deg) < 4) deg = 0;
      setRotatingAngle(deg);
      onChange((prev) =>
        prev.map((a) => (a.id === act.annId ? { ...a, rotation: deg } : a))
      );
      return;
    }

    const rect = containerRef.current.getBoundingClientRect();
    const nx = Math.max(0, Math.min(1, (e.clientX - rect.left) / rect.width));
    const ny = Math.max(0, Math.min(1, (e.clientY - rect.top) / rect.height));
    const dx = nx - act.startX;
    const dy = ny - act.startY;

    if (act.mode === 'move') {
      onChange((prev) =>
        prev.map((a) =>
          a.id === act.annId
            ? {
                ...a,
                x: Math.max(0, Math.min(1 - a.width, act.origX + dx)),
                y: Math.max(0, Math.min(1 - a.height, act.origY + dy)),
              }
            : a
        )
      );
      return;
    }

    if (act.mode === 'resize' && act.handle) {
      const h = act.handle;
      let nextX = act.origX;
      let nextY = act.origY;
      let nextW = act.origW;
      let nextH = act.origH;

      const minW = 0.05;
      const minH = 0.03;

      if (h.includes('e')) {
        nextW = Math.max(minW, Math.min(1 - act.origX, act.origW + dx));
      }
      if (h.includes('s')) {
        nextH = Math.max(minH, Math.min(1 - act.origY, act.origH + dy));
      }
      if (h.includes('w')) {
        const rightEdge = act.origX + act.origW;
        const proposedX = Math.max(0, Math.min(rightEdge - minW, act.origX + dx));
        nextW = rightEdge - proposedX;
        nextX = proposedX;
      }
      if (h.includes('n')) {
        const bottomEdge = act.origY + act.origH;
        const proposedY = Math.max(0, Math.min(bottomEdge - minH, act.origY + dy));
        nextH = bottomEdge - proposedY;
        nextY = proposedY;
      }

      if (act.keepAspect && act.origW > 0 && act.origH > 0) {
        const ratio = act.origH / act.origW;
        nextH = Math.max(minH, nextW * ratio);
        if (h.includes('n')) {
          nextY = Math.max(0, act.origY + act.origH - nextH);
        }
        if (nextY + nextH > 1) {
          nextH = 1 - nextY;
          nextW = nextH / ratio;
        }
      }

      onChange((prev) =>
        prev.map((a) =>
          a.id === act.annId
            ? { ...a, x: nextX, y: nextY, width: nextW, height: nextH }
            : a
        )
      );
    }
  };

  const handlePointerUp = (e: React.PointerEvent) => {
    activePointersRef.current.delete(e.pointerId);
    if (activePointersRef.current.size < 2) {
      pinchStartRef.current = null;
    }
    actionRef.current = null;
    setRotatingAngle(null);
  };

  return (
    <>
      {annotations
        .filter((a) => a.type !== 'draw')
        .map((ann) => {
          const isSelected = ann.id === selectedId;
          const opacity = ann.opacity !== undefined ? ann.opacity : 1;
          const toolbarBelow = ann.y < 0.14;

          return (
            <div
              key={ann.id}
              onPointerDown={(e) => startMove(e, ann)}
              onPointerMove={handlePointerMove}
              onPointerUp={handlePointerUp}
              onPointerCancel={handlePointerUp}
              style={{
                left: `${ann.x * 100}%`,
                top: `${ann.y * 100}%`,
                width: `${ann.width * 100}%`,
                height: `${ann.height * 100}%`,
                transform: ann.rotation ? `rotate(${ann.rotation}deg)` : undefined,
                touchAction: 'none',
              }}
              className={`absolute select-none touch-none cursor-move flex items-center justify-center ${
                isSelected
                  ? 'z-30 ring-2 ring-cyan-500 bg-cyan-500/5 rounded-sm'
                  : 'z-20 hover:ring-1 hover:ring-cyan-400/70'
              }`}
            >
              {/* Rendered Element Content */}
              <div
                style={{ opacity }}
                className="w-full h-full flex items-center justify-center pointer-events-none"
              >
                {ann.type === 'signature' && ann.imageDataUrl && (
                  <img
                    src={ann.imageDataUrl}
                    alt="توقيع"
                    draggable={false}
                    className="w-full h-full object-contain pointer-events-none"
                  />
                )}
                {ann.type === 'highlight' && (
                  <div
                    className="w-full h-full rounded-sm pointer-events-none"
                    style={{ backgroundColor: ann.color || '#FDE047', opacity: 0.45 }}
                  />
                )}
                {(ann.type === 'text' || ann.type === 'date') && (
                  <div
                    className="w-full h-full flex items-center justify-center px-1.5 text-center font-bold leading-tight overflow-hidden pointer-events-none"
                    style={{
                      color: ann.color || '#0F172A',
                      fontSize: 'clamp(11px, 2vw, 18px)',
                    }}
                  >
                    {ann.text}
                  </div>
                )}
                {ann.type === 'check' && (
                  <Check
                    className="w-full h-full pointer-events-none"
                    style={{ color: ann.color || '#15803D' }}
                  />
                )}
              </div>

              {/* Transform Handles & Floating Mini-Toolbar when Selected */}
              {isSelected && (
                <>
                  {/* Top Rotation Handle */}
                  <div
                    className="absolute -top-8 left-1/2 -translate-x-1/2 flex flex-col items-center pointer-events-auto"
                    style={{ touchAction: 'none' }}
                  >
                    <button
                      type="button"
                      aria-label="تدوير العنصر"
                      onPointerDown={(e) => startRotate(e, ann)}
                      onPointerMove={handlePointerMove}
                      onPointerUp={handlePointerUp}
                      onPointerCancel={handlePointerUp}
                      style={{ touchAction: 'none' }}
                      className="w-7 h-7 rounded-full bg-white dark:bg-slate-800 border-2 border-cyan-500 text-cyan-600 dark:text-cyan-400 shadow-md flex items-center justify-center cursor-grab active:cursor-grabbing touch-none"
                    >
                      <RotateCw className="w-3.5 h-3.5" />
                    </button>
                    <div className="w-0.5 h-2 bg-cyan-500" />
                  </div>

                  {rotatingAngle !== null && (
                    <div className="absolute -top-14 left-1/2 -translate-x-1/2 px-2 py-0.5 rounded-md bg-slate-900 text-white text-[10px] font-mono-num whitespace-nowrap pointer-events-none">
                      {rotatingAngle}°
                    </div>
                  )}

                  {/* 4 Corner Resize Handles with generous touch hit areas */}
                  {(
                    [
                      { dir: 'nw', pos: '-top-3.5 -left-3.5 cursor-nwse-resize' },
                      { dir: 'ne', pos: '-top-3.5 -right-3.5 cursor-nesw-resize' },
                      { dir: 'sw', pos: '-bottom-3.5 -left-3.5 cursor-nesw-resize' },
                      { dir: 'se', pos: '-bottom-3.5 -right-3.5 cursor-nwse-resize' },
                    ] as const
                  ).map((c) => (
                    <button
                      key={c.dir}
                      type="button"
                      aria-label={`تغيير الحجم ${c.dir}`}
                      onPointerDown={(e) => startResize(e, ann, c.dir)}
                      onPointerMove={handlePointerMove}
                      onPointerUp={handlePointerUp}
                      onPointerCancel={handlePointerUp}
                      style={{ touchAction: 'none' }}
                      className={`absolute ${c.pos} w-7 h-7 flex items-center justify-center touch-none`}
                    >
                      <span className="w-3.5 h-3.5 rounded-full bg-cyan-500 border-2 border-white shadow" />
                    </button>
                  ))}

                  {/* Quick Floating Mini-Toolbar (counter-rotated so controls stay level) */}
                  <div
                    onPointerDown={(e) => e.stopPropagation()}
                    style={{
                      transform: ann.rotation ? `rotate(${-ann.rotation}deg)` : undefined,
                    }}
                    className={`absolute ${
                      toolbarBelow ? 'top-[calc(100%+18px)]' : 'bottom-[calc(100%+42px)]'
                    } left-1/2 -translate-x-1/2 z-30 flex items-center gap-1 px-2 py-1.5 rounded-2xl bg-slate-900/95 dark:bg-slate-100 text-white dark:text-slate-900 shadow-xl whitespace-nowrap`}
                  >
                    <button
                      type="button"
                      onClick={() => onDuplicate(ann)}
                      title="تكرار"
                      aria-label="تكرار"
                      className="min-h-[32px] min-w-[32px] flex items-center justify-center rounded-lg hover:bg-white/15 dark:hover:bg-slate-900/10"
                    >
                      <Copy className="w-3.5 h-3.5" />
                    </button>

                    <div className="flex items-center gap-1 px-1.5 border-x border-white/15 dark:border-slate-300">
                      <span className="text-[10px] font-bold">شفافية</span>
                      <input
                        type="range"
                        min={20}
                        max={100}
                        value={Math.round(opacity * 100)}
                        onChange={(e) => {
                          const val = Number(e.target.value) / 100;
                          onChange((prev) =>
                            prev.map((a) => (a.id === ann.id ? { ...a, opacity: val } : a))
                          );
                        }}
                        className="w-14 accent-sky-400 dark:accent-blue-600"
                      />
                    </div>

                    <button
                      type="button"
                      onClick={() => onBringToFront(ann.id)}
                      title="إحضار للمقدمة"
                      aria-label="إحضار للمقدمة"
                      className="min-h-[32px] min-w-[32px] flex items-center justify-center rounded-lg hover:bg-white/15 dark:hover:bg-slate-900/10"
                    >
                      <Layers className="w-3.5 h-3.5" />
                    </button>

                    <button
                      type="button"
                      onClick={() => onDelete(ann.id)}
                      title="حذف"
                      aria-label="حذف"
                      className="min-h-[32px] min-w-[32px] flex items-center justify-center rounded-lg text-rose-400 dark:text-rose-600 hover:bg-rose-500/20"
                    >
                      <Trash2 className="w-3.5 h-3.5" />
                    </button>
                  </div>
                </>
              )}
            </div>
          );
        })}
    </>
  );
};
