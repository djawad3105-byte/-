import React, { useEffect, useRef, useState } from 'react';
import { renderAsync } from 'docx-preview';
import JSZip from 'jszip';
import { AlertCircle, FileEdit, Loader2 } from 'lucide-react';
import { PlacedAnnotation } from '../types/document';
import { injectAnnotationsIntoDocxBuffer } from '../utils/wordEngine';
import { TransformOverlay } from './TransformOverlay';

interface PageAnchoredOverlay {
  b64: string;
  posXPt: number;
  posYPt: number;
  cxPt: number;
  cyPt: number;
}

async function extractPageAnchoredOverlays(docxBuf: ArrayBuffer): Promise<PageAnchoredOverlay[]> {
  try {
    const zip = await JSZip.loadAsync(docxBuf.slice(0));
    const docXml = await zip.file('word/document.xml')?.async('string');
    if (!docXml || !docXml.includes('<wp:wrapNone')) return [];
    const relsXml = (await zip.file('word/_rels/document.xml.rels')?.async('string')) || '';
    const relMap = new Map<string, string>();
    for (const m of relsXml.matchAll(/<Relationship\b([^>]*)\/?>/g)) {
      const attrs = m[1];
      const idM = attrs.match(/\bId="([^"]+)"/);
      const targetM = attrs.match(/\bTarget="([^"]+)"/);
      if (idM && targetM) relMap.set(idM[1], targetM[1]);
    }

    const out: PageAnchoredOverlay[] = [];
    for (const m of docXml.matchAll(/<wp:anchor\b[\s\S]*?<\/wp:anchor>/g)) {
      const block = m[0];
      if (!block.includes('<wp:wrapNone')) continue;
      if (!block.includes('<pic:pic')) continue;
      if (
        !/<wp:positionH\b[^>]*relativeFrom="page"/.test(block) ||
        !/<wp:positionV\b[^>]*relativeFrom="page"/.test(block)
      ) {
        continue;
      }
      const posHM = block.match(/<wp:positionH\b[^>]*>[\s\S]*?<wp:posOffset>(-?\d+)<\/wp:posOffset>/);
      const posVM = block.match(/<wp:positionV\b[^>]*>[\s\S]*?<wp:posOffset>(-?\d+)<\/wp:posOffset>/);
      const extM = block.match(/<wp:extent\b[^>]*\bcx="(\d+)"[^>]*\bcy="(\d+)"/);
      const blipM = block.match(/<a:blip\b[^>]*\br:embed="([^"]+)"/);
      if (!posHM || !posVM || !extM || !blipM) continue;

      const relTarget = relMap.get(blipM[1]);
      if (!relTarget) continue;
      const mediaPath = relTarget.startsWith('word/') ? relTarget : `word/${relTarget.replace(/^\/+/, '')}`;
      const mediaFile = zip.file(mediaPath);
      if (!mediaFile) continue;
      const b64 = await mediaFile.async('base64');
      out.push({
        b64,
        posXPt: Number(posHM[1]) / 12700,
        posYPt: Number(posVM[1]) / 12700,
        cxPt: Number(extM[1]) / 12700,
        cyPt: Number(extM[2]) / 12700,
      });
    }
    return out;
  } catch {
    return [];
  }
}

interface DocxLayoutStageProps {
  docId: string;
  docxBuffer: ArrayBuffer;
  annotations: PlacedAnnotation[];
  selectedAnnId: string | null;
  activePageIdx: number;
  onActivePageChange: (pageIdx: number) => void;
  onSelectAnn: (id: string | null) => void;
  onChangeAnnotations: (updater: (prev: PlacedAnnotation[]) => PlacedAnnotation[]) => void;
  onDuplicateAnn: (ann: PlacedAnnotation) => void;
  onBringToFrontAnn: (id: string) => void;
  onDeleteAnn: (id: string) => void;
  onSwitchToEditMode: () => void;
}

interface RenderedDocxPageMeta {
  index: number;
  widthPx: number;
  heightPx: number;
  sectionEl: HTMLElement;
}

const PageCanvasSlot: React.FC<{
  meta: RenderedDocxPageMeta;
  totalPages: number;
  scale: number;
  isActive: boolean;
  annotations: PlacedAnnotation[];
  selectedAnnId: string | null;
  onActivatePage: () => void;
  onSelectAnn: (id: string | null) => void;
  onChangeAnnotations: (updater: (prev: PlacedAnnotation[]) => PlacedAnnotation[]) => void;
  onDuplicateAnn: (ann: PlacedAnnotation) => void;
  onBringToFrontAnn: (id: string) => void;
  onDeleteAnn: (id: string) => void;
}> = ({
  meta,
  totalPages,
  scale,
  isActive,
  annotations,
  selectedAnnId,
  onActivatePage,
  onSelectAnn,
  onChangeAnnotations,
  onDuplicateAnn,
  onBringToFrontAnn,
  onDeleteAnn,
}) => {
  const overlayRef = useRef<HTMLDivElement>(null);
  const sectionHostRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    const host = sectionHostRef.current;
    if (!host) return;
    host.innerHTML = '';
    host.appendChild(meta.sectionEl);
  }, [meta.sectionEl]);

  const scaledW = Math.max(120, Math.round(meta.widthPx * scale));
  const scaledH = Math.max(160, Math.round(meta.heightPx * scale));

  return (
    <div className="flex flex-col items-center gap-2 w-full">
      {totalPages > 1 && (
        <div className="text-[11px] font-bold font-mono-num text-slate-600 dark:text-slate-300">
          صفحة {meta.index + 1} من {totalPages}
        </div>
      )}
      <div
        ref={overlayRef}
        dir="ltr"
        onPointerDown={(e) => {
          onActivatePage();
          if (
            selectedAnnId !== null &&
            (e.target === overlayRef.current || sectionHostRef.current?.contains(e.target as Node))
          ) {
            onSelectAnn(null);
          }
        }}
        style={{ width: `${scaledW}px`, height: `${scaledH}px` }}
        className={`relative bg-white rounded-lg shadow-xl overflow-visible select-none transition-shadow ${
          isActive
            ? 'ring-2 ring-cyan-500/45'
            : 'border border-slate-200 dark:border-slate-700'
        }`}
      >
        {/* Scaled faithful Word section page */}
        <div
          ref={sectionHostRef}
          style={{
            width: `${meta.widthPx}px`,
            height: `${meta.heightPx}px`,
            transform: `scale(${scale})`,
            transformOrigin: 'top left',
          }}
          className="absolute top-0 left-0 pointer-events-none overflow-hidden rounded-lg bg-white text-slate-900"
        />

        {/* Interactive 1:1 Touch/Mouse Signatures & Annotations Overlay */}
        <TransformOverlay
          containerRef={overlayRef}
          annotations={annotations}
          selectedId={selectedAnnId}
          onSelect={onSelectAnn}
          onChange={onChangeAnnotations}
          onDuplicate={onDuplicateAnn}
          onBringToFront={onBringToFrontAnn}
          onDelete={onDeleteAnn}
        />
      </div>
    </div>
  );
};

export const DocxLayoutStage: React.FC<DocxLayoutStageProps> = ({
  docId,
  docxBuffer,
  annotations,
  selectedAnnId,
  activePageIdx,
  onActivePageChange,
  onSelectAnn,
  onChangeAnnotations,
  onDuplicateAnn,
  onBringToFrontAnn,
  onDeleteAnn,
  onSwitchToEditMode,
}) => {
  const stageContainerRef = useRef<HTMLDivElement>(null);
  const styleHostRef = useRef<HTMLDivElement>(null);
  const [containerW, setContainerW] = useState(720);
  const [pages, setPages] = useState<RenderedDocxPageMeta[]>([]);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState(false);

  useEffect(() => {
    const el = stageContainerRef.current;
    if (!el) return;
    const updateWidth = () => {
      const w = el.clientWidth;
      if (w > 0) setContainerW(w);
    };
    updateWidth();
    const ro = new ResizeObserver(updateWidth);
    ro.observe(el);
    return () => ro.disconnect();
  }, []);

  useEffect(() => {
    let cancelled = false;

    async function renderDocx() {
      setLoading(true);
      setError(false);
      try {
        // Strip only current session's MostanadatiSig_ drawings so prior signers stay visible
        const cleanBuf = await injectAnnotationsIntoDocxBuffer(docxBuffer, [], docId);
        if (cancelled) return;

        const pageAnchoredOverlays = await extractPageAnchoredOverlays(cleanBuf);
        if (cancelled) return;

        const scratch = document.createElement('div');
        scratch.style.position = 'fixed';
        scratch.style.left = '-99999px';
        scratch.style.top = '0';
        scratch.style.visibility = 'hidden';
        scratch.style.pointerEvents = 'none';
        scratch.dir = 'ltr';
        document.body.appendChild(scratch);

        const styleTarget = styleHostRef.current;
        if (styleTarget) styleTarget.innerHTML = '';

        try {
          await renderAsync(cleanBuf, scratch, styleTarget || undefined, {
            inWrapper: false,
            ignoreWidth: false,
            ignoreHeight: false,
            ignoreFonts: false,
            breakPages: true,
            renderHeaders: true,
            renderFooters: true,
            renderFootnotes: true,
            renderEndnotes: true,
            useBase64URL: true,
            className: 'mostanadati-docx',
          });

          if (cancelled) return;

          const sections = Array.from(scratch.querySelectorAll('section')) as HTMLElement[];

          // Align prior-session page-anchored floating signatures accurately to their page <section>
          if (pageAnchoredOverlays.length > 0) {
            const consumed = new Set<number>();
            for (const sec of sections) {
              const imgs = Array.from(sec.querySelectorAll('img')) as HTMLImageElement[];
              for (const img of imgs) {
                const ovIdx = pageAnchoredOverlays.findIndex(
                  (ov, idx) => !consumed.has(idx) && img.src.includes(ov.b64)
                );
                if (ovIdx === -1) continue;
                const ov = pageAnchoredOverlays[ovIdx];
                const wrapper = img.parentElement;
                if (
                  wrapper &&
                  wrapper.tagName === 'DIV' &&
                  wrapper.style.width === '0px' &&
                  wrapper.style.height === '0px'
                ) {
                  consumed.add(ovIdx);
                  wrapper.style.position = 'absolute';
                  wrapper.style.left = `${ov.posXPt}pt`;
                  wrapper.style.top = `${ov.posYPt}pt`;
                  wrapper.style.width = `${ov.cxPt}pt`;
                  wrapper.style.height = `${ov.cyPt}pt`;
                  wrapper.style.zIndex = '25';
                  wrapper.style.pointerEvents = 'none';
                  img.style.position = 'static';
                  img.style.left = '0';
                  img.style.top = '0';
                  img.style.width = '100%';
                  img.style.height = '100%';
                  img.style.display = 'block';
                  sec.appendChild(wrapper);
                }
              }
            }
          }

          const parsedPages: RenderedDocxPageMeta[] = sections.map((sec, idx) => {
            const rect = sec.getBoundingClientRect();
            const widthPx = Math.max(400, Math.round(rect.width || sec.offsetWidth || 794));
            const heightPx = Math.max(500, Math.round(rect.height || sec.offsetHeight || 1123));
            sec.style.margin = '0';
            sec.style.boxShadow = 'none';
            return {
              index: idx,
              widthPx,
              heightPx,
              sectionEl: sec,
            };
          });

          if (parsedPages.length === 0) {
            setError(true);
          } else {
            setPages(parsedPages);
          }
        } finally {
          scratch.remove();
        }
      } catch {
        if (!cancelled) setError(true);
      } finally {
        if (!cancelled) setLoading(false);
      }
    }

    void renderDocx();
    return () => {
      cancelled = true;
    };
  }, [docId, docxBuffer]);

  return (
    <div className="rounded-3xl bg-slate-200/70 dark:bg-slate-900/90 border border-slate-200 dark:border-slate-800 p-3 md:p-6">
      <div ref={styleHostRef} aria-hidden="true" />
      <div ref={stageContainerRef} className="w-full flex flex-col items-center gap-5">
        {loading ? (
          <div className="py-24 flex flex-col items-center gap-3 text-slate-600 dark:text-slate-300">
            <Loader2 className="w-7 h-7 animate-spin text-cyan-500" />
            <span className="text-xs font-bold">جارٍ عرض مستند Word بتخطيطه الأصلي الدقيق...</span>
          </div>
        ) : error ? (
          <div className="py-16 px-4 text-center space-y-3">
            <AlertCircle className="w-9 h-9 mx-auto text-amber-500" />
            <p className="text-xs font-bold text-slate-700 dark:text-slate-200">
              تعذر عرض التخطيط البصري لهذا الملف — يمكنك التوقيع والتحرير عبر وضع النصوص
            </p>
            <button
              type="button"
              onClick={onSwitchToEditMode}
              className="min-h-[44px] px-4 rounded-xl bg-cyan-500 text-slate-950 text-xs font-bold inline-flex items-center gap-2 hover:bg-cyan-400"
            >
              <FileEdit className="w-4 h-4" />
              <span>فتح محرر النصوص</span>
            </button>
          </div>
        ) : (
          pages.map((meta) => {
            const availW = Math.max(260, Math.min(containerW, 794));
            const scale = Math.min(1, availW / meta.widthPx);
            const pageAnns = annotations.filter((a) => (a.pageIndex || 0) === meta.index);
            return (
              <PageCanvasSlot
                key={`${docId}-p-${meta.index}`}
                meta={meta}
                totalPages={pages.length}
                scale={scale}
                isActive={activePageIdx === meta.index}
                annotations={pageAnns}
                selectedAnnId={selectedAnnId}
                onActivatePage={() => onActivePageChange(meta.index)}
                onSelectAnn={onSelectAnn}
                onChangeAnnotations={onChangeAnnotations}
                onDuplicateAnn={onDuplicateAnn}
                onBringToFrontAnn={onBringToFrontAnn}
                onDeleteAnn={onDeleteAnn}
              />
            );
          })
        )}
      </div>
    </div>
  );
};
