import React, { useCallback, useEffect, useRef, useState } from 'react';
import {
  Calendar,
  Check,
  CheckSquare,
  ChevronLeft,
  ChevronRight,
  Download,
  Edit3,
  Eye,
  FileDown,
  FileEdit,
  FileText,
  Highlighter,
  MousePointer,
  Pen,
  PenTool,
  RotateCw,
  Save,
  Scissors,
  Trash2,
  Type,
  X,
} from 'lucide-react';
import {
  AnnotationTool,
  PlacedAnnotation,
  SavedSignature,
  StoredDocument,
} from '../types/document';
import {
  deletePdfPage,
  flattenAnnotationsToPdf,
  renderPdfPages,
  RenderedPdfPage,
  rotatePdfPage,
  splitPdfPages,
} from '../utils/pdfEngine';
import {
  getDocumentHtmlAndText,
  renderHtmlToPdfBuffer,
  renderWordTemplateToPdfBuffer,
} from '../utils/converterEngine';
import {
  analyzeWordHtmlDiff,
  applyInPlaceDocxTextEdits,
  htmlToDocxBuffer,
  htmlToLegacyDocBuffer,
  htmlToPlainText,
  htmlToRtfString,
  injectAnnotationsIntoDocxBuffer,
} from '../utils/wordEngine';
import { downloadArrayBuffer, getMimeTypeForFormat } from '../utils/fileHelpers';
import { BottomSheet } from './BottomSheet';
import { DocxLayoutStage } from './DocxLayoutStage';
import { SignatureModal } from './SignatureModal';
import { TransformOverlay } from './TransformOverlay';
import { WordRichEditor } from './WordRichEditor';

interface DocumentEditorProps {
  documents: StoredDocument[];
  activeDoc: StoredDocument | null;
  onSelectDoc: (doc: StoredDocument) => void;
  onUpdateDocument: (doc: StoredDocument) => Promise<void>;
  onCreateDocument: (doc: StoredDocument) => Promise<void>;
  onRenameDocument: (id: string, newName: string) => Promise<void>;
  signatures: SavedSignature[];
  onSaveSignature: (sig: SavedSignature) => Promise<void>;
  onDeleteSignature: (id: string) => Promise<void>;
  onNotify: (
    text: string,
    tone?: 'success' | 'error' | 'info',
    actionLabel?: string,
    onAction?: () => void
  ) => void;
}

export const DocumentEditor: React.FC<DocumentEditorProps> = ({
  documents,
  activeDoc,
  onSelectDoc,
  onUpdateDocument,
  onCreateDocument,
  onRenameDocument,
  signatures,
  onSaveSignature,
  onDeleteSignature,
  onNotify,
}) => {
  const [renderedPages, setRenderedPages] = useState<RenderedPdfPage[]>([]);
  const [currentPageIdx, setCurrentPageIdx] = useState(0);
  const [loadingPdf, setLoadingPdf] = useState(false);

  const [tool, setTool] = useState<AnnotationTool>('select');
  const [annotations, setAnnotations] = useState<PlacedAnnotation[]>([]);
  const [selectedAnnId, setSelectedAnnId] = useState<string | null>(null);
  const [sigModalOpen, setSigModalOpen] = useState(false);
  const [splitModalOpen, setSplitModalOpen] = useState(false);
  const [splitFrom, setSplitFrom] = useState(1);
  const [splitTo, setSplitTo] = useState(1);
  const [busy, setBusy] = useState(false);

  // Word rich editor & layout view state
  const [wordViewMode, setWordViewMode] = useState<'layout' | 'edit'>('layout');
  const [docxPageIdx, setDocxPageIdx] = useState(0);
  const [wordHtml, setWordHtml] = useState('');
  const [wordContentVersion, setWordContentVersion] = useState(0);
  const [docxTemplateBuf, setDocxTemplateBuf] = useState<ArrayBuffer | null>(null);
  const [renamingDoc, setRenamingDoc] = useState(false);
  const [renameDraft, setRenameDraft] = useState('');
  const wordEditorRef = useRef<HTMLDivElement>(null);

  // Draft persistence & active document tracking refs
  const loadedDocIdRef = useRef<string | null>(null);
  const draftDocRef = useRef<StoredDocument | null>(null);
  const docxTemplateRef = useRef<ArrayBuffer | null>(null);
  const initialWordHtmlRef = useRef('');
  const latestWordHtmlRef = useRef('');
  const latestAnnotationsRef = useRef<PlacedAnnotation[]>([]);
  const wordBodyEditedRef = useRef(false);
  const dirtyDraftRef = useRef(false);
  const autoSaveTimerRef = useRef<number | null>(null);

  // Freehand draw ref on PDF page
  const pageContainerRef = useRef<HTMLDivElement>(null);
  const drawIdRef = useRef<string | null>(null);

  const flushDraftSave = useCallback(async () => {
    if (autoSaveTimerRef.current) {
      window.clearTimeout(autoSaveTimerRef.current);
      autoSaveTimerRef.current = null;
    }
    const doc = draftDocRef.current;
    if (!doc || !dirtyDraftRef.current) return;
    dirtyDraftRef.current = false;

    const currentAnns = latestAnnotationsRef.current;
    if (doc.format === 'pdf') {
      await onUpdateDocument({
        ...doc,
        annotations: currentAnns,
        updatedAt: Date.now(),
      });
      return;
    }

    const editedHtml = latestWordHtmlRef.current;
    const plain = htmlToPlainText(editedHtml);
    const hasSig = currentAnns.some((a) => a.type === 'signature');
    if (doc.format === 'docx') {
      const sourceBin = doc.originalBinaryData || doc.binaryData;
      const diff = wordBodyEditedRef.current
        ? analyzeWordHtmlDiff(initialWordHtmlRef.current, editedHtml)
        : {
            mode: 'unchanged' as const,
            deletedLines: [],
            deletedImageCount: 0,
            ops: [],
            beforeLines: [],
            afterLines: [],
          };

      let nextBinary = doc.binaryData;
      let preservedOriginal = doc.originalBinaryData || doc.binaryData;
      if (diff.mode === 'in_place_ops') {
        const cleanOrig = await applyInPlaceDocxTextEdits(
          sourceBin,
          diff.ops,
          diff.beforeLines,
          diff.afterLines,
          [],
          diff.deletedImageCount,
          doc.id
        );
        preservedOriginal = cleanOrig;
        nextBinary =
          currentAnns.length > 0
            ? await injectAnnotationsIntoDocxBuffer(cleanOrig, currentAnns, doc.id)
            : cleanOrig;
        docxTemplateRef.current = cleanOrig;
        if (draftDocRef.current?.id === doc.id) {
          initialWordHtmlRef.current = editedHtml;
          wordBodyEditedRef.current = latestWordHtmlRef.current !== editedHtml;
        }
      } else if (diff.mode === 'modified') {
        preservedOriginal = undefined as unknown as ArrayBuffer;
      }

      await onUpdateDocument({
        ...doc,
        binaryData: nextBinary,
        originalBinaryData: diff.mode === 'modified' ? undefined : preservedOriginal,
        size: nextBinary.byteLength,
        htmlContent: editedHtml,
        plainText: plain,
        annotations: currentAnns,
        signed: doc.signed || hasSig,
        updatedAt: Date.now(),
      });
      return;
    }

    if (doc.format === 'doc') {
      const sourceTemplate = doc.templateDocxData || docxTemplateRef.current;
      const diff = wordBodyEditedRef.current
        ? analyzeWordHtmlDiff(initialWordHtmlRef.current, editedHtml)
        : {
            mode: 'unchanged' as const,
            deletedLines: [],
            deletedImageCount: 0,
            ops: [],
            beforeLines: [],
            afterLines: [],
          };

      let nextTemplate = sourceTemplate;
      if (diff.mode === 'in_place_ops' && sourceTemplate) {
        nextTemplate = await applyInPlaceDocxTextEdits(
          sourceTemplate,
          diff.ops,
          diff.beforeLines,
          diff.afterLines,
          [],
          diff.deletedImageCount,
          doc.id
        );
        if (draftDocRef.current?.id === doc.id) {
          initialWordHtmlRef.current = editedHtml;
          wordBodyEditedRef.current = latestWordHtmlRef.current !== editedHtml;
        }
      } else if (diff.mode === 'modified' || !nextTemplate) {
        nextTemplate = await htmlToDocxBuffer(editedHtml, [], doc.id);
        if (draftDocRef.current?.id === doc.id) {
          initialWordHtmlRef.current = editedHtml;
          wordBodyEditedRef.current = latestWordHtmlRef.current !== editedHtml;
        }
      }

      docxTemplateRef.current = nextTemplate || null;
      const rawOrig = doc.originalBinaryData || doc.binaryData;
      const keepRaw =
        diff.mode === 'unchanged' &&
        !wordBodyEditedRef.current &&
        currentAnns.length === 0 &&
        rawOrig.byteLength === doc.binaryData.byteLength;
      const nextBinary = keepRaw
        ? rawOrig.slice(0)
        : await htmlToLegacyDocBuffer(editedHtml, currentAnns);

      await onUpdateDocument({
        ...doc,
        binaryData: nextBinary,
        originalBinaryData: rawOrig,
        templateDocxData: nextTemplate || undefined,
        size: nextBinary.byteLength,
        htmlContent: editedHtml,
        plainText: plain,
        annotations: currentAnns,
        signed: doc.signed || hasSig,
        updatedAt: Date.now(),
      });
      return;
    }

    await onUpdateDocument({
      ...doc,
      originalBinaryData: undefined,
      htmlContent: editedHtml,
      plainText: plain,
      annotations: currentAnns,
      signed: doc.signed || hasSig,
      updatedAt: Date.now(),
    });
  }, [onUpdateDocument]);

  const scheduleDraftSave = useCallback(() => {
    dirtyDraftRef.current = true;
    if (autoSaveTimerRef.current) {
      window.clearTimeout(autoSaveTimerRef.current);
    }
    autoSaveTimerRef.current = window.setTimeout(() => {
      void flushDraftSave();
    }, 450);
  }, [flushDraftSave]);

  const updateAnnotationsAndPersist = useCallback(
    (updater: React.SetStateAction<PlacedAnnotation[]>) => {
      setAnnotations((prev) => {
        const next = typeof updater === 'function' ? updater(prev) : updater;
        latestAnnotationsRef.current = next;
        return next;
      });
      scheduleDraftSave();
    },
    [scheduleDraftSave]
  );

  const handleWordHtmlChange = useCallback(
    (html: string) => {
      wordBodyEditedRef.current = true;
      latestWordHtmlRef.current = html;
      scheduleDraftSave();
    },
    [scheduleDraftSave]
  );

  const loadDocumentContent = useCallback(
    async (doc: StoredDocument, preservePageIdx = 0) => {
      if (autoSaveTimerRef.current) {
        window.clearTimeout(autoSaveTimerRef.current);
        autoSaveTimerRef.current = null;
      }
      dirtyDraftRef.current = false;
      wordBodyEditedRef.current = false;

      const initialAnns = doc.annotations ? [...doc.annotations] : [];
      latestAnnotationsRef.current = initialAnns;
      setAnnotations(initialAnns);
      setSelectedAnnId(null);
      setCurrentPageIdx(preservePageIdx);

      if (doc.format === 'pdf') {
        setLoadingPdf(true);
        try {
          const res = await renderPdfPages(doc.binaryData, 1.55);
          setRenderedPages(res.pages);
          setSplitFrom(1);
          setSplitTo(res.pageCount);
        } catch {
          onNotify('تعذر عرض صفحات ملف PDF', 'error');
        } finally {
          setLoadingPdf(false);
        }
      } else {
        setRenderedPages([]);
        setDocxPageIdx(0);
        const isTemplateWord = doc.format === 'docx' || doc.format === 'doc';
        setWordViewMode(isTemplateWord ? 'layout' : 'edit');
        if (doc.format === 'docx') {
          const tpl = doc.originalBinaryData || doc.binaryData;
          docxTemplateRef.current = tpl;
          setDocxTemplateBuf(tpl);
        } else {
          docxTemplateRef.current = doc.templateDocxData || null;
          setDocxTemplateBuf(doc.templateDocxData || null);
        }

        const parsed = await getDocumentHtmlAndText(doc);
        initialWordHtmlRef.current = parsed.html;
        latestWordHtmlRef.current = parsed.html;
        setWordHtml(parsed.html);
        setWordContentVersion((v) => v + 1);

        if (doc.format === 'doc') {
          const tpl =
            doc.templateDocxData ||
            parsed.templateDocxBuffer ||
            (await htmlToDocxBuffer(parsed.html, [], doc.id));
          docxTemplateRef.current = tpl;
          setDocxTemplateBuf(tpl);
        }
      }
    },
    [onNotify]
  );

  useEffect(() => {
    if (!activeDoc) {
      if (loadedDocIdRef.current !== null) {
        void flushDraftSave();
      }
      loadedDocIdRef.current = null;
      draftDocRef.current = null;
      return;
    }

    if (activeDoc.id === loadedDocIdRef.current) {
      draftDocRef.current = activeDoc;
      return;
    }

    if (loadedDocIdRef.current !== null && dirtyDraftRef.current) {
      void flushDraftSave();
    }

    loadedDocIdRef.current = activeDoc.id;
    draftDocRef.current = activeDoc;
    setRenamingDoc(false);
    void loadDocumentContent(activeDoc);
  }, [activeDoc, flushDraftSave, loadDocumentContent]);

  useEffect(() => {
    return () => {
      if (dirtyDraftRef.current) {
        void flushDraftSave();
      }
    };
  }, [flushDraftSave]);

  if (!activeDoc) {
    return (
      <div className="rounded-3xl bg-white dark:bg-[#131C31] border border-slate-200/80 dark:border-slate-800 p-8 text-center space-y-4">
        <FileText className="w-12 h-12 mx-auto text-slate-400" />
        <div>
          <h3 className="text-base font-bold text-slate-900 dark:text-slate-100">
            اختر مستنداً لفتحه في المحرر
          </h3>
          <p className="text-xs text-slate-500 dark:text-slate-400 mt-1">
            يمكنك التوقيع على ملفات PDF أو تعديل مستندات Word مباشرة.
          </p>
        </div>
        {documents.length > 0 && (
          <div className="flex flex-wrap justify-center gap-2 pt-2">
            {documents.slice(0, 4).map((d) => (
              <button
                key={d.id}
                type="button"
                onClick={() => onSelectDoc(d)}
                className="min-h-[44px] px-4 rounded-xl bg-blue-50 dark:bg-blue-950/60 text-blue-700 dark:text-blue-300 text-xs font-bold"
              >
                {d.name}
              </button>
            ))}
          </div>
        )}
      </div>
    );
  }

  const currentPdfPage = renderedPages[currentPageIdx] || null;
  const pageAnnotations = annotations.filter((a) => a.pageIndex === currentPageIdx);
  const selectedAnnotation = annotations.find((a) => a.id === selectedAnnId) || null;

  const findNonOverlappingPos = (
    pageIdx: number,
    width: number,
    height: number,
    candidates: Array<{ x: number; y: number }>
  ): { x: number; y: number } => {
    const existing = annotations.filter(
      (a) => (a.pageIndex || 0) === pageIdx && a.type !== 'draw'
    );
    const overlaps = (cx: number, cy: number) =>
      existing.some(
        (a) =>
          cx < a.x + a.width - 0.02 &&
          cx + width > a.x + 0.02 &&
          cy < a.y + a.height - 0.02 &&
          cy + height > a.y + 0.02
      );

    for (const c of candidates) {
      const cx = Math.max(0.04, Math.min(0.96 - width, c.x));
      const cy = Math.max(0.06, Math.min(0.94 - height, c.y));
      if (!overlaps(cx, cy)) return { x: cx, y: cy };
    }

    const base = candidates[0] || { x: 0.25, y: 0.55 };
    const step = existing.length;
    return {
      x: Math.max(0.05, Math.min(0.94 - width, (base.x + step * 0.07) % (0.9 - width))),
      y: Math.max(0.08, Math.min(0.92 - height, (base.y + step * 0.08) % (0.88 - height))),
    };
  };

  const insertSignatureOrStamp = (sig: SavedSignature) => {
    const id = `ann-${Date.now()}-${Math.random().toString(36).slice(2, 5)}`;
    const targetPage =
      activeDoc.format === 'pdf'
        ? currentPageIdx
        : (activeDoc.format === 'docx' || activeDoc.format === 'doc') && wordViewMode === 'layout'
        ? docxPageIdx
        : 0;
    const width = sig.kind === 'stamp' ? 0.28 : 0.34;
    const height = sig.kind === 'stamp' ? 0.14 : 0.13;
    const pos = findNonOverlappingPos(targetPage, width, height, [
      { x: 0.54, y: 0.68 },
      { x: 0.12, y: 0.68 },
      { x: 0.33, y: 0.55 },
      { x: 0.54, y: 0.48 },
      { x: 0.12, y: 0.48 },
      { x: 0.33, y: 0.78 },
    ]);
    const newAnn: PlacedAnnotation = {
      id,
      pageIndex: targetPage,
      type: 'signature',
      x: pos.x,
      y: pos.y,
      width,
      height,
      rotation: 0,
      opacity: 1,
      imageDataUrl: sig.dataUrl,
    };
    updateAnnotationsAndPersist((prev) => [...prev, newAnn]);
    setSelectedAnnId(id);
    setTool('select');
    onNotify(`تمت إضافة "${sig.name}" — اسحبها للموضع المطلوب أو أضف توقيعاً آخر`, 'info');
  };

  const handleDuplicateAnn = (ann: PlacedAnnotation) => {
    const id = `ann-${Date.now()}-${Math.random().toString(36).slice(2, 5)}`;
    const copy: PlacedAnnotation = {
      ...ann,
      id,
      x: Math.min(0.95 - ann.width, ann.x + 0.04),
      y: Math.min(0.95 - ann.height, ann.y + 0.04),
    };
    updateAnnotationsAndPersist((prev) => [...prev, copy]);
    setSelectedAnnId(id);
    onNotify('تم تكرار العنصر');
  };

  const handleBringToFrontAnn = (id: string) => {
    updateAnnotationsAndPersist((prev) => {
      const target = prev.find((a) => a.id === id);
      if (!target) return prev;
      return [...prev.filter((a) => a.id !== id), target];
    });
    onNotify('تم إحضار العنصر للمقدمة');
  };

  const handleDeleteAnn = (id: string) => {
    updateAnnotationsAndPersist((prev) => prev.filter((a) => a.id !== id));
    if (selectedAnnId === id) setSelectedAnnId(null);
  };

  const addQuickAnnotation = (kind: 'text' | 'highlight' | 'date' | 'check') => {
    const id = `ann-${Date.now()}-${Math.random().toString(36).slice(2, 5)}`;
    const targetPage =
      activeDoc.format === 'pdf'
        ? currentPageIdx
        : (activeDoc.format === 'docx' || activeDoc.format === 'doc') && wordViewMode === 'layout'
        ? docxPageIdx
        : 0;
    const todayStr = new Intl.DateTimeFormat('ar-EG', {
      year: 'numeric',
      month: '2-digit',
      day: '2-digit',
    }).format(new Date());

    const textPos = findNonOverlappingPos(targetPage, 0.42, 0.06, [
      { x: 0.25, y: 0.3 },
      { x: 0.25, y: 0.42 },
      { x: 0.14, y: 0.6 },
    ]);
    const datePos = findNonOverlappingPos(targetPage, 0.28, 0.055, [
      { x: 0.14, y: 0.78 },
      { x: 0.56, y: 0.78 },
      { x: 0.14, y: 0.2 },
    ]);
    const checkPos = findNonOverlappingPos(targetPage, 0.08, 0.06, [
      { x: 0.45, y: 0.45 },
      { x: 0.25, y: 0.45 },
      { x: 0.65, y: 0.45 },
    ]);
    const highlightPos = findNonOverlappingPos(targetPage, 0.55, 0.045, [
      { x: 0.2, y: 0.4 },
      { x: 0.2, y: 0.5 },
      { x: 0.2, y: 0.3 },
    ]);

    const base: PlacedAnnotation =
      kind === 'text'
        ? {
            id,
            pageIndex: targetPage,
            type: 'text',
            x: textPos.x,
            y: textPos.y,
            width: 0.42,
            height: 0.06,
            opacity: 1,
            color: '#0F172A',
            text: 'أدخل النص هنا',
            fontSize: 18,
          }
        : kind === 'date'
        ? {
            id,
            pageIndex: targetPage,
            type: 'date',
            x: datePos.x,
            y: datePos.y,
            width: 0.28,
            height: 0.055,
            opacity: 1,
            color: '#1D4ED8',
            text: `التاريخ: ${todayStr}`,
            fontSize: 16,
          }
        : kind === 'check'
        ? {
            id,
            pageIndex: targetPage,
            type: 'check',
            x: checkPos.x,
            y: checkPos.y,
            width: 0.08,
            height: 0.06,
            opacity: 1,
            color: '#15803D',
          }
        : {
            id,
            pageIndex: targetPage,
            type: 'highlight',
            x: highlightPos.x,
            y: highlightPos.y,
            width: 0.55,
            height: 0.045,
            opacity: 1,
            color: '#FDE047',
          };

    updateAnnotationsAndPersist((prev) => [...prev, base]);
    setSelectedAnnId(id);
    setTool('select');
  };

  const handlePagePointerDown = (e: React.PointerEvent<HTMLDivElement>) => {
    if (!pageContainerRef.current) return;
    if (tool === 'draw') {
      pageContainerRef.current.setPointerCapture(e.pointerId);
      const rect = pageContainerRef.current.getBoundingClientRect();
      const nx = Math.max(0, Math.min(1, (e.clientX - rect.left) / rect.width));
      const ny = Math.max(0, Math.min(1, (e.clientY - rect.top) / rect.height));
      const id = `draw-${Date.now()}`;
      const newDraw: PlacedAnnotation = {
        id,
        pageIndex: currentPageIdx,
        type: 'draw',
        x: 0,
        y: 0,
        width: 1,
        height: 1,
        color: '#1D4ED8',
        strokeWidth: 2.8,
        points: [{ x: nx, y: ny }],
      };
      updateAnnotationsAndPersist((prev) => [...prev, newDraw]);
      drawIdRef.current = id;
      return;
    }

    if (
      e.target === pageContainerRef.current ||
      (e.target as HTMLElement).dataset.pageCanvas === 'true'
    ) {
      setSelectedAnnId(null);
    }
  };

  const handlePagePointerMove = (e: React.PointerEvent<HTMLDivElement>) => {
    if (!drawIdRef.current || !pageContainerRef.current) return;
    const rect = pageContainerRef.current.getBoundingClientRect();
    const nx = Math.max(0, Math.min(1, (e.clientX - rect.left) / rect.width));
    const ny = Math.max(0, Math.min(1, (e.clientY - rect.top) / rect.height));
    const targetId = drawIdRef.current;
    updateAnnotationsAndPersist((prev) =>
      prev.map((a) =>
        a.id === targetId
          ? { ...a, points: [...(a.points || []), { x: nx, y: ny }] }
          : a
      )
    );
  };

  const handlePagePointerUp = () => {
    drawIdRef.current = null;
  };

  const handleRotateCurrentPage = async () => {
    if (activeDoc.format !== 'pdf') return;
    setBusy(true);
    try {
      const updated = await rotatePdfPage(activeDoc.binaryData, currentPageIdx, 90);
      const nextDoc: StoredDocument = {
        ...activeDoc,
        binaryData: updated,
        size: updated.byteLength,
        annotations,
        updatedAt: Date.now(),
      };
      draftDocRef.current = nextDoc;
      await onUpdateDocument(nextDoc);
      await loadDocumentContent(nextDoc, currentPageIdx);
      onNotify('تم تدوير الصفحة 90 درجة');
    } finally {
      setBusy(false);
    }
  };

  const handleDeleteCurrentPage = async () => {
    if (activeDoc.format !== 'pdf' || renderedPages.length <= 1) return;
    setBusy(true);
    try {
      const updated = await deletePdfPage(activeDoc.binaryData, currentPageIdx);
      const nextPageIdx = Math.min(currentPageIdx, Math.max(0, renderedPages.length - 2));
      const nextDoc: StoredDocument = {
        ...activeDoc,
        binaryData: updated,
        size: updated.byteLength,
        pageCount: Math.max(1, (activeDoc.pageCount || renderedPages.length) - 1),
        annotations: annotations.filter((a) => a.pageIndex !== currentPageIdx),
        updatedAt: Date.now(),
      };
      draftDocRef.current = nextDoc;
      await onUpdateDocument(nextDoc);
      await loadDocumentContent(nextDoc, nextPageIdx);
      onNotify('تم حذف الصفحة بنجاح');
    } catch (err) {
      onNotify((err as Error).message || 'تعذر حذف الصفحة', 'error');
    } finally {
      setBusy(false);
    }
  };

  const handleSplitPdf = async () => {
    if (activeDoc.format !== 'pdf') return;
    setBusy(true);
    try {
      const newBuf = await splitPdfPages(activeDoc.binaryData, splitFrom, splitTo);
      const base = activeDoc.name.replace(/\.pdf$/i, '');
      const count = Math.max(1, splitTo - splitFrom + 1);
      const newDoc: StoredDocument = {
        id: `split-${Date.now()}`,
        name: `${base} (${splitFrom}-${splitTo}).pdf`,
        format: 'pdf',
        size: newBuf.byteLength,
        pageCount: count,
        createdAt: Date.now(),
        updatedAt: Date.now(),
        binaryData: newBuf,
      };
      await onCreateDocument(newDoc);
      setSplitModalOpen(false);
      onNotify(`تم تقسيم واستخراج ${count} صفحة في ملف جديد`);
    } finally {
      setBusy(false);
    }
  };

  const handleFlattenAndSavePdf = async () => {
    if (activeDoc.format !== 'pdf') return;
    setBusy(true);
    try {
      if (autoSaveTimerRef.current) {
        window.clearTimeout(autoSaveTimerRef.current);
        autoSaveTimerRef.current = null;
      }
      dirtyDraftRef.current = false;

      const flattened =
        annotations.length > 0
          ? await flattenAnnotationsToPdf(activeDoc.binaryData, annotations)
          : activeDoc.binaryData;
      const hasSig = annotations.some((a) => a.type === 'signature');
      const nextDoc: StoredDocument = {
        ...activeDoc,
        binaryData: flattened,
        size: flattened.byteLength,
        plainText: activeDoc.plainText,
        signed: activeDoc.signed || hasSig,
        annotations: [],
        updatedAt: Date.now(),
      };
      draftDocRef.current = nextDoc;
      await onUpdateDocument(nextDoc);
      await loadDocumentContent(nextDoc, currentPageIdx);
      onNotify('تم حفظ وتثبيت التوقيعات والتعديلات بدقة داخل ملف PDF');
    } finally {
      setBusy(false);
    }
  };

  const buildWordDocumentBuffer = async (editedHtml: string): Promise<{
    signedBuffer: ArrayBuffer;
    preservedOriginal?: ArrayBuffer;
    templateDocxData?: ArrayBuffer;
  }> => {
    const plain = htmlToPlainText(editedHtml);
    if (activeDoc.format === 'docx') {
      const sourceBin = activeDoc.originalBinaryData || activeDoc.binaryData;
      const diff = wordBodyEditedRef.current
        ? analyzeWordHtmlDiff(initialWordHtmlRef.current, editedHtml)
        : {
            mode: 'unchanged' as const,
            deletedLines: [],
            deletedImageCount: 0,
            ops: [],
            beforeLines: [],
            afterLines: [],
          };

      if (diff.mode === 'unchanged') {
        const cleanOrig = await injectAnnotationsIntoDocxBuffer(sourceBin, [], activeDoc.id);
        const signedBuffer = await injectAnnotationsIntoDocxBuffer(
          cleanOrig,
          annotations,
          activeDoc.id
        );
        return { signedBuffer, preservedOriginal: cleanOrig, templateDocxData: cleanOrig };
      }
      if (diff.mode === 'in_place_ops') {
        const cleanOrig = await applyInPlaceDocxTextEdits(
          sourceBin,
          diff.ops,
          diff.beforeLines,
          diff.afterLines,
          [],
          diff.deletedImageCount,
          activeDoc.id
        );
        const signedBuffer = await injectAnnotationsIntoDocxBuffer(
          cleanOrig,
          annotations,
          activeDoc.id
        );
        return { signedBuffer, preservedOriginal: cleanOrig, templateDocxData: cleanOrig };
      }
      const cleanTemplate = await htmlToDocxBuffer(editedHtml, [], activeDoc.id);
      const rebuilt =
        annotations.length > 0
          ? await injectAnnotationsIntoDocxBuffer(cleanTemplate, annotations, activeDoc.id)
          : cleanTemplate;
      return { signedBuffer: rebuilt, preservedOriginal: undefined, templateDocxData: cleanTemplate };
    }
    if (activeDoc.format === 'doc') {
      const sourceTemplate = activeDoc.templateDocxData || docxTemplateRef.current;
      const diff = wordBodyEditedRef.current
        ? analyzeWordHtmlDiff(initialWordHtmlRef.current, editedHtml)
        : {
            mode: 'unchanged' as const,
            deletedLines: [],
            deletedImageCount: 0,
            ops: [],
            beforeLines: [],
            afterLines: [],
          };

      let cleanTemplate = sourceTemplate || undefined;
      if (diff.mode === 'in_place_ops' && cleanTemplate) {
        cleanTemplate = await applyInPlaceDocxTextEdits(
          cleanTemplate,
          diff.ops,
          diff.beforeLines,
          diff.afterLines,
          [],
          diff.deletedImageCount,
          activeDoc.id
        );
      } else if (diff.mode === 'modified' || !cleanTemplate) {
        cleanTemplate = await htmlToDocxBuffer(editedHtml, [], activeDoc.id);
      }

      const rawOrig = activeDoc.originalBinaryData || activeDoc.binaryData;
      const keepRaw =
        diff.mode === 'unchanged' &&
        !wordBodyEditedRef.current &&
        annotations.length === 0 &&
        rawOrig.byteLength === activeDoc.binaryData.byteLength;
      const signedDocBuffer = keepRaw
        ? rawOrig.slice(0)
        : await htmlToLegacyDocBuffer(editedHtml, annotations);

      return {
        signedBuffer: signedDocBuffer,
        preservedOriginal: rawOrig,
        templateDocxData: cleanTemplate,
      };
    }
    if (activeDoc.format === 'rtf') {
      const bytes = new TextEncoder().encode(htmlToRtfString(editedHtml));
      return {
        signedBuffer: bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer,
      };
    }
    if (activeDoc.format === 'html') {
      const bytes = new TextEncoder().encode(editedHtml);
      return {
        signedBuffer: bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer,
      };
    }
    const bytes = new TextEncoder().encode(plain);
    return {
      signedBuffer: bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer,
    };
  };

  const handleSaveWordChanges = async (silent = false): Promise<StoredDocument | null> => {
    setBusy(true);
    try {
      if (autoSaveTimerRef.current) {
        window.clearTimeout(autoSaveTimerRef.current);
        autoSaveTimerRef.current = null;
      }
      dirtyDraftRef.current = false;

      const editedHtml = wordEditorRef.current
        ? wordEditorRef.current.innerHTML
        : latestWordHtmlRef.current;
      latestWordHtmlRef.current = editedHtml;
      const plain = htmlToPlainText(editedHtml);
      const { signedBuffer, preservedOriginal, templateDocxData } =
        await buildWordDocumentBuffer(editedHtml);
      if (preservedOriginal || templateDocxData) {
        initialWordHtmlRef.current = editedHtml;
        wordBodyEditedRef.current = false;
      }
      if (templateDocxData) {
        docxTemplateRef.current = templateDocxData;
        setDocxTemplateBuf(templateDocxData);
      }

      const hasSig = annotations.some((a) => a.type === 'signature');
      const nextDoc: StoredDocument = {
        ...activeDoc,
        binaryData: signedBuffer,
        originalBinaryData: preservedOriginal,
        templateDocxData: activeDoc.format === 'doc' ? templateDocxData : activeDoc.templateDocxData,
        size: signedBuffer.byteLength,
        htmlContent: editedHtml,
        plainText: plain,
        annotations,
        signed: activeDoc.signed || hasSig,
        updatedAt: Date.now(),
      };
      draftDocRef.current = nextDoc;
      await onUpdateDocument(nextDoc);
      if (!silent) {
        onNotify('تم حفظ تعديلات وتوقيعات مستند Word بدقة عالية');
      }
      return nextDoc;
    } finally {
      setBusy(false);
    }
  };

  const handleExportWordAsDocx = async () => {
    setBusy(true);
    try {
      const editedHtml = wordEditorRef.current
        ? wordEditorRef.current.innerHTML
        : latestWordHtmlRef.current;
      latestWordHtmlRef.current = editedHtml;
      const base = activeDoc.name.replace(/\.[^.]+$/, '');
      let docxBuf: ArrayBuffer;
      if (activeDoc.format === 'docx') {
        const { signedBuffer } = await buildWordDocumentBuffer(editedHtml);
        docxBuf = signedBuffer;
      } else if (activeDoc.format === 'doc') {
        const { templateDocxData } = await buildWordDocumentBuffer(editedHtml);
        const tpl = templateDocxData || docxTemplateRef.current || activeDoc.templateDocxData;
        docxBuf = tpl
          ? await injectAnnotationsIntoDocxBuffer(tpl, annotations, activeDoc.id)
          : await htmlToDocxBuffer(editedHtml, annotations, activeDoc.id);
      } else {
        docxBuf = await htmlToDocxBuffer(editedHtml, annotations, activeDoc.id);
      }
      downloadArrayBuffer(
        docxBuf,
        `${base}.docx`,
        'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
      );
      onNotify('تم تصدير مستند DOCX بكامل محتواه مع التوقيعات في مواضعها الدقيقة');
    } finally {
      setBusy(false);
    }
  };

  const handleExportWordToPdf = async () => {
    setBusy(true);
    try {
      const editedHtml = wordEditorRef.current
        ? wordEditorRef.current.innerHTML
        : latestWordHtmlRef.current;
      latestWordHtmlRef.current = editedHtml;
      const plain = htmlToPlainText(editedHtml);
      const hasSig = annotations.some((a) => a.type === 'signature');

      let latestDoc = activeDoc;
      if (dirtyDraftRef.current || wordBodyEditedRef.current) {
        const saved = await handleSaveWordChanges(true);
        if (saved) latestDoc = saved;
      }

      const docxTemplateForPdf =
        latestDoc.format === 'docx'
          ? latestDoc.originalBinaryData || latestDoc.binaryData
          : latestDoc.format === 'doc'
          ? docxTemplateRef.current || latestDoc.templateDocxData
          : undefined;

      const base = latestDoc.name.replace(/\.[^.]+$/, '');
      const pdfBuf = docxTemplateForPdf
        ? await renderWordTemplateToPdfBuffer(
            docxTemplateForPdf,
            editedHtml,
            base,
            annotations,
            latestDoc.id
          )
        : await renderHtmlToPdfBuffer(editedHtml, base, annotations);
      const newDoc: StoredDocument = {
        id: `word-pdf-${Date.now()}`,
        name: `${base}.pdf`,
        format: 'pdf',
        size: pdfBuf.byteLength,
        pageCount: 1,
        signed: hasSig,
        createdAt: Date.now(),
        updatedAt: Date.now(),
        binaryData: pdfBuf,
        plainText: plain,
        htmlContent: editedHtml,
      };
      await onCreateDocument(newDoc);
      downloadArrayBuffer(pdfBuf, newDoc.name, 'application/pdf');
      // Keep the editable Word document active so the user can continue editing text/signatures
      onNotify(
        'تم حفظ وتنزيل نسخة PDF مع التوقيعات — ما زلت في وضع تحرير Word',
        'success',
        'فتح PDF',
        () => onSelectDoc(newDoc)
      );
    } finally {
      setBusy(false);
    }
  };

  const handleSwitchWordMode = async (mode: 'layout' | 'edit') => {
    if (mode === wordViewMode) return;
    if (mode === 'layout' && wordEditorRef.current) {
      const editedHtml = wordEditorRef.current.innerHTML;
      latestWordHtmlRef.current = editedHtml;
      setWordHtml(editedHtml);
      if (wordBodyEditedRef.current) {
        await handleSaveWordChanges(true);
      }
    } else if (mode === 'edit') {
      setWordHtml(latestWordHtmlRef.current);
      setWordContentVersion((v) => v + 1);
    }
    setWordViewMode(mode);
  };

  const handleDownloadCurrentDoc = async () => {
    if (activeDoc.format === 'pdf') {
      const buf =
        annotations.length > 0
          ? await flattenAnnotationsToPdf(activeDoc.binaryData, annotations)
          : activeDoc.binaryData;
      downloadArrayBuffer(buf, activeDoc.name, getMimeTypeForFormat('pdf'));
      return;
    }
    const saved = await handleSaveWordChanges(true);
    const target = saved || activeDoc;
    downloadArrayBuffer(target.binaryData, target.name, getMimeTypeForFormat(target.format));
  };

  return (
    <div className="space-y-4 pb-28 md:pb-24">
      {/* Document switcher & Rename & Save/Export Header */}
      <div className="rounded-2xl bg-white dark:bg-[#0f1d2b] border border-slate-200/80 dark:border-slate-800 p-3 flex flex-wrap items-center justify-between gap-2.5">
        <div className="flex items-center gap-2 min-w-0 flex-1">
          {renamingDoc ? (
            <form
              onSubmit={async (e) => {
                e.preventDefault();
                const trimmed = renameDraft.trim();
                if (!trimmed) return;
                await onRenameDocument(activeDoc.id, trimmed);
                setRenamingDoc(false);
              }}
              className="flex items-center gap-1.5 flex-1 min-w-0 max-w-md"
            >
              <div className="flex items-center flex-1 min-w-0 h-11 px-3 rounded-xl bg-slate-50 dark:bg-[#0b1520] border border-cyan-500 focus-within:ring-2 focus-within:ring-cyan-500/30">
                <input
                  type="text"
                  value={renameDraft}
                  onChange={(e) => setRenameDraft(e.target.value)}
                  placeholder="اسم المستند الجديد"
                  autoFocus
                  className="flex-1 min-w-0 bg-transparent text-xs font-bold text-slate-900 dark:text-slate-100 focus:outline-none"
                />
                {activeDoc.name.includes('.') && (
                  <span
                    dir="ltr"
                    className="text-[11px] font-mono-num font-bold text-slate-400 shrink-0 pr-1.5"
                  >
                    .{activeDoc.name.split('.').pop()}
                  </span>
                )}
              </div>
              <button
                type="submit"
                aria-label="حفظ اسم المستند"
                className="min-h-[44px] min-w-[44px] flex items-center justify-center rounded-xl bg-cyan-500 text-slate-950 hover:bg-cyan-400 shrink-0"
              >
                <Check className="w-4 h-4" />
              </button>
              <button
                type="button"
                aria-label="إلغاء تعديل الاسم"
                onClick={() => setRenamingDoc(false)}
                className="min-h-[44px] min-w-[44px] flex items-center justify-center rounded-xl bg-slate-100 dark:bg-slate-800 text-slate-600 dark:text-slate-300 shrink-0"
              >
                <X className="w-4 h-4" />
              </button>
            </form>
          ) : (
            <>
              <select
                aria-label="اختيار المستند"
                value={activeDoc.id}
                onChange={(e) => {
                  const found = documents.find((d) => d.id === e.target.value);
                  if (found) onSelectDoc(found);
                }}
                className="h-11 max-w-xs w-full px-3 rounded-xl bg-slate-50 dark:bg-slate-900 border border-slate-200 dark:border-slate-700 text-xs font-bold text-slate-900 dark:text-slate-100 truncate"
              >
                {documents.map((d) => (
                  <option key={d.id} value={d.id}>
                    {d.name}
                  </option>
                ))}
              </select>
              <button
                type="button"
                onClick={() => {
                  const base = activeDoc.name.includes('.')
                    ? activeDoc.name.slice(0, activeDoc.name.lastIndexOf('.'))
                    : activeDoc.name;
                  setRenameDraft(base);
                  setRenamingDoc(true);
                }}
                aria-label="تعديل اسم المستند"
                title="تعديل اسم المستند"
                className="min-h-[44px] min-w-[44px] flex items-center justify-center rounded-xl bg-slate-100 dark:bg-slate-800 text-slate-700 dark:text-slate-200 hover:bg-slate-200 dark:hover:bg-slate-700 shrink-0"
              >
                <Edit3 className="w-4 h-4" />
              </button>
            </>
          )}
        </div>

        <div className="flex flex-wrap items-center gap-2 shrink-0">
          {activeDoc.format === 'pdf' ? (
            <button
              type="button"
              disabled={busy}
              onClick={handleFlattenAndSavePdf}
              className="m3-press min-h-[44px] px-4 rounded-xl bg-cyan-500 text-slate-950 text-xs font-bold hover:bg-cyan-400 flex items-center gap-1.5"
            >
              <Save className="w-4 h-4" />
              <span>حفظ PDF</span>
            </button>
          ) : (
            <>
              <button
                type="button"
                disabled={busy}
                onClick={() => void handleSaveWordChanges(false)}
                className="m3-press min-h-[44px] px-4 rounded-xl bg-cyan-500 text-slate-950 text-xs font-bold hover:bg-cyan-400 flex items-center gap-1.5"
              >
                <Save className="w-4 h-4" />
                <span>حفظ التغييرات</span>
              </button>
              <button
                type="button"
                disabled={busy}
                onClick={handleExportWordAsDocx}
                className="min-h-[44px] px-3.5 rounded-xl bg-sky-50 dark:bg-sky-950/60 text-sky-700 dark:text-sky-300 text-xs font-bold flex items-center gap-1.5 hover:bg-sky-100 dark:hover:bg-sky-900/60"
              >
                <FileDown className="w-4 h-4" />
                <span>تصدير DOCX</span>
              </button>
              <button
                type="button"
                disabled={busy}
                onClick={handleExportWordToPdf}
                className="min-h-[44px] px-3.5 rounded-xl bg-slate-100 dark:bg-slate-800 text-xs font-bold text-slate-800 dark:text-slate-100 hover:bg-slate-200 dark:hover:bg-slate-700"
              >
                تصدير PDF
              </button>
            </>
          )}

          <button
            type="button"
            disabled={busy}
            onClick={() => void handleDownloadCurrentDoc()}
            aria-label="تنزيل الملف"
            className="min-h-[44px] min-w-[44px] flex items-center justify-center rounded-xl bg-slate-100 dark:bg-slate-800 text-slate-700 dark:text-slate-200 hover:bg-slate-200 dark:hover:bg-slate-700"
          >
            <Download className="w-4 h-4" />
          </button>
        </div>
      </div>

      {activeDoc.format === 'pdf' ? (
        <div className="space-y-3">
          {/* PDF Tools & Page Organizer Bar */}
          <div className="rounded-2xl bg-white dark:bg-[#0f1d2b] border border-slate-200/80 dark:border-slate-800 p-2.5 flex flex-wrap items-center justify-between gap-2">
            <div className="flex items-center gap-1.5 overflow-x-auto no-scrollbar py-0.5">
              <button
                type="button"
                onClick={() => setTool('select')}
                className={`min-h-[40px] px-3 rounded-xl text-xs font-bold flex items-center gap-1.5 shrink-0 ${
                  tool === 'select'
                    ? 'bg-cyan-500 text-slate-950'
                    : 'bg-slate-100 dark:bg-slate-800 text-slate-700 dark:text-slate-200'
                }`}
              >
                <MousePointer className="w-3.5 h-3.5" />
                <span>تحديد</span>
              </button>

              <button
                type="button"
                onClick={() => setSigModalOpen(true)}
                className="min-h-[40px] px-3 rounded-xl bg-cyan-500/15 text-cyan-700 dark:text-cyan-300 border border-cyan-500/30 text-xs font-bold flex items-center gap-1.5 shrink-0"
              >
                <PenTool className="w-3.5 h-3.5" />
                <span>توقيع / ختم</span>
              </button>

              <button
                type="button"
                onClick={() => addQuickAnnotation('text')}
                className="min-h-[40px] px-3 rounded-xl bg-slate-100 dark:bg-slate-800 text-slate-700 dark:text-slate-200 text-xs font-bold flex items-center gap-1.5 shrink-0"
              >
                <Type className="w-3.5 h-3.5" />
                <span>نص</span>
              </button>

              <button
                type="button"
                onClick={() => addQuickAnnotation('highlight')}
                className="min-h-[40px] px-3 rounded-xl bg-slate-100 dark:bg-slate-800 text-slate-700 dark:text-slate-200 text-xs font-bold flex items-center gap-1.5 shrink-0"
              >
                <Highlighter className="w-3.5 h-3.5 text-amber-500" />
                <span>تمييز</span>
              </button>

              <button
                type="button"
                onClick={() => setTool(tool === 'draw' ? 'select' : 'draw')}
                className={`min-h-[40px] px-3 rounded-xl text-xs font-bold flex items-center gap-1.5 shrink-0 ${
                  tool === 'draw'
                    ? 'bg-cyan-500 text-slate-950'
                    : 'bg-slate-100 dark:bg-slate-800 text-slate-700 dark:text-slate-200'
                }`}
              >
                <Pen className="w-3.5 h-3.5" />
                <span>رسم حر</span>
              </button>

              <button
                type="button"
                onClick={() => addQuickAnnotation('date')}
                className="min-h-[40px] px-3 rounded-xl bg-slate-100 dark:bg-slate-800 text-slate-700 dark:text-slate-200 text-xs font-bold flex items-center gap-1.5 shrink-0"
              >
                <Calendar className="w-3.5 h-3.5" />
                <span>تاريخ</span>
              </button>

              <button
                type="button"
                onClick={() => addQuickAnnotation('check')}
                className="min-h-[40px] px-3 rounded-xl bg-slate-100 dark:bg-slate-800 text-slate-700 dark:text-slate-200 text-xs font-bold flex items-center gap-1.5 shrink-0"
              >
                <CheckSquare className="w-3.5 h-3.5 text-emerald-600" />
                <span>صح ✓</span>
              </button>
            </div>

            {/* Page Organizer Controls */}
            <div className="flex items-center gap-1.5 shrink-0">
              <button
                type="button"
                onClick={handleRotateCurrentPage}
                disabled={busy}
                aria-label="تدوير الصفحة"
                className="min-h-[40px] px-3 rounded-xl bg-slate-100 dark:bg-slate-800 text-slate-700 dark:text-slate-200 text-xs font-bold flex items-center gap-1"
              >
                <RotateCw className="w-3.5 h-3.5" />
                <span className="hidden sm:inline">تدوير</span>
              </button>
              <button
                type="button"
                onClick={() => setSplitModalOpen(true)}
                disabled={renderedPages.length < 1}
                className="min-h-[40px] px-3 rounded-xl bg-slate-100 dark:bg-slate-800 text-slate-700 dark:text-slate-200 text-xs font-bold flex items-center gap-1"
              >
                <Scissors className="w-3.5 h-3.5" />
                <span className="hidden sm:inline">تقسيم</span>
              </button>
              <button
                type="button"
                onClick={handleDeleteCurrentPage}
                disabled={busy || renderedPages.length <= 1}
                aria-label="حذف الصفحة الحالية"
                className="min-h-[40px] min-w-[40px] flex items-center justify-center rounded-xl bg-rose-50 dark:bg-rose-950/40 text-rose-600 disabled:opacity-35"
              >
                <Trash2 className="w-4 h-4" />
              </button>
            </div>
          </div>

          {/* Inline Text Edit Bar when a Text/Date box is selected */}
          {selectedAnnotation &&
            (selectedAnnotation.type === 'text' || selectedAnnotation.type === 'date') && (
              <div className="rounded-2xl bg-cyan-50 dark:bg-cyan-950/40 border border-cyan-200 dark:border-cyan-800/70 p-3 flex items-center gap-3">
                <span className="text-xs font-bold text-cyan-900 dark:text-cyan-200 shrink-0">
                  تعديل النص:
                </span>
                <input
                  type="text"
                  value={selectedAnnotation.text || ''}
                  onChange={(e) =>
                    updateAnnotationsAndPersist((prev) =>
                      prev.map((a) =>
                        a.id === selectedAnnotation.id ? { ...a, text: e.target.value } : a
                      )
                    )
                  }
                  className="flex-1 h-10 px-3 rounded-xl bg-white dark:bg-[#0b1520] border border-cyan-300 dark:border-cyan-700 text-sm font-semibold text-slate-900 dark:text-slate-100"
                />
              </div>
            )}

          {/* PDF Canvas Page Stage */}
          <div className="rounded-3xl bg-slate-200/70 dark:bg-slate-900/90 border border-slate-200 dark:border-slate-800 p-3 md:p-6 flex flex-col items-center gap-4">
            {loadingPdf ? (
              <div className="py-24 text-sm font-semibold text-slate-500">
                جارٍ تجهيز صفحات PDF...
              </div>
            ) : currentPdfPage ? (
              <div
                ref={pageContainerRef}
                onPointerDown={handlePagePointerDown}
                onPointerMove={handlePagePointerMove}
                onPointerUp={handlePagePointerUp}
                onPointerCancel={handlePagePointerUp}
                className={`relative w-full max-w-2xl bg-white shadow-xl rounded-lg overflow-visible select-none ${
                  tool === 'draw' ? 'cursor-crosshair touch-none' : ''
                }`}
              >
                <img
                  src={currentPdfPage.dataUrl}
                  alt={`صفحة ${currentPageIdx + 1}`}
                  data-page-canvas="true"
                  className="w-full h-auto block pointer-events-none rounded-lg"
                />

                {/* Freehand SVG Layer */}
                <svg
                  viewBox="0 0 100 100"
                  preserveAspectRatio="none"
                  className="absolute inset-0 w-full h-full pointer-events-none"
                >
                  {pageAnnotations
                    .filter((a) => a.type === 'draw' && a.points && a.points.length > 1)
                    .map((a) => (
                      <polyline
                        key={a.id}
                        fill="none"
                        stroke={a.color || '#1D4ED8'}
                        strokeWidth="0.45"
                        strokeLinecap="round"
                        strokeLinejoin="round"
                        points={a.points!.map((p) => `${p.x * 100},${p.y * 100}`).join(' ')}
                      />
                    ))}
                </svg>

                {/* Unified Interactive Touch/Mouse Bounding Box Overlay */}
                <TransformOverlay
                  containerRef={pageContainerRef}
                  annotations={pageAnnotations}
                  selectedId={selectedAnnId}
                  disabled={tool === 'draw'}
                  onSelect={setSelectedAnnId}
                  onChange={updateAnnotationsAndPersist}
                  onDuplicate={handleDuplicateAnn}
                  onBringToFront={handleBringToFrontAnn}
                  onDelete={handleDeleteAnn}
                />
              </div>
            ) : null}

            {/* Page Pagination Strip */}
            {renderedPages.length > 0 && (
              <div className="flex items-center gap-3 bg-white dark:bg-[#0f1d2b] px-4 py-2 rounded-2xl border border-slate-200 dark:border-slate-800 shadow-xs">
                <button
                  type="button"
                  onClick={() => setCurrentPageIdx((i) => Math.max(0, i - 1))}
                  disabled={currentPageIdx === 0}
                  aria-label="الصفحة السابقة"
                  className="min-h-[40px] min-w-[40px] flex items-center justify-center rounded-xl hover:bg-slate-100 dark:hover:bg-slate-800 disabled:opacity-30"
                >
                  <ChevronRight className="w-5 h-5" />
                </button>
                <span className="text-xs font-bold text-slate-800 dark:text-slate-200 font-mono-num">
                  صفحة {currentPageIdx + 1} من {renderedPages.length}
                </span>
                <button
                  type="button"
                  onClick={() =>
                    setCurrentPageIdx((i) => Math.min(renderedPages.length - 1, i + 1))
                  }
                  disabled={currentPageIdx >= renderedPages.length - 1}
                  aria-label="الصفحة التالية"
                  className="min-h-[40px] min-w-[40px] flex items-center justify-center rounded-xl hover:bg-slate-100 dark:hover:bg-slate-800 disabled:opacity-30"
                >
                  <ChevronLeft className="w-5 h-5" />
                </button>
              </div>
            )}
          </div>
        </div>
      ) : (
        <div className="space-y-3">
          {/* Mode Switcher & Quick Sign Toolbar for Word (DOCX & DOC) */}
          {(activeDoc.format === 'docx' || activeDoc.format === 'doc') && (
            <div className="rounded-2xl bg-white dark:bg-[#0f1d2b] border border-slate-200/80 dark:border-slate-800 p-2.5 flex flex-wrap items-center justify-between gap-2">
              <div className="flex items-center gap-1 p-1 rounded-xl bg-slate-100 dark:bg-[#0b1520]">
                <button
                  type="button"
                  onClick={() => void handleSwitchWordMode('layout')}
                  className={`min-h-[38px] px-3 rounded-lg text-xs font-bold flex items-center gap-1.5 transition-colors ${
                    wordViewMode === 'layout'
                      ? 'bg-white dark:bg-slate-800 text-cyan-700 dark:text-cyan-300 shadow-xs'
                      : 'text-slate-600 dark:text-slate-300'
                  }`}
                >
                  <Eye className="w-3.5 h-3.5" />
                  <span>التوقيع (التخطيط الأصلي)</span>
                </button>
                <button
                  type="button"
                  onClick={() => void handleSwitchWordMode('edit')}
                  className={`min-h-[38px] px-3 rounded-lg text-xs font-bold flex items-center gap-1.5 transition-colors ${
                    wordViewMode === 'edit'
                      ? 'bg-white dark:bg-slate-800 text-cyan-700 dark:text-cyan-300 shadow-xs'
                      : 'text-slate-600 dark:text-slate-300'
                  }`}
                >
                  <FileEdit className="w-3.5 h-3.5" />
                  <span>تحرير النصوص</span>
                </button>
              </div>

              {wordViewMode === 'layout' && (
                <div className="flex items-center gap-1.5 overflow-x-auto no-scrollbar py-0.5">
                  <button
                    type="button"
                    onClick={() => setSigModalOpen(true)}
                    className="min-h-[40px] px-3 rounded-xl bg-cyan-500/15 text-cyan-700 dark:text-cyan-300 border border-cyan-500/30 text-xs font-bold flex items-center gap-1.5 shrink-0"
                  >
                    <PenTool className="w-3.5 h-3.5" />
                    <span>توقيع / ختم</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => addQuickAnnotation('text')}
                    className="min-h-[40px] px-3 rounded-xl bg-slate-100 dark:bg-slate-800 text-slate-700 dark:text-slate-200 text-xs font-bold flex items-center gap-1.5 shrink-0"
                  >
                    <Type className="w-3.5 h-3.5" />
                    <span>نص</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => addQuickAnnotation('date')}
                    className="min-h-[40px] px-3 rounded-xl bg-slate-100 dark:bg-slate-800 text-slate-700 dark:text-slate-200 text-xs font-bold flex items-center gap-1.5 shrink-0"
                  >
                    <Calendar className="w-3.5 h-3.5" />
                    <span>تاريخ</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => addQuickAnnotation('check')}
                    className="min-h-[40px] px-3 rounded-xl bg-slate-100 dark:bg-slate-800 text-slate-700 dark:text-slate-200 text-xs font-bold flex items-center gap-1.5 shrink-0"
                  >
                    <CheckSquare className="w-3.5 h-3.5 text-emerald-500" />
                    <span>صح ✓</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => addQuickAnnotation('highlight')}
                    className="min-h-[40px] px-3 rounded-xl bg-slate-100 dark:bg-slate-800 text-slate-700 dark:text-slate-200 text-xs font-bold flex items-center gap-1.5 shrink-0"
                  >
                    <Highlighter className="w-3.5 h-3.5 text-amber-500" />
                    <span>تمييز</span>
                  </button>
                </div>
              )}
            </div>
          )}

          {(activeDoc.format === 'docx' || activeDoc.format === 'doc') &&
            wordViewMode === 'layout' &&
            selectedAnnotation &&
            (selectedAnnotation.type === 'text' || selectedAnnotation.type === 'date') && (
              <div className="rounded-2xl bg-cyan-50 dark:bg-cyan-950/40 border border-cyan-200 dark:border-cyan-800/70 p-3 flex items-center gap-3">
                <span className="text-xs font-bold text-cyan-900 dark:text-cyan-200 shrink-0">
                  تعديل النص:
                </span>
                <input
                  type="text"
                  value={selectedAnnotation.text || ''}
                  onChange={(e) =>
                    updateAnnotationsAndPersist((prev) =>
                      prev.map((a) =>
                        a.id === selectedAnnotation.id ? { ...a, text: e.target.value } : a
                      )
                    )
                  }
                  className="flex-1 h-10 px-3 rounded-xl bg-white dark:bg-[#0b1520] border border-cyan-300 dark:border-cyan-700 text-sm font-semibold text-slate-900 dark:text-slate-100"
                />
              </div>
            )}

          {(activeDoc.format === 'docx' || activeDoc.format === 'doc') &&
          wordViewMode === 'layout' ? (
            docxTemplateBuf ? (
              <DocxLayoutStage
                docId={activeDoc.id}
                docxBuffer={docxTemplateBuf}
                annotations={annotations}
                selectedAnnId={selectedAnnId}
                activePageIdx={docxPageIdx}
                onActivePageChange={setDocxPageIdx}
                onSelectAnn={setSelectedAnnId}
                onChangeAnnotations={updateAnnotationsAndPersist}
                onDuplicateAnn={handleDuplicateAnn}
                onBringToFrontAnn={handleBringToFrontAnn}
                onDeleteAnn={handleDeleteAnn}
                onSwitchToEditMode={() => void handleSwitchWordMode('edit')}
              />
            ) : (
              <div className="rounded-3xl bg-slate-200/70 dark:bg-slate-900/90 border border-slate-200 dark:border-slate-800 py-24 text-center text-xs font-bold text-slate-600 dark:text-slate-300">
                جارٍ تجهيز قالب المستند الأصلي...
              </div>
            )
          ) : (
            /* Full Rich-Text Word Document Editor with A4 Paper Sheet + TransformOverlay */
            <WordRichEditor
              docId={activeDoc.id}
              contentVersion={wordContentVersion}
              initialHtml={wordHtml}
              editorRef={wordEditorRef}
              onHtmlChange={handleWordHtmlChange}
              annotations={annotations}
              selectedAnnId={selectedAnnId}
              onSelectAnn={setSelectedAnnId}
              onChangeAnnotations={updateAnnotationsAndPersist}
              onDuplicateAnn={handleDuplicateAnn}
              onBringToFrontAnn={handleBringToFrontAnn}
              onDeleteAnn={handleDeleteAnn}
              onOpenSignatureModal={() => setSigModalOpen(true)}
              onNotify={onNotify}
            />
          )}
        </div>
      )}

      {/* Signature & Stamp Modal */}
      <SignatureModal
        open={sigModalOpen}
        onClose={() => setSigModalOpen(false)}
        signatures={signatures}
        onSaveSignature={onSaveSignature}
        onDeleteSignature={onDeleteSignature}
        onSelectSignature={insertSignatureOrStamp}
      />

      {/* Split PDF Bottom Sheet */}
      <BottomSheet
        open={splitModalOpen}
        onClose={() => setSplitModalOpen(false)}
        title="تقسيم واستخراج صفحات PDF"
        subtitle={`إجمالي الصفحات: ${renderedPages.length}`}
      >
        <div className="space-y-4">
          <div className="grid grid-cols-2 gap-3">
            <div>
              <label className="block text-xs font-bold text-slate-600 dark:text-slate-300 mb-1">
                من صفحة
              </label>
              <input
                type="number"
                min={1}
                max={renderedPages.length}
                value={splitFrom}
                onChange={(e) => setSplitFrom(Math.max(1, Number(e.target.value)))}
                className="w-full h-11 px-3 rounded-xl bg-slate-50 dark:bg-slate-900 border border-slate-200 dark:border-slate-700 text-sm font-mono-num"
              />
            </div>
            <div>
              <label className="block text-xs font-bold text-slate-600 dark:text-slate-300 mb-1">
                إلى صفحة
              </label>
              <input
                type="number"
                min={splitFrom}
                max={renderedPages.length}
                value={splitTo}
                onChange={(e) =>
                  setSplitTo(
                    Math.min(renderedPages.length, Math.max(splitFrom, Number(e.target.value)))
                  )
                }
                className="w-full h-11 px-3 rounded-xl bg-slate-50 dark:bg-slate-900 border border-slate-200 dark:border-slate-700 text-sm font-mono-num"
              />
            </div>
          </div>
          <button
            type="button"
            onClick={handleSplitPdf}
            disabled={busy}
            className="w-full h-12 rounded-2xl bg-cyan-500 text-slate-950 text-sm font-bold hover:bg-cyan-400"
          >
            استخراج وحفظ كملف مستقل
          </button>
        </div>
      </BottomSheet>
    </div>
  );
};
