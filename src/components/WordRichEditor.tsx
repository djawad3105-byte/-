import React, { useEffect, useRef, useState } from 'react';
import {
  AlignCenter,
  AlignJustify,
  AlignLeft,
  AlignRight,
  Bold,
  Highlighter,
  Italic,
  List,
  ListOrdered,
  Palette,
  PenTool,
  Redo2,
  SeparatorHorizontal,
  Strikethrough,
  Table2,
  Underline,
  Undo2,
} from 'lucide-react';
import { PlacedAnnotation } from '../types/document';
import { TransformOverlay } from './TransformOverlay';

interface WordRichEditorProps {
  docId: string;
  contentVersion: number;
  initialHtml: string;
  editorRef: React.RefObject<HTMLDivElement | null>;
  onHtmlChange: (html: string) => void;
  annotations: PlacedAnnotation[];
  selectedAnnId: string | null;
  onSelectAnn: (id: string | null) => void;
  onChangeAnnotations: (updater: (prev: PlacedAnnotation[]) => PlacedAnnotation[]) => void;
  onDuplicateAnn: (ann: PlacedAnnotation) => void;
  onBringToFrontAnn: (id: string) => void;
  onDeleteAnn: (id: string) => void;
  onOpenSignatureModal: () => void;
  onNotify: (text: string, tone?: 'success' | 'error' | 'info') => void;
}

const FONT_FAMILIES = [
  { label: 'Cairo (عربي عصري)', value: 'Cairo, sans-serif' },
  { label: 'Tajawal (عربي هندسي)', value: 'Tajawal, sans-serif' },
  { label: 'Amiri (عربي كلاسيكي)', value: 'Amiri, serif' },
  { label: 'Arial (قياسي)', value: 'Arial, sans-serif' },
  { label: 'Times New Roman', value: '"Times New Roman", serif' },
];

const FONT_SIZES = ['12', '14', '16', '18', '22', '26', '32'];
const TEXT_COLORS = ['#0F172A', '#1D4ED8', '#DC2626', '#15803D', '#7C3AED', '#475569'];
const HIGHLIGHT_COLORS = ['transparent', '#FEF08A', '#BAE6FD', '#BBF7D0', '#FECDD3'];

export const WordRichEditor: React.FC<WordRichEditorProps> = ({
  docId,
  contentVersion,
  initialHtml,
  editorRef,
  onHtmlChange,
  annotations,
  selectedAnnId,
  onSelectAnn,
  onChangeAnnotations,
  onDuplicateAnn,
  onBringToFrontAnn,
  onDeleteAnn,
  onOpenSignatureModal,
  onNotify,
}) => {
  const [fontFamily, setFontFamily] = useState(FONT_FAMILIES[0].value);
  const [fontSize, setFontSize] = useState('16');
  const [textColor, setTextColor] = useState('#0F172A');
  const [highlightColor, setHighlightColor] = useState('transparent');
  const [blockDir, setBlockDir] = useState<'rtl' | 'ltr'>('rtl');
  const [tableOpen, setTableOpen] = useState(false);

  const paperContainerRef = useRef<HTMLDivElement>(null);
  const appliedVersionRef = useRef<number | null>(null);

  useEffect(() => {
    if (!editorRef.current || contentVersion === 0) return;
    if (appliedVersionRef.current !== contentVersion) {
      editorRef.current.innerHTML = initialHtml;
      appliedVersionRef.current = contentVersion;
    }
  }, [contentVersion, initialHtml, editorRef]);

  const notifyEdited = () => {
    if (editorRef.current) {
      onHtmlChange(editorRef.current.innerHTML);
    }
  };

  const exec = (cmd: string, value?: string) => {
    editorRef.current?.focus();
    document.execCommand(cmd, false, value);
    notifyEdited();
  };

  const applyInlineStyle = (styleProp: 'fontSize' | 'fontFamily' | 'color' | 'backgroundColor', val: string) => {
    editorRef.current?.focus();
    const sel = window.getSelection();
    if (!sel || sel.rangeCount === 0) return;

    if (styleProp === 'color') {
      document.execCommand('foreColor', false, val);
      notifyEdited();
      return;
    }
    if (styleProp === 'backgroundColor') {
      document.execCommand('hiliteColor', false, val);
      notifyEdited();
      return;
    }
    if (styleProp === 'fontFamily') {
      document.execCommand('fontName', false, val);
      notifyEdited();
      return;
    }

    // Exact CSS px fontSize on selection
    const range = sel.getRangeAt(0);
    if (!range.collapsed) {
      const span = document.createElement('span');
      span.style.fontSize = `${val}px`;
      try {
        range.surroundContents(span);
      } catch {
        const frag = range.extractContents();
        span.appendChild(frag);
        range.insertNode(span);
      }
      notifyEdited();
    }
  };

  const setParagraphDirection = (dir: 'rtl' | 'ltr') => {
    setBlockDir(dir);
    editorRef.current?.focus();
    const sel = window.getSelection();
    if (sel && sel.anchorNode) {
      let node: Node | null = sel.anchorNode;
      while (node && node !== editorRef.current) {
        if (
          node.nodeType === Node.ELEMENT_NODE &&
          /^(P|H1|H2|H3|DIV|LI|TD|TH)$/.test((node as HTMLElement).tagName)
        ) {
          const el = node as HTMLElement;
          el.setAttribute('dir', dir);
          el.style.textAlign = dir === 'rtl' ? 'right' : 'left';
          notifyEdited();
          return;
        }
        node = node.parentNode;
      }
    }
    document.execCommand(dir === 'rtl' ? 'justifyRight' : 'justifyLeft');
    notifyEdited();
  };

  const insertTable = (rows: number, cols: number) => {
    editorRef.current?.focus();
    const headerCells = Array.from({ length: cols })
      .map(
        (_, i) =>
          `<th style="border:1px solid #cbd5e1;background:#eff6ff;padding:8px 10px;text-align:right;font-weight:700;">عمود ${
            i + 1
          }</th>`
      )
      .join('');
    const bodyRows = Array.from({ length: rows - 1 })
      .map(
        () =>
          `<tr>${Array.from({ length: cols })
            .map(
              () =>
                `<td style="border:1px solid #cbd5e1;padding:8px 10px;text-align:right;">بيانات</td>`
            )
            .join('')}</tr>`
      )
      .join('');
    const html = `<table dir="${blockDir}" style="width:100%;border-collapse:collapse;margin:14px 0;"><thead><tr>${headerCells}</tr></thead><tbody>${bodyRows}</tbody></table><p dir="${blockDir}"><br/></p>`;
    document.execCommand('insertHTML', false, html);
    setTableOpen(false);
    notifyEdited();
    onNotify(`تم إدراج جدول ${rows}×${cols}`);
  };

  const insertPageBreak = () => {
    editorRef.current?.focus();
    const html = `<div class="doc-page-break" contenteditable="false" style="border-top:2px dashed #94a3b8;margin:24px 0;padding-top:4px;text-align:center;font-size:11px;color:#64748b;user-select:none;">——— فاصل صفحة ———</div><p dir="${blockDir}"><br/></p>`;
    document.execCommand('insertHTML', false, html);
    notifyEdited();
    onNotify('تم إدراج فاصل صفحة جديد');
  };

  return (
    <div className="space-y-3">
      {/* Android-style Sticky Floating Formatting Toolbar */}
      <div className="sticky top-14 z-20 rounded-2xl bg-white/95 dark:bg-[#0f1d2b]/95 backdrop-blur-md border border-slate-200/80 dark:border-slate-800 p-2.5 shadow-sm space-y-2">
        {/* Row 1: History, Inline Styles, Typography */}
        <div className="flex items-center gap-1 overflow-x-auto no-scrollbar pb-0.5">
          <button
            type="button"
            onClick={() => exec('undo')}
            title="تراجع"
            aria-label="تراجع"
            className="min-h-[40px] min-w-[40px] flex items-center justify-center rounded-xl hover:bg-slate-100 dark:hover:bg-slate-800 shrink-0"
          >
            <Undo2 className="w-4 h-4" />
          </button>
          <button
            type="button"
            onClick={() => exec('redo')}
            title="إعادة"
            aria-label="إعادة"
            className="min-h-[40px] min-w-[40px] flex items-center justify-center rounded-xl hover:bg-slate-100 dark:hover:bg-slate-800 shrink-0"
          >
            <Redo2 className="w-4 h-4" />
          </button>

          <div className="h-6 w-px bg-slate-200 dark:bg-slate-700 mx-1 shrink-0" />

          <button
            type="button"
            onClick={() => exec('bold')}
            title="عريض"
            aria-label="عريض"
            className="min-h-[40px] min-w-[40px] flex items-center justify-center rounded-xl hover:bg-slate-100 dark:hover:bg-slate-800 shrink-0"
          >
            <Bold className="w-4 h-4" />
          </button>
          <button
            type="button"
            onClick={() => exec('italic')}
            title="مائل"
            aria-label="مائل"
            className="min-h-[40px] min-w-[40px] flex items-center justify-center rounded-xl hover:bg-slate-100 dark:hover:bg-slate-800 shrink-0"
          >
            <Italic className="w-4 h-4" />
          </button>
          <button
            type="button"
            onClick={() => exec('underline')}
            title="تسطير"
            aria-label="تسطير"
            className="min-h-[40px] min-w-[40px] flex items-center justify-center rounded-xl hover:bg-slate-100 dark:hover:bg-slate-800 shrink-0"
          >
            <Underline className="w-4 h-4" />
          </button>
          <button
            type="button"
            onClick={() => exec('strikeThrough')}
            title="يتوسطه خط"
            aria-label="يتوسطه خط"
            className="min-h-[40px] min-w-[40px] flex items-center justify-center rounded-xl hover:bg-slate-100 dark:hover:bg-slate-800 shrink-0"
          >
            <Strikethrough className="w-4 h-4" />
          </button>

          <div className="h-6 w-px bg-slate-200 dark:bg-slate-700 mx-1 shrink-0" />

          {/* Heading / Paragraph Block */}
          <select
            aria-label="نمط الفقرة"
            defaultValue="P"
            onChange={(e) => exec('formatBlock', e.target.value)}
            className="h-10 px-2.5 rounded-xl bg-slate-100 dark:bg-slate-800 text-xs font-bold text-slate-800 dark:text-slate-100 shrink-0"
          >
            <option value="P">فقرة عادية</option>
            <option value="H1">عنوان رئيسي H1</option>
            <option value="H2">عنوان فرعي H2</option>
            <option value="H3">عنوان H3</option>
          </select>

          {/* Font Family */}
          <select
            aria-label="نوع الخط"
            value={fontFamily}
            onChange={(e) => {
              setFontFamily(e.target.value);
              applyInlineStyle('fontFamily', e.target.value);
            }}
            className="h-10 px-2.5 rounded-xl bg-slate-100 dark:bg-slate-800 text-xs font-bold text-slate-800 dark:text-slate-100 shrink-0"
          >
            {FONT_FAMILIES.map((f) => (
              <option key={f.label} value={f.value}>
                {f.label}
              </option>
            ))}
          </select>

          {/* Font Size */}
          <select
            aria-label="حجم الخط"
            value={fontSize}
            onChange={(e) => {
              setFontSize(e.target.value);
              applyInlineStyle('fontSize', e.target.value);
            }}
            className="h-10 px-2.5 rounded-xl bg-slate-100 dark:bg-slate-800 text-xs font-bold font-mono-num text-slate-800 dark:text-slate-100 shrink-0"
          >
            {FONT_SIZES.map((sz) => (
              <option key={sz} value={sz}>
                {sz}px
              </option>
            ))}
          </select>
        </div>

        {/* Row 2: Colors, Direction, Alignment, Lists, Table, Page Break, Signature */}
        <div className="flex items-center gap-1 overflow-x-auto no-scrollbar pt-1 border-t border-slate-100 dark:border-slate-800">
          {/* Text Color */}
          <div className="flex items-center gap-1 px-1.5 rounded-xl bg-slate-50 dark:bg-slate-900/60 h-10 shrink-0">
            <Palette className="w-3.5 h-3.5 text-slate-500" />
            {TEXT_COLORS.map((c) => (
              <button
                key={c}
                type="button"
                aria-label={`لون النص ${c}`}
                onClick={() => {
                  setTextColor(c);
                  applyInlineStyle('color', c);
                }}
                className={`w-5 h-5 rounded-full border ${
                  textColor === c ? 'ring-2 ring-cyan-500 border-white' : 'border-slate-300'
                }`}
                style={{ backgroundColor: c }}
              />
            ))}
          </div>

          {/* Highlight Color */}
          <div className="flex items-center gap-1 px-1.5 rounded-xl bg-slate-50 dark:bg-slate-900/60 h-10 shrink-0">
            <Highlighter className="w-3.5 h-3.5 text-amber-500" />
            {HIGHLIGHT_COLORS.map((c) => (
              <button
                key={c}
                type="button"
                aria-label={`لون التمييز ${c}`}
                onClick={() => {
                  setHighlightColor(c);
                  applyInlineStyle('backgroundColor', c);
                }}
                className={`w-5 h-5 rounded-md border ${
                  highlightColor === c ? 'ring-2 ring-cyan-500' : 'border-slate-300'
                }`}
                style={{
                  backgroundColor: c === 'transparent' ? '#ffffff' : c,
                }}
              >
                {c === 'transparent' && (
                  <span className="block w-full h-0.5 bg-rose-400 rotate-45" />
                )}
              </button>
            ))}
          </div>

          <div className="h-6 w-px bg-slate-200 dark:bg-slate-700 mx-1 shrink-0" />

          {/* RTL / LTR Toggle */}
          <button
            type="button"
            onClick={() => setParagraphDirection('rtl')}
            className={`min-h-[38px] px-2.5 rounded-xl text-[11px] font-bold shrink-0 ${
              blockDir === 'rtl'
                ? 'bg-cyan-500 text-slate-950'
                : 'bg-slate-100 dark:bg-slate-800 text-slate-700 dark:text-slate-200'
            }`}
          >
            RTL عربي
          </button>
          <button
            type="button"
            onClick={() => setParagraphDirection('ltr')}
            className={`min-h-[38px] px-2.5 rounded-xl text-[11px] font-bold shrink-0 ${
              blockDir === 'ltr'
                ? 'bg-cyan-500 text-slate-950'
                : 'bg-slate-100 dark:bg-slate-800 text-slate-700 dark:text-slate-200'
            }`}
          >
            LTR EN
          </button>

          <div className="h-6 w-px bg-slate-200 dark:bg-slate-700 mx-1 shrink-0" />

          {/* Alignment */}
          <button
            type="button"
            onClick={() => exec('justifyRight')}
            aria-label="محاذاة لليمين"
            className="min-h-[38px] min-w-[38px] flex items-center justify-center rounded-xl hover:bg-slate-100 dark:hover:bg-slate-800 shrink-0"
          >
            <AlignRight className="w-4 h-4" />
          </button>
          <button
            type="button"
            onClick={() => exec('justifyCenter')}
            aria-label="توسيط"
            className="min-h-[38px] min-w-[38px] flex items-center justify-center rounded-xl hover:bg-slate-100 dark:hover:bg-slate-800 shrink-0"
          >
            <AlignCenter className="w-4 h-4" />
          </button>
          <button
            type="button"
            onClick={() => exec('justifyLeft')}
            aria-label="محاذاة لليسار"
            className="min-h-[38px] min-w-[38px] flex items-center justify-center rounded-xl hover:bg-slate-100 dark:hover:bg-slate-800 shrink-0"
          >
            <AlignLeft className="w-4 h-4" />
          </button>
          <button
            type="button"
            onClick={() => exec('justifyFull')}
            aria-label="ضبط"
            className="min-h-[38px] min-w-[38px] flex items-center justify-center rounded-xl hover:bg-slate-100 dark:hover:bg-slate-800 shrink-0"
          >
            <AlignJustify className="w-4 h-4" />
          </button>

          <div className="h-6 w-px bg-slate-200 dark:bg-slate-700 mx-1 shrink-0" />

          {/* Lists */}
          <button
            type="button"
            onClick={() => exec('insertUnorderedList')}
            aria-label="قائمة نقطية"
            className="min-h-[38px] min-w-[38px] flex items-center justify-center rounded-xl hover:bg-slate-100 dark:hover:bg-slate-800 shrink-0"
          >
            <List className="w-4 h-4" />
          </button>
          <button
            type="button"
            onClick={() => exec('insertOrderedList')}
            aria-label="قائمة مرقمة"
            className="min-h-[38px] min-w-[38px] flex items-center justify-center rounded-xl hover:bg-slate-100 dark:hover:bg-slate-800 shrink-0"
          >
            <ListOrdered className="w-4 h-4" />
          </button>

          {/* Table & Page Break */}
          <div className="relative shrink-0">
            <button
              type="button"
              onClick={() => setTableOpen((v) => !v)}
              className="min-h-[38px] px-2.5 rounded-xl bg-slate-100 dark:bg-slate-800 text-xs font-bold flex items-center gap-1 shrink-0"
            >
              <Table2 className="w-4 h-4" />
              <span>جدول</span>
            </button>
            {tableOpen && (
              <div className="absolute top-11 right-0 z-40 p-2 rounded-2xl bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl flex gap-1.5 whitespace-nowrap">
                <button
                  type="button"
                  onClick={() => insertTable(3, 2)}
                  className="px-2.5 py-1.5 rounded-lg bg-slate-100 dark:bg-slate-800 text-xs font-bold hover:bg-cyan-500 hover:text-slate-950"
                >
                  3×2
                </button>
                <button
                  type="button"
                  onClick={() => insertTable(3, 3)}
                  className="px-2.5 py-1.5 rounded-lg bg-slate-100 dark:bg-slate-800 text-xs font-bold hover:bg-cyan-500 hover:text-slate-950"
                >
                  3×3
                </button>
                <button
                  type="button"
                  onClick={() => insertTable(4, 4)}
                  className="px-2.5 py-1.5 rounded-lg bg-slate-100 dark:bg-slate-800 text-xs font-bold hover:bg-cyan-500 hover:text-slate-950"
                >
                  4×4
                </button>
              </div>
            )}
          </div>

          <button
            type="button"
            onClick={insertPageBreak}
            className="min-h-[38px] px-2.5 rounded-xl bg-slate-100 dark:bg-slate-800 text-xs font-bold flex items-center gap-1 shrink-0"
          >
            <SeparatorHorizontal className="w-4 h-4" />
            <span>فاصل صفحة</span>
          </button>

          <button
            type="button"
            onClick={onOpenSignatureModal}
            className="min-h-[38px] px-3 rounded-xl bg-cyan-500/15 text-cyan-700 dark:text-cyan-300 border border-cyan-500/30 text-xs font-bold flex items-center gap-1.5 shrink-0"
          >
            <PenTool className="w-3.5 h-3.5" />
            <span>توقيع / ختم</span>
          </button>
        </div>
      </div>

      {/* Real A4 Paper Sheet Workspace */}
      <div className="rounded-3xl bg-slate-200/70 dark:bg-slate-900/90 border border-slate-200 dark:border-slate-800 p-3 md:p-8 flex justify-center">
        <div
          ref={paperContainerRef}
          onPointerDown={(e) => {
            if (
              selectedAnnId !== null &&
              (e.target === paperContainerRef.current ||
                editorRef.current?.contains(e.target as Node))
            ) {
              onSelectAnn(null);
            }
          }}
          className="relative w-full max-w-[794px] min-h-[495px] sm:min-h-[840px] md:min-h-[1122px] bg-white text-slate-900 rounded-lg shadow-xl border border-slate-200 overflow-visible"
        >
          {/* Editable Rich-Text A4 Content Canvas */}
          <div
            ref={editorRef}
            contentEditable
            suppressContentEditableWarning
            onInput={notifyEdited}
            dir={/[\u0600-\u06FF]/.test(initialHtml) ? 'rtl' : 'ltr'}
            className="min-h-[495px] sm:min-h-[840px] md:min-h-[1122px] p-6 sm:p-10 md:p-14 outline-none text-base leading-relaxed space-y-3 cursor-text select-text [&_h1]:text-2xl [&_h1]:font-bold [&_h1]:text-blue-900 [&_h1]:mb-3 [&_h2]:text-xl [&_h2]:font-bold [&_h2]:text-blue-700 [&_h2]:mt-4 [&_h3]:text-lg [&_h3]:font-bold [&_ul]:list-disc [&_ul]:pr-6 [&_ol]:list-decimal [&_ol]:pr-6 [&_table]:w-full [&_table]:border-collapse [&_td]:border [&_td]:border-slate-300 [&_td]:p-2 [&_th]:border [&_th]:border-slate-300 [&_th]:p-2 [&_th]:bg-blue-50 [&_img]:max-w-full [&_img]:h-auto [&_img]:my-2"
          />

          {/* Interactive Touch/Mouse Signatures & Stamps Layer over the Word A4 Paper */}
          <TransformOverlay
            containerRef={paperContainerRef}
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
    </div>
  );
};
