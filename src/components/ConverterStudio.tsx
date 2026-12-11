import React, { useEffect, useRef, useState } from 'react';
import {
  ArrowLeftRight,
  Check,
  Download,
  FileImage,
  FileText,
  ImagePlus,
  Images,
  RefreshCw,
  Save,
  Trash2,
  Upload,
} from 'lucide-react';
import {
  ConverterShortcutPreset,
  DocumentFormat,
  StoredDocument,
} from '../types/document';
import {
  convertDocumentToFormat,
  exportPdfToImages,
  importUploadedFile,
} from '../utils/converterEngine';
import { imagesToPdfBuffer, renderPdfPages } from '../utils/pdfEngine';
import { downloadArrayBuffer, downloadDataUrl, formatBytes } from '../utils/fileHelpers';

interface ConverterStudioProps {
  documents: StoredDocument[];
  initialDoc: StoredDocument | null;
  preset?: ConverterShortcutPreset | null;
  onSaveNewDocument: (doc: StoredDocument) => Promise<void>;
  onNotify: (text: string, tone?: 'success' | 'error' | 'info') => void;
}

const TARGET_FORMATS: Array<{ id: DocumentFormat; label: string; desc: string }> = [
  { id: 'pdf', label: 'PDF', desc: 'مستند محمول ثابت التنسيق' },
  { id: 'docx', label: 'DOCX', desc: 'Word حديث (2007 وما بعده)' },
  { id: 'doc', label: 'DOC', desc: 'Word كلاسيكي (97–2003)' },
  { id: 'rtf', label: 'RTF', desc: 'نص منسق متوافق مع العربية' },
  { id: 'html', label: 'HTML', desc: 'صفحة ويب كاملة التنسيق' },
  { id: 'txt', label: 'TXT', desc: 'نص خام خفيف الوزن' },
];

export const ConverterStudio: React.FC<ConverterStudioProps> = ({
  documents,
  initialDoc,
  preset,
  onSaveNewDocument,
  onNotify,
}) => {
  const [mode, setMode] = useState<'docs' | 'pdf2img' | 'img2pdf'>('docs');
  const [sourceId, setSourceId] = useState<string>(initialDoc?.id || documents[0]?.id || '');
  const [targetFormat, setTargetFormat] = useState<DocumentFormat>('docx');
  const [busy, setBusy] = useState(false);

  const [convertedResult, setConvertedResult] = useState<{
    buffer: ArrayBuffer;
    fileName: string;
    mimeType: string;
    format: DocumentFormat;
    htmlPreview?: string;
    pdfPreviewUrl?: string;
    templateDocxData?: ArrayBuffer;
  } | null>(null);

  // PDF to Images state
  const [imageType, setImageType] = useState<'png' | 'jpeg'>('png');
  const [exportedImages, setExportedImages] = useState<Array<{ name: string; dataUrl: string }>>([]);

  // Images to PDF state
  const [pickedImages, setPickedImages] = useState<Array<{ id: string; name: string; dataUrl: string }>>([]);
  const [mergedPdfName, setMergedPdfName] = useState('صور مجمعة');

  const docUploadRef = useRef<HTMLInputElement>(null);
  const imgUploadRef = useRef<HTMLInputElement>(null);
  const appliedPresetIdRef = useRef<number | null>(null);

  useEffect(() => {
    if (preset && appliedPresetIdRef.current !== preset.id) {
      appliedPresetIdRef.current = preset.id;
      setMode(preset.mode);
      setConvertedResult(null);
      setExportedImages([]);
      if (preset.targetFormat) {
        setTargetFormat(preset.targetFormat);
      }

      if (preset.preferredSourceFormat === 'pdf') {
        const pdfMatch = documents.find((d) => d.format === 'pdf');
        if (pdfMatch) setSourceId(pdfMatch.id);
      } else if (preset.preferredSourceFormat === 'word') {
        const wordMatch = documents.find((d) => d.format === 'docx' || d.format === 'doc');
        if (wordMatch) setSourceId(wordMatch.id);
      } else if (preset.targetFormat) {
        const current = documents.find((d) => d.id === sourceId);
        if (!current || current.format === preset.targetFormat) {
          const alt = documents.find((d) => d.format !== preset.targetFormat);
          if (alt) setSourceId(alt.id);
        }
      }
      return;
    }

    if (initialDoc) {
      setSourceId(initialDoc.id);
      setTargetFormat(initialDoc.format === 'pdf' ? 'docx' : 'pdf');
      setConvertedResult(null);
    } else if (!sourceId && documents[0]) {
      setSourceId(documents[0].id);
    }
  }, [preset, initialDoc, documents, sourceId]);

  const selectedDoc = documents.find((d) => d.id === sourceId) || documents[0] || null;
  const pdfDocs = documents.filter((d) => d.format === 'pdf');

  const handleConvertDoc = async () => {
    if (!selectedDoc) return;
    setBusy(true);
    try {
      const res = await convertDocumentToFormat(selectedDoc, targetFormat);
      let pdfPreviewUrl: string | undefined;
      if (targetFormat === 'pdf') {
        const rendered = await renderPdfPages(res.buffer, 1.2);
        pdfPreviewUrl = rendered.pages[0]?.dataUrl;
      }
      setConvertedResult({
        buffer: res.buffer,
        fileName: res.fileName,
        mimeType: res.mimeType,
        format: targetFormat,
        htmlPreview: res.htmlContent || res.plainText,
        pdfPreviewUrl,
        templateDocxData: res.templateDocxData,
      });
      onNotify(`تم التحويل إلى ${targetFormat.toUpperCase()} بنجاح`);
    } catch {
      onNotify('حدث خطأ أثناء تحويل المستند', 'error');
    } finally {
      setBusy(false);
    }
  };

  const handleSaveConvertedToLibrary = async () => {
    if (!convertedResult) return;
    const now = Date.now();
    const isWord = convertedResult.format === 'docx' || convertedResult.format === 'doc';
    const newDoc: StoredDocument = {
      id: `conv-${now}`,
      name: convertedResult.fileName,
      format: convertedResult.format,
      size: convertedResult.buffer.byteLength,
      createdAt: now,
      updatedAt: now,
      pageCount: 1,
      binaryData: convertedResult.buffer.slice(0),
      originalBinaryData: isWord ? convertedResult.buffer.slice(0) : undefined,
      templateDocxData: convertedResult.templateDocxData
        ? convertedResult.templateDocxData.slice(0)
        : undefined,
      htmlContent: convertedResult.htmlPreview,
    };
    await onSaveNewDocument(newDoc);
    onNotify('تم حفظ الملف المحوّل في مكتبة المستندات');
  };

  const handleUploadSourceFile = async (file: File) => {
    setBusy(true);
    try {
      const imported = await importUploadedFile(file);
      await onSaveNewDocument(imported);
      setSourceId(imported.id);
      setTargetFormat(imported.format === 'pdf' ? 'docx' : 'pdf');
      setConvertedResult(null);
      onNotify(`تم استيراد "${imported.name}" للتحويل`);
    } finally {
      setBusy(false);
    }
  };

  const handlePdfToImages = async () => {
    const target = selectedDoc?.format === 'pdf' ? selectedDoc : pdfDocs[0];
    if (!target) return;
    setBusy(true);
    try {
      const imgs = await exportPdfToImages(target.binaryData, imageType);
      setExportedImages(imgs);
      onNotify(`تم استخراج ${imgs.length} صورة عالية الدقة`);
    } finally {
      setBusy(false);
    }
  };

  const handleAddImagesForPdf = async (files: FileList) => {
    const next: Array<{ id: string; name: string; dataUrl: string }> = [];
    for (const file of Array.from(files)) {
      const dataUrl = await new Promise<string>((resolve) => {
        const r = new FileReader();
        r.onload = () => resolve(r.result as string);
        r.readAsDataURL(file);
      });
      next.push({
        id: `img-${Date.now()}-${Math.random().toString(36).slice(2, 5)}`,
        name: file.name,
        dataUrl,
      });
    }
    setPickedImages((prev) => [...prev, ...next]);
  };

  const handleCombineImagesToPdf = async () => {
    if (pickedImages.length === 0) return;
    setBusy(true);
    try {
      const buf = await imagesToPdfBuffer(pickedImages.map((i) => i.dataUrl));
      const cleanName = mergedPdfName.trim().replace(/\.pdf$/i, '') || 'صور مجمعة';
      const now = Date.now();
      const newDoc: StoredDocument = {
        id: `imgpdf-${now}`,
        name: `${cleanName}.pdf`,
        format: 'pdf',
        size: buf.byteLength,
        pageCount: pickedImages.length,
        createdAt: now,
        updatedAt: now,
        binaryData: buf,
      };
      await onSaveNewDocument(newDoc);
      downloadArrayBuffer(buf, newDoc.name, 'application/pdf');
      setPickedImages([]);
      onNotify(`تم دمج ${pickedImages.length} صور في ملف PDF وتنزيله`);
    } finally {
      setBusy(false);
    }
  };

  return (
    <div className="space-y-5 pb-28 md:pb-24">
      <input
        ref={docUploadRef}
        type="file"
        accept=".pdf,.doc,.docx,.rtf,.txt,.html,.htm"
        className="hidden"
        onChange={async (e) => {
          const f = e.target.files?.[0];
          if (f) {
            await handleUploadSourceFile(f);
            e.target.value = '';
          }
        }}
      />
      <input
        ref={imgUploadRef}
        type="file"
        accept="image/*"
        multiple
        className="hidden"
        onChange={async (e) => {
          if (e.target.files && e.target.files.length > 0) {
            await handleAddImagesForPdf(e.target.files);
            e.target.value = '';
          }
        }}
      />

      {/* Mode Switcher */}
      <div className="flex items-center gap-1.5 p-1 rounded-2xl bg-slate-200/70 dark:bg-[#0f1d2b] overflow-x-auto no-scrollbar">
        <button
          type="button"
          onClick={() => setMode('docs')}
          className={`min-h-[42px] px-4 rounded-xl text-xs font-bold whitespace-nowrap flex items-center gap-2 transition-colors ${
            mode === 'docs'
              ? 'bg-white dark:bg-[#0b1520] text-cyan-700 dark:text-cyan-300 shadow-xs'
              : 'text-slate-600 dark:text-slate-300'
          }`}
        >
          <ArrowLeftRight className="w-4 h-4" />
          <span>تحويل PDF و Word</span>
        </button>

        <button
          type="button"
          onClick={() => setMode('pdf2img')}
          className={`min-h-[42px] px-4 rounded-xl text-xs font-bold whitespace-nowrap flex items-center gap-2 transition-colors ${
            mode === 'pdf2img'
              ? 'bg-white dark:bg-[#0b1520] text-cyan-700 dark:text-cyan-300 shadow-xs'
              : 'text-slate-600 dark:text-slate-300'
          }`}
        >
          <FileImage className="w-4 h-4" />
          <span>PDF إلى صور (PNG/JPG)</span>
        </button>

        <button
          type="button"
          onClick={() => setMode('img2pdf')}
          className={`min-h-[42px] px-4 rounded-xl text-xs font-bold whitespace-nowrap flex items-center gap-2 transition-colors ${
            mode === 'img2pdf'
              ? 'bg-white dark:bg-[#0b1520] text-cyan-700 dark:text-cyan-300 shadow-xs'
              : 'text-slate-600 dark:text-slate-300'
          }`}
        >
          <Images className="w-4 h-4" />
          <span>صور إلى PDF</span>
        </button>
      </div>

      {mode === 'docs' && (
        <div className="grid grid-cols-1 lg:grid-cols-12 gap-4 items-start">
          {/* Controls Panel */}
          <div className="lg:col-span-6 rounded-3xl bg-white dark:bg-[#0f1d2b] border border-slate-200/80 dark:border-slate-800 p-5 space-y-5">
            <div className="space-y-2">
              <div className="flex items-center justify-between">
                <label className="text-xs font-bold text-slate-700 dark:text-slate-300">
                  1. المستند المصدر
                </label>
                <button
                  type="button"
                  onClick={() => docUploadRef.current?.click()}
                  className="text-xs font-bold text-cyan-600 dark:text-cyan-400 flex items-center gap-1 hover:underline"
                >
                  <Upload className="w-3.5 h-3.5" />
                  <span>رفع ملف جديد</span>
                </button>
              </div>
              <select
                value={selectedDoc?.id || ''}
                onChange={(e) => {
                  setSourceId(e.target.value);
                  setConvertedResult(null);
                }}
                className="w-full h-12 px-3.5 rounded-2xl bg-slate-50 dark:bg-[#0b1520] border border-slate-200 dark:border-slate-700 text-sm font-semibold text-slate-900 dark:text-slate-100"
              >
                {documents.map((d) => (
                  <option key={d.id} value={d.id}>
                    {d.name} ({d.format.toUpperCase()})
                  </option>
                ))}
              </select>
            </div>

            <div className="space-y-2">
              <label className="block text-xs font-bold text-slate-700 dark:text-slate-300">
                2. الصيغة المطلوبة
              </label>
              <div className="grid grid-cols-2 sm:grid-cols-3 gap-2">
                {TARGET_FORMATS.map((fmt) => {
                  const active = targetFormat === fmt.id;
                  return (
                    <button
                      key={fmt.id}
                      type="button"
                      onClick={() => {
                        setTargetFormat(fmt.id);
                        setConvertedResult(null);
                      }}
                      className={`p-3 rounded-2xl border text-right transition-colors ${
                        active
                          ? 'bg-cyan-500 border-cyan-500 text-slate-950'
                          : 'bg-slate-50 dark:bg-[#0b1520] border-slate-200 dark:border-slate-800 text-slate-800 dark:text-slate-200 hover:border-cyan-400'
                      }`}
                    >
                      <div className="text-sm font-bold">{fmt.label}</div>
                      <div
                        className={`text-[11px] mt-0.5 ${
                          active ? 'text-slate-900/80 font-medium' : 'text-slate-500 dark:text-slate-400'
                        }`}
                      >
                        {fmt.desc}
                      </div>
                    </button>
                  );
                })}
              </div>
            </div>

            <button
              type="button"
              disabled={!selectedDoc || busy}
              onClick={handleConvertDoc}
              className="m3-press w-full h-12 rounded-2xl bg-cyan-500 text-slate-950 text-sm font-bold hover:bg-cyan-400 disabled:opacity-50 flex items-center justify-center gap-2"
            >
              <RefreshCw className={`w-4 h-4 ${busy ? 'animate-spin' : ''}`} />
              <span>تحويل ومعاينة النتيجة</span>
            </button>
          </div>

          {/* Instant Preview & Download Panel */}
          <div className="lg:col-span-6 rounded-3xl bg-white dark:bg-[#0f1d2b] border border-slate-200/80 dark:border-slate-800 p-5 space-y-4">
            <h3 className="text-sm font-bold text-slate-900 dark:text-slate-100">
              معاينة النتيجة قبل التنزيل
            </h3>

            {!convertedResult ? (
              <div className="min-h-[280px] rounded-2xl bg-slate-50 dark:bg-[#0b1520] border border-dashed border-slate-200 dark:border-slate-800 flex flex-col items-center justify-center p-6 text-center">
                <FileText className="w-10 h-10 text-slate-300 dark:text-slate-600 mb-2" />
                <p className="text-xs font-semibold text-slate-500 dark:text-slate-400">
                  اختر الصيغة واضغط على "تحويل ومعاينة النتيجة" لعرض المحتوى المحوّل هنا مع الحفاظ على الاتجاه العربي (RTL).
                </p>
              </div>
            ) : (
              <div className="space-y-4">
                <div className="flex items-center justify-between gap-2 text-xs text-slate-600 dark:text-slate-300">
                  <span className="font-bold truncate">{convertedResult.fileName}</span>
                  <span className="font-mono-num shrink-0">
                    {formatBytes(convertedResult.buffer.byteLength)}
                  </span>
                </div>

                {convertedResult.pdfPreviewUrl ? (
                  <div className="rounded-2xl bg-slate-100 dark:bg-[#0b1520] p-3 flex justify-center max-h-80 overflow-y-auto">
                    <img
                      src={convertedResult.pdfPreviewUrl}
                      alt="معاينة PDF المحول"
                      className="max-h-72 rounded shadow"
                    />
                  </div>
                ) : (
                  <div
                    dir="rtl"
                    className="rounded-2xl bg-slate-50 dark:bg-[#0b1520] border border-slate-200 dark:border-slate-800 p-4 max-h-72 overflow-y-auto text-sm leading-relaxed text-slate-800 dark:text-slate-200 space-y-2"
                    dangerouslySetInnerHTML={{
                      __html: convertedResult.htmlPreview || '',
                    }}
                  />
                )}

                <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5">
                  <button
                    type="button"
                    onClick={() =>
                      downloadArrayBuffer(
                        convertedResult.buffer,
                        convertedResult.fileName,
                        convertedResult.mimeType
                      )
                    }
                    className="m3-press h-12 rounded-2xl bg-cyan-500 text-slate-950 text-xs font-bold hover:bg-cyan-400 flex items-center justify-center gap-2"
                  >
                    <Download className="w-4 h-4" />
                    <span>تنزيل الملف الآن</span>
                  </button>
                  <button
                    type="button"
                    onClick={handleSaveConvertedToLibrary}
                    className="m3-press h-12 rounded-2xl bg-slate-100 dark:bg-slate-800 text-slate-900 dark:text-slate-100 text-xs font-bold hover:bg-slate-200 dark:hover:bg-slate-700 flex items-center justify-center gap-2"
                  >
                    <Save className="w-4 h-4 text-emerald-500" />
                    <span>حفظ في المستندات</span>
                  </button>
                </div>
              </div>
            )}
          </div>
        </div>
      )}

      {mode === 'pdf2img' && (
        <div className="rounded-3xl bg-white dark:bg-[#0f1d2b] border border-slate-200/80 dark:border-slate-800 p-5 space-y-4">
          <div className="flex flex-col md:flex-row md:items-end gap-3">
            <div className="flex-1">
              <label className="block text-xs font-bold text-slate-700 dark:text-slate-300 mb-1.5">
                اختر ملف PDF
              </label>
              <select
                value={selectedDoc?.format === 'pdf' ? selectedDoc.id : pdfDocs[0]?.id || ''}
                onChange={(e) => {
                  setSourceId(e.target.value);
                  setExportedImages([]);
                }}
                className="w-full h-12 px-3.5 rounded-2xl bg-slate-50 dark:bg-[#0b1520] border border-slate-200 dark:border-slate-700 text-sm font-semibold"
              >
                {pdfDocs.map((d) => (
                  <option key={d.id} value={d.id}>
                    {d.name} ({d.pageCount || 1} ص)
                  </option>
                ))}
              </select>
            </div>

            <div className="w-full md:w-40">
              <label className="block text-xs font-bold text-slate-700 dark:text-slate-300 mb-1.5">
                صيغة الصورة
              </label>
              <select
                value={imageType}
                onChange={(e) => setImageType(e.target.value as 'png' | 'jpeg')}
                className="w-full h-12 px-3.5 rounded-2xl bg-slate-50 dark:bg-[#0b1520] border border-slate-200 dark:border-slate-700 text-sm font-semibold"
              >
                <option value="png">PNG عالية الدقة</option>
                <option value="jpeg">JPG مضغوطة</option>
              </select>
            </div>

            <button
              type="button"
              disabled={pdfDocs.length === 0 || busy}
              onClick={handlePdfToImages}
              className="m3-press h-12 px-6 rounded-2xl bg-cyan-500 text-slate-950 text-xs font-bold hover:bg-cyan-400 disabled:opacity-50 shrink-0"
            >
              استخراج الصفحات كصور
            </button>
          </div>

          {exportedImages.length > 0 && (
            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-4 pt-2">
              {exportedImages.map((img) => (
                <div
                  key={img.name}
                  className="rounded-2xl border border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-[#0b1520] p-3 space-y-2.5"
                >
                  <img
                    src={img.dataUrl}
                    alt={img.name}
                    className="w-full h-52 object-contain bg-white rounded-xl"
                  />
                  <div className="flex items-center justify-between gap-2">
                    <span className="text-xs font-bold font-mono-num text-slate-700 dark:text-slate-300">
                      {img.name}
                    </span>
                    <button
                      type="button"
                      onClick={() => downloadDataUrl(img.dataUrl, img.name)}
                      className="min-h-[38px] px-3 rounded-xl bg-cyan-500 text-slate-950 text-xs font-bold flex items-center gap-1 hover:bg-cyan-400"
                    >
                      <Download className="w-3.5 h-3.5" />
                      <span>تنزيل</span>
                    </button>
                  </div>
                </div>
              ))}
            </div>
          )}
        </div>
      )}

      {mode === 'img2pdf' && (
        <div className="rounded-3xl bg-white dark:bg-[#0f1d2b] border border-slate-200/80 dark:border-slate-800 p-5 space-y-4">
          <div className="flex flex-wrap items-center justify-between gap-3">
            <div>
              <h3 className="text-sm font-bold text-slate-900 dark:text-slate-100">
                تجميع عدة صور في ملف PDF واحد
              </h3>
              <p className="text-xs text-slate-500 dark:text-slate-400 mt-0.5">
                أضف صوراً بصيغة PNG أو JPG وسيتم تنسيقها تلقائياً على صفحات A4.
              </p>
            </div>
            <button
              type="button"
              onClick={() => imgUploadRef.current?.click()}
              className="min-h-[44px] px-4 rounded-2xl bg-cyan-500/15 text-cyan-700 dark:text-cyan-300 text-xs font-bold flex items-center gap-2"
            >
              <ImagePlus className="w-4 h-4" />
              <span>إضافة صور</span>
            </button>
          </div>

          {pickedImages.length > 0 && (
            <>
              <div className="grid grid-cols-2 sm:grid-cols-4 gap-3">
                {pickedImages.map((item, idx) => (
                  <div
                    key={item.id}
                    className="relative rounded-2xl border border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-[#0b1520] p-2"
                  >
                    <img
                      src={item.dataUrl}
                      alt={item.name}
                      className="w-full h-32 object-cover rounded-xl"
                    />
                    <div className="flex items-center justify-between mt-2 px-1">
                      <span className="text-[11px] font-bold font-mono-num text-slate-600 dark:text-slate-300">
                        ص {idx + 1}
                      </span>
                      <button
                        type="button"
                        onClick={() =>
                          setPickedImages((prev) => prev.filter((p) => p.id !== item.id))
                        }
                        aria-label="إزالة الصورة"
                        className="p-1.5 rounded-lg text-rose-500 hover:bg-rose-50 dark:hover:bg-rose-950/40"
                      >
                        <Trash2 className="w-3.5 h-3.5" />
                      </button>
                    </div>
                  </div>
                ))}
              </div>

              <div className="flex flex-col sm:flex-row gap-2.5 pt-2">
                <input
                  type="text"
                  value={mergedPdfName}
                  onChange={(e) => setMergedPdfName(e.target.value)}
                  placeholder="اسم ملف PDF"
                  className="flex-1 h-12 px-4 rounded-2xl bg-slate-50 dark:bg-[#0b1520] border border-slate-200 dark:border-slate-700 text-sm"
                />
                <button
                  type="button"
                  disabled={busy}
                  onClick={handleCombineImagesToPdf}
                  className="m3-press h-12 px-6 rounded-2xl bg-cyan-500 text-slate-950 text-xs font-bold hover:bg-cyan-400 flex items-center justify-center gap-2 shrink-0"
                >
                  <Check className="w-4 h-4" />
                  <span>إنشاء وحفظ PDF ({pickedImages.length} صور)</span>
                </button>
              </div>
            </>
          )}
        </div>
      )}
    </div>
  );
};
