import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  Check,
  Edit3,
  FileText,
  FileType2,
  FolderOpen,
  Layers,
  MoreVertical,
  PenTool,
  RefreshCw,
  ScanLine,
  Search,
  Share2,
  Trash2,
  Upload,
  X,
} from 'lucide-react';
import { DocumentFilter, StoredDocument } from '../types/document';
import { formatBytes, formatRelativeDate } from '../utils/fileHelpers';
import { getDocumentThumbnail, getDocumentThumbnailKey } from '../utils/thumbnailCache';
import { BottomSheet } from './BottomSheet';

interface FilesHubProps {
  documents: StoredDocument[];
  activeFilter?: DocumentFilter;
  onFilterChange?: (filter: DocumentFilter) => void;
  onOpenEditor: (doc: StoredDocument) => void;
  onOpenConverter: (doc: StoredDocument) => void;
  onOpenScanner: () => void;
  onImportFiles: (files: FileList) => Promise<void>;
  onRenameDocument: (id: string, newName: string) => Promise<void>;
  onDeleteDocument: (id: string) => Promise<void>;
  onShareDocument: (doc: StoredDocument) => Promise<void>;
  onMergePdfs: (docIds: string[]) => Promise<void>;
}

interface ThumbnailPreviewProps {
  doc: StoredDocument;
}

const DocumentThumbnailPreview: React.FC<ThumbnailPreviewProps> = ({ doc }) => {
  const [thumbUrl, setThumbUrl] = useState<string | null>(null);
  const thumbKey = getDocumentThumbnailKey(doc);

  useEffect(() => {
    let cancelled = false;
    getDocumentThumbnail(doc)
      .then((url) => {
        if (!cancelled) setThumbUrl(url);
      })
      .catch(() => {
        if (!cancelled) setThumbUrl(null);
      });
    return () => {
      cancelled = true;
    };
  }, [doc, thumbKey]);

  const isPdf = doc.format === 'pdf';
  const isWord = doc.format === 'docx' || doc.format === 'doc';

  const cornerBadge = doc.isScanned
    ? {
        bg: 'bg-[#a7f3d0] text-[#065f46]',
        Icon: ScanLine,
        label: 'ممسوحة',
      }
    : isPdf
    ? {
        bg: 'bg-[#eab696] text-[#7c2d12]',
        Icon: FileText,
        label: 'PDF',
      }
    : isWord
    ? {
        bg: doc.format === 'doc' ? 'bg-[#c7d2fe] text-[#1e3a8a]' : 'bg-[#9ae6b4] text-[#064e3b]',
        Icon: FileType2,
        label: 'Word',
      }
    : {
        bg: 'bg-[#cbd5e1] text-[#0f172a]',
        Icon: FileText,
        label: doc.format.toUpperCase(),
      };

  const BadgeIcon = cornerBadge.Icon;

  return (
    <div className="relative w-full overflow-visible">
      {/* Crisp white document sheet thumbnail */}
      <div className="aspect-[1.06/1] w-full rounded-2xl overflow-hidden bg-white shadow-[0_10px_28px_rgba(0,0,0,0.45)] transition-transform duration-200 group-hover:scale-[1.02]">
        {thumbUrl ? (
          <img
            src={thumbUrl}
            alt={doc.name}
            loading="lazy"
            className="w-full h-full object-cover object-top block select-none pointer-events-none"
          />
        ) : (
          <div className="w-full h-full bg-slate-100 flex flex-col justify-between p-4 animate-pulse">
            <div className="space-y-2">
              <div className="h-3 w-3/4 rounded bg-slate-200" />
              <div className="h-2 w-full rounded bg-slate-200/80" />
              <div className="h-2 w-5/6 rounded bg-slate-200/80" />
              <div className="h-2 w-2/3 rounded bg-slate-200/80" />
            </div>
            <div className="h-2 w-1/3 rounded bg-slate-200/70" />
          </div>
        )}
      </div>

      {/* Rounded-square colored file-type icon tile overlapping the top-right corner */}
      <div
        title={cornerBadge.label}
        className={`absolute -top-2 -right-2 w-9 h-9 rounded-xl ${cornerBadge.bg} shadow-md flex items-center justify-center pointer-events-none`}
      >
        <BadgeIcon className="w-4 h-4 stroke-[2.2]" />
      </div>

      {/* Subtle signed check dot on top-left corner when signed */}
      {doc.signed && (
        <div
          title="مستند موقّع"
          className="absolute top-2 left-2 w-6 h-6 rounded-full bg-emerald-500 text-slate-950 shadow-md flex items-center justify-center pointer-events-none"
        >
          <Check className="w-3.5 h-3.5 stroke-[2.6]" />
        </div>
      )}
    </div>
  );
};

export const FilesHub: React.FC<FilesHubProps> = ({
  documents,
  activeFilter,
  onFilterChange,
  onOpenEditor,
  onOpenConverter,
  onOpenScanner,
  onImportFiles,
  onRenameDocument,
  onDeleteDocument,
  onShareDocument,
  onMergePdfs,
}) => {
  const [search, setSearch] = useState('');
  const [internalFilter, setInternalFilter] = useState<DocumentFilter>('all');
  const filter = activeFilter ?? internalFilter;
  const setFilter = (next: DocumentFilter) => {
    setInternalFilter(next);
    onFilterChange?.(next);
  };
  const [activeDoc, setActiveDoc] = useState<StoredDocument | null>(null);
  const [renameMode, setRenameMode] = useState(false);
  const [renameText, setRenameText] = useState('');
  const [mergeSheetOpen, setMergeSheetOpen] = useState(false);
  const [mergeSelectedIds, setMergeSelectedIds] = useState<string[]>([]);
  const fileInputRef = useRef<HTMLInputElement>(null);

  const filteredDocs = useMemo(() => {
    const q = search.trim().toLowerCase();
    return documents.filter((doc) => {
      if (filter === 'pdf' && doc.format !== 'pdf') return false;
      if (filter === 'word' && doc.format !== 'docx' && doc.format !== 'doc') return false;
      if (filter === 'scanned' && !doc.isScanned) return false;
      if (q && !doc.name.toLowerCase().includes(q)) return false;
      return true;
    });
  }, [documents, filter, search]);

  const pdfDocs = useMemo(() => documents.filter((d) => d.format === 'pdf'), [documents]);

  const counts = useMemo(
    () => ({
      all: documents.length,
      pdf: documents.filter((d) => d.format === 'pdf').length,
      word: documents.filter((d) => d.format === 'docx' || d.format === 'doc').length,
      scanned: documents.filter((d) => d.isScanned).length,
    }),
    [documents]
  );

  const formatLabel = (fmt: string) => {
    if (fmt === 'pdf') return 'PDF';
    if (fmt === 'docx') return 'Word (.docx)';
    if (fmt === 'doc') return 'Word 97-2003 (.doc)';
    return fmt.toUpperCase();
  };

  const openMenu = (doc: StoredDocument, e: React.MouseEvent) => {
    e.stopPropagation();
    const base = doc.name.includes('.')
      ? doc.name.slice(0, doc.name.lastIndexOf('.'))
      : doc.name;
    setActiveDoc(doc);
    setRenameMode(false);
    setRenameText(base);
  };

  const handleConfirmRename = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!activeDoc || !renameText.trim()) return;
    await onRenameDocument(activeDoc.id, renameText.trim());
    setRenameMode(false);
    setActiveDoc(null);
  };

  const toggleMergeSelection = (id: string) => {
    setMergeSelectedIds((prev) =>
      prev.includes(id) ? prev.filter((item) => item !== id) : [...prev, id]
    );
  };

  const handleRunMerge = async () => {
    if (mergeSelectedIds.length < 2) return;
    await onMergePdfs(mergeSelectedIds);
    setMergeSelectedIds([]);
    setMergeSheetOpen(false);
  };

  return (
    <div className="space-y-5 pb-28 md:pb-24">
      {/* Hidden multi-file picker */}
      <input
        ref={fileInputRef}
        type="file"
        multiple
        accept=".pdf,.doc,.docx,.rtf,.txt,.html,.htm,image/*"
        className="hidden"
        onChange={async (e) => {
          if (e.target.files && e.target.files.length > 0) {
            await onImportFiles(e.target.files);
            e.target.value = '';
          }
        }}
      />

      {/* Pill Search Input + Clean Text/Glow Filter Tabs */}
      <section className="space-y-4" aria-label="البحث والتصفية">
        <div className="relative">
          <Search className="w-5 h-5 text-slate-400 absolute right-4 top-1/2 -translate-y-1/2 pointer-events-none" />
          <input
            type="search"
            value={search}
            onChange={(e) => setSearch(e.target.value)}
            placeholder="البحث في المستندات..."
            className="w-full h-12 pr-12 pl-10 rounded-full bg-white dark:bg-[#1a2938] border border-slate-200/80 dark:border-slate-700/35 text-sm text-slate-900 dark:text-slate-100 placeholder:text-slate-400 dark:placeholder:text-slate-400/80 focus:outline-none focus:ring-2 focus:ring-cyan-400/45 transition-colors"
          />
          {search && (
            <button
              type="button"
              onClick={() => setSearch('')}
              aria-label="مسح البحث"
              className="absolute left-2.5 top-1/2 -translate-y-1/2 min-h-[36px] min-w-[36px] flex items-center justify-center rounded-full text-slate-400 hover:text-slate-700 dark:hover:text-slate-200"
            >
              <X className="w-4 h-4" />
            </button>
          )}
        </div>

        <div className="flex items-center justify-between gap-2">
          <div
            role="tablist"
            aria-label="تصفية المستندات"
            className="flex items-center gap-2 overflow-x-auto no-scrollbar py-1"
          >
            {(
              [
                { id: 'all', label: `الكل (${counts.all})` },
                { id: 'pdf', label: `PDF (${counts.pdf})` },
                { id: 'word', label: `Word (${counts.word})` },
                { id: 'scanned', label: `ممسوحة (${counts.scanned})` },
              ] as const
            ).map((tab) => {
              const active = filter === tab.id;
              return (
                <button
                  key={tab.id}
                  role="tab"
                  aria-selected={active}
                  type="button"
                  onClick={() => setFilter(tab.id)}
                  className={`min-h-[36px] px-4 py-1.5 rounded-full text-xs whitespace-nowrap shrink-0 transition-all font-mono-num ${
                    active
                      ? 'bg-gradient-to-b from-[#38e8ff] to-[#06b6d4] text-slate-950 font-extrabold shadow-[0_0_18px_rgba(34,211,238,0.45)]'
                      : 'text-slate-600 dark:text-slate-300 hover:text-slate-900 dark:hover:text-white font-semibold'
                  }`}
                >
                  {tab.label}
                </button>
              );
            })}
          </div>

          {pdfDocs.length >= 2 && (
            <button
              type="button"
              onClick={() => {
                setMergeSelectedIds(pdfDocs.slice(0, 2).map((d) => d.id));
                setMergeSheetOpen(true);
              }}
              className="min-h-[36px] px-2.5 rounded-full text-xs font-semibold text-slate-500 dark:text-slate-400 hover:text-cyan-500 dark:hover:text-cyan-300 flex items-center gap-1 whitespace-nowrap shrink-0 transition-colors"
            >
              <Layers className="w-3.5 h-3.5 shrink-0" />
              <span className="hidden sm:inline">دمج PDF</span>
            </button>
          )}
        </div>
      </section>

      {/* Frameless Borderless 2-Column Document Grid */}
      <section aria-label="قائمة المستندات">
        {filteredDocs.length === 0 ? (
          <div className="py-16 px-6 text-center space-y-3">
            <div className="w-14 h-14 mx-auto rounded-2xl bg-slate-200/70 dark:bg-[#1a2938] text-slate-400 flex items-center justify-center">
              <FolderOpen className="w-7 h-7" />
            </div>
            <p className="text-sm font-bold text-slate-800 dark:text-slate-200">
              لا توجد مستندات مطابقة
            </p>
            <p className="text-xs text-slate-500 dark:text-slate-400">
              امسح ورقة جديدة بالكاميرا أو استورد ملف PDF أو Word من جهازك.
            </p>
            <div className="flex items-center justify-center gap-2 pt-2">
              <button
                type="button"
                onClick={onOpenScanner}
                className="min-h-[44px] px-4 rounded-full bg-gradient-to-b from-[#38e8ff] to-[#06b6d4] text-slate-950 text-xs font-bold shadow-[0_0_18px_rgba(34,211,238,0.4)]"
              >
                مسح جديد
              </button>
              <button
                type="button"
                onClick={() => fileInputRef.current?.click()}
                className="min-h-[44px] px-4 rounded-full bg-slate-200 dark:bg-[#1a2938] text-slate-800 dark:text-slate-200 text-xs font-bold flex items-center gap-1.5"
              >
                <Upload className="w-4 h-4" />
                <span>استيراد ملف</span>
              </button>
            </div>
          </div>
        ) : (
          <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-4 gap-x-5 gap-y-7 pt-1 px-1">
            {filteredDocs.map((doc) => (
              <article
                key={doc.id}
                onClick={() => onOpenEditor(doc)}
                role="button"
                tabIndex={0}
                onKeyDown={(e) => {
                  if (e.key === 'Enter' || e.key === ' ') {
                    e.preventDefault();
                    onOpenEditor(doc);
                  }
                }}
                className="group cursor-pointer flex flex-col focus:outline-none"
              >
                {/* Title Row directly above thumbnail (borderless) */}
                <div className="flex items-center justify-between gap-1 mb-2.5 min-h-[24px]">
                  <h3 className="text-[13px] font-bold text-slate-900 dark:text-slate-100 truncate group-hover:text-cyan-600 dark:group-hover:text-cyan-300 transition-colors">
                    {doc.name}
                  </h3>
                  <button
                    type="button"
                    onClick={(e) => openMenu(doc, e)}
                    aria-label={`خيارات ${doc.name}`}
                    className="min-h-[32px] min-w-[28px] -ml-1 flex items-center justify-center rounded-full text-slate-400 hover:text-slate-700 dark:hover:text-slate-200 hover:bg-slate-200/50 dark:hover:bg-[#1a2938] shrink-0 transition-colors"
                  >
                    <MoreVertical className="w-4 h-4" />
                  </button>
                </div>

                {/* Page Thumbnail Preview with Floating Corner File-Type Icon Tile */}
                <DocumentThumbnailPreview doc={doc} />

                {/* Concise timestamp directly on dark canvas */}
                <div className="mt-2.5 flex items-center justify-center sm:justify-start gap-1.5 text-[11px] text-slate-500 dark:text-slate-400 leading-tight">
                  <span>{formatRelativeDate(doc.updatedAt)}</span>
                  {doc.signed && (
                    <>
                      <span aria-hidden="true">·</span>
                      <span className="text-emerald-600 dark:text-emerald-400 font-semibold">
                        موقّع
                      </span>
                    </>
                  )}
                </div>
              </article>
            ))}
          </div>
        )}
      </section>

      {/* File Context Bottom Sheet */}
      <BottomSheet
        open={!!activeDoc}
        onClose={() => {
          setActiveDoc(null);
          setRenameMode(false);
        }}
        title={activeDoc?.name}
        subtitle={
          activeDoc
            ? `${formatLabel(activeDoc.format)} · ${formatBytes(activeDoc.size)}`
            : undefined
        }
      >
        {activeDoc && (
          <div className="space-y-1.5">
            {renameMode ? (
              <form onSubmit={handleConfirmRename} className="space-y-3 p-1">
                <label className="block text-xs font-bold text-slate-600 dark:text-slate-300">
                  الاسم الجديد للمستند
                </label>
                <div className="flex items-center h-12 px-4 rounded-xl bg-slate-50 dark:bg-[#0b1520] border border-slate-200 dark:border-slate-700 focus-within:ring-2 focus-within:ring-cyan-500">
                  <input
                    type="text"
                    value={renameText}
                    onChange={(e) => setRenameText(e.target.value)}
                    autoFocus
                    className="flex-1 min-w-0 bg-transparent text-sm text-slate-900 dark:text-slate-100 focus:outline-none"
                  />
                  {activeDoc.name.includes('.') && (
                    <span dir="ltr" className="text-xs font-mono-num font-bold text-slate-400 shrink-0 pr-2">
                      .{activeDoc.name.split('.').pop()}
                    </span>
                  )}
                </div>
                <div className="flex items-center gap-2">
                  <button
                    type="submit"
                    className="flex-1 h-11 rounded-xl bg-cyan-500 text-slate-950 text-sm font-bold hover:bg-cyan-400"
                  >
                    حفظ الاسم
                  </button>
                  <button
                    type="button"
                    onClick={() => setRenameMode(false)}
                    className="h-11 px-4 rounded-xl bg-slate-100 dark:bg-slate-800 text-slate-700 dark:text-slate-200 text-sm font-semibold"
                  >
                    إلغاء
                  </button>
                </div>
              </form>
            ) : (
              <>
                <button
                  type="button"
                  onClick={() => {
                    const target = activeDoc;
                    setActiveDoc(null);
                    onOpenEditor(target);
                  }}
                  className="w-full min-h-[52px] px-4 rounded-2xl flex items-center gap-3.5 text-right hover:bg-slate-100 dark:hover:bg-slate-800/70 transition-colors"
                >
                  <PenTool className="w-5 h-5 text-cyan-600 dark:text-cyan-400 shrink-0" />
                  <span className="text-sm font-semibold text-slate-900 dark:text-slate-100">
                    فتح للتوقيع والتحرير
                  </span>
                </button>

                <button
                  type="button"
                  onClick={() => {
                    const target = activeDoc;
                    setActiveDoc(null);
                    onOpenConverter(target);
                  }}
                  className="w-full min-h-[52px] px-4 rounded-2xl flex items-center gap-3.5 text-right hover:bg-slate-100 dark:hover:bg-slate-800/70 transition-colors"
                >
                  <RefreshCw className="w-5 h-5 text-sky-600 dark:text-sky-400 shrink-0" />
                  <span className="text-sm font-semibold text-slate-900 dark:text-slate-100">
                    تحويل الصيغة (PDF / Word / صور)
                  </span>
                </button>

                <button
                  type="button"
                  onClick={() => setRenameMode(true)}
                  className="w-full min-h-[52px] px-4 rounded-2xl flex items-center gap-3.5 text-right hover:bg-slate-100 dark:hover:bg-slate-800/70 transition-colors"
                >
                  <Edit3 className="w-5 h-5 text-slate-600 dark:text-slate-300 shrink-0" />
                  <span className="text-sm font-semibold text-slate-900 dark:text-slate-100">
                    إعادة تسمية
                  </span>
                </button>

                <button
                  type="button"
                  onClick={async () => {
                    const target = activeDoc;
                    setActiveDoc(null);
                    await onShareDocument(target);
                  }}
                  className="w-full min-h-[52px] px-4 rounded-2xl flex items-center gap-3.5 text-right hover:bg-slate-100 dark:hover:bg-slate-800/70 transition-colors"
                >
                  <Share2 className="w-5 h-5 text-emerald-600 dark:text-emerald-400 shrink-0" />
                  <span className="text-sm font-semibold text-slate-900 dark:text-slate-100">
                    مشاركة أو تنزيل الملف
                  </span>
                </button>

                <div className="my-1 border-t border-slate-100 dark:border-slate-800" />

                <button
                  type="button"
                  onClick={async () => {
                    const id = activeDoc.id;
                    setActiveDoc(null);
                    await onDeleteDocument(id);
                  }}
                  className="w-full min-h-[52px] px-4 rounded-2xl flex items-center gap-3.5 text-right hover:bg-rose-50 dark:hover:bg-rose-950/40 transition-colors"
                >
                  <Trash2 className="w-5 h-5 text-rose-600 dark:text-rose-400 shrink-0" />
                  <span className="text-sm font-semibold text-rose-600 dark:text-rose-400">
                    حذف المستند
                  </span>
                </button>
              </>
            )}
          </div>
        )}
      </BottomSheet>

      {/* Merge PDFs Bottom Sheet */}
      <BottomSheet
        open={mergeSheetOpen}
        onClose={() => setMergeSheetOpen(false)}
        title="دمج ملفات PDF"
        subtitle="اختر ملفين أو أكثر لدمجها في مستند واحد"
      >
        <div className="space-y-3">
          <div className="space-y-2 max-h-64 overflow-y-auto">
            {pdfDocs.map((d) => {
              const checked = mergeSelectedIds.includes(d.id);
              return (
                <button
                  key={d.id}
                  type="button"
                  onClick={() => toggleMergeSelection(d.id)}
                  className={`w-full min-h-[52px] px-3.5 py-2.5 rounded-2xl border flex items-center justify-between gap-3 text-right transition-colors ${
                    checked
                      ? 'bg-cyan-50 dark:bg-cyan-950/35 border-cyan-500 text-cyan-950 dark:text-cyan-100'
                      : 'bg-slate-50 dark:bg-[#0b1520] border-slate-200 dark:border-slate-800 text-slate-800 dark:text-slate-200'
                  }`}
                >
                  <div className="min-w-0">
                    <div className="text-sm font-semibold truncate">{d.name}</div>
                    <div className="text-xs text-slate-500 dark:text-slate-400 font-mono-num">
                      {d.pageCount || 1} صفحة · {formatBytes(d.size)}
                    </div>
                  </div>
                  <div
                    className={`w-5 h-5 rounded-md border-2 flex items-center justify-center shrink-0 ${
                      checked
                        ? 'bg-cyan-500 border-cyan-500 text-slate-950'
                        : 'border-slate-400 dark:border-slate-600'
                    }`}
                  >
                    {checked && <span className="text-xs font-bold">✓</span>}
                  </div>
                </button>
              );
            })}
          </div>
          <button
            type="button"
            onClick={handleRunMerge}
            disabled={mergeSelectedIds.length < 2}
            className="w-full h-12 rounded-2xl bg-cyan-500 text-slate-950 text-sm font-bold hover:bg-cyan-400 disabled:opacity-50"
          >
            دمج {mergeSelectedIds.length} ملفات الآن
          </button>
        </div>
      </BottomSheet>
    </div>
  );
};
