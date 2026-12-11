import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { AnimatePresence, motion } from 'motion/react';
import {
  Camera,
  Clock,
  FileText,
  FileType2,
  Menu,
  Moon,
  ScanLine,
  Sun,
  Upload,
  WifiOff,
} from 'lucide-react';
import {
  AppTab,
  ConverterShortcutPreset,
  DocumentFilter,
  SavedSignature,
  StoredDocument,
} from './types/document';
import {
  deleteDocumentById,
  deleteSignatureById,
  getAllDocuments,
  getAllSignatures,
  getSeedFlag,
  getStoredTheme,
  saveDocument,
  saveSignatureItem,
  setSeedFlag,
  setStoredTheme,
} from './utils/storage';
import { createInitialSamples } from './utils/sampleDocs';
import { getDocumentHtmlAndText, importUploadedFile } from './utils/converterEngine';
import { flattenAnnotationsToPdf, mergePdfBuffers } from './utils/pdfEngine';
import { htmlToLegacyDocBuffer, injectAnnotationsIntoDocxBuffer } from './utils/wordEngine';
import {
  formatBytes,
  formatRelativeDate,
  getMimeTypeForFormat,
  shareOrDownloadDocument,
} from './utils/fileHelpers';
import { useOnlineStatus } from './hooks/usePWAInstall';
import { FilesHub } from './components/FilesHub';
import { ScannerStudio } from './components/ScannerStudio';
import { DocumentEditor } from './components/DocumentEditor';
import { ConverterStudio } from './components/ConverterStudio';
import { SideDrawer } from './components/SideDrawer';
import { BottomSheet } from './components/BottomSheet';
import { Snackbar, SnackbarMessage } from './components/Snackbar';
import { PWAInstallButton } from './components/PWAInstallButton';

export default function App() {
  const [activeTab, setActiveTab] = useState<AppTab>('files');
  const [drawerOpen, setDrawerOpen] = useState(false);
  const [recentSheetOpen, setRecentSheetOpen] = useState(false);
  const [settingsSheetOpen, setSettingsSheetOpen] = useState(false);
  const [activeFilter, setActiveFilter] = useState<DocumentFilter>('all');
  const [theme, setTheme] = useState<'light' | 'dark'>(() => getStoredTheme());
  const [documents, setDocuments] = useState<StoredDocument[]>([]);
  const [signatures, setSignatures] = useState<SavedSignature[]>([]);
  const [activeEditorDoc, setActiveEditorDoc] = useState<StoredDocument | null>(null);
  const [converterTargetDoc, setConverterTargetDoc] = useState<StoredDocument | null>(null);
  const [converterPreset, setConverterPreset] = useState<ConverterShortcutPreset | null>(null);
  const [cameraLaunchKey, setCameraLaunchKey] = useState(0);
  const [loadingInit, setLoadingInit] = useState(true);
  const [snackbar, setSnackbar] = useState<SnackbarMessage | null>(null);

  const fabInputRef = useRef<HTMLInputElement>(null);
  const snackTimerRef = useRef<number | null>(null);
  const isOnline = useOnlineStatus();

  const notify = useCallback(
    (
      text: string,
      tone: 'success' | 'error' | 'info' = 'success',
      actionLabel?: string,
      onAction?: () => void
    ) => {
      if (snackTimerRef.current) window.clearTimeout(snackTimerRef.current);
      setSnackbar({ id: Date.now(), text, tone, actionLabel, onAction });
      snackTimerRef.current = window.setTimeout(
        () => {
          setSnackbar(null);
        },
        actionLabel ? 5500 : 3400
      );
    },
    []
  );

  // Sync Tailwind dark class & meta theme-color
  useEffect(() => {
    const root = document.documentElement;
    if (theme === 'dark') {
      root.classList.add('dark');
    } else {
      root.classList.remove('dark');
    }
    setStoredTheme(theme);
    const meta = document.querySelector('meta[name="theme-color"]');
    if (meta) {
      meta.setAttribute('content', theme === 'dark' ? '#0b1520' : '#0891B2');
    }
  }, [theme]);

  // Load IndexedDB & seed sample documents on first launch
  useEffect(() => {
    let mounted = true;
    async function init() {
      try {
        let docs = await getAllDocuments();
        let sigs = await getAllSignatures();

        if (!getSeedFlag() && docs.length === 0) {
          const seeded = await createInitialSamples();
          for (const d of seeded.documents) {
            await saveDocument(d);
          }
          for (const s of seeded.signatures) {
            await saveSignatureItem(s);
          }
          setSeedFlag();
          docs = await getAllDocuments();
          sigs = await getAllSignatures();
        }

        if (mounted) {
          setDocuments(docs);
          setSignatures(sigs);
          if (docs.length > 0) {
            setActiveEditorDoc(docs[0]);
          }
        }
      } finally {
        if (mounted) setLoadingInit(false);
      }
    }
    init();
    return () => {
      mounted = false;
    };
  }, []);

  const handleImportFiles = async (files: FileList) => {
    const imported: StoredDocument[] = [];
    for (const f of Array.from(files)) {
      try {
        const doc = await importUploadedFile(f);
        await saveDocument(doc);
        imported.push(doc);
      } catch {
        notify(`تعذر استيراد الملف ${f.name}`, 'error');
      }
    }
    if (imported.length > 0) {
      const updated = await getAllDocuments();
      setDocuments(updated);
      setActiveEditorDoc(imported[0]);
      notify(`تم استيراد ${imported.length} ملف بنجاح`);
    }
  };

  const handleCreateOrUpdateDoc = async (doc: StoredDocument) => {
    await saveDocument(doc);
    const updated = await getAllDocuments();
    setDocuments(updated);
    setActiveEditorDoc((prev) => (prev?.id === doc.id ? doc : prev));
  };

  const handleRenameDoc = async (id: string, newName: string) => {
    const target = documents.find((d) => d.id === id);
    if (!target) return;
    const trimmed = newName.trim();
    if (!trimmed) return;
    const ext = target.name.includes('.') ? '.' + target.name.split('.').pop() : '';
    const finalName =
      ext && !trimmed.toLowerCase().endsWith(ext.toLowerCase())
        ? `${trimmed}${ext}`
        : trimmed;
    const updatedDoc: StoredDocument = { ...target, name: finalName, updatedAt: Date.now() };
    await handleCreateOrUpdateDoc(updatedDoc);
    notify('تمت إعادة تسمية المستند');
  };

  const handleDeleteDoc = async (id: string) => {
    await deleteDocumentById(id);
    const updated = await getAllDocuments();
    setDocuments(updated);
    if (activeEditorDoc?.id === id) {
      setActiveEditorDoc(updated[0] || null);
    }
    notify('تم حذف المستند');
  };

  const handleShareDoc = async (doc: StoredDocument) => {
    let dataToShare = doc.binaryData;
    if (doc.annotations && doc.annotations.length > 0) {
      if (doc.format === 'pdf') {
        dataToShare = await flattenAnnotationsToPdf(doc.binaryData, doc.annotations);
      } else if (doc.format === 'docx') {
        dataToShare = await injectAnnotationsIntoDocxBuffer(
          doc.originalBinaryData || doc.binaryData,
          doc.annotations,
          doc.id
        );
      } else if (doc.format === 'doc') {
        const parsed = await getDocumentHtmlAndText(doc);
        dataToShare = await htmlToLegacyDocBuffer(parsed.html, doc.annotations);
      }
    }
    const res = await shareOrDownloadDocument(
      dataToShare,
      doc.name,
      getMimeTypeForFormat(doc.format)
    );
    notify(res === 'shared' ? 'تمت مشاركة المستند' : 'تم تنزيل المستند إلى جهازك');
  };

  const handleMergePdfs = async (docIds: string[]) => {
    const targets = docIds
      .map((id) => documents.find((d) => d.id === id))
      .filter((d): d is StoredDocument => !!d && d.format === 'pdf');
    if (targets.length < 2) return;

    const mergedBuf = await mergePdfBuffers(targets.map((d) => d.binaryData));
    const totalPages = targets.reduce((sum, d) => sum + (d.pageCount || 1), 0);
    const now = Date.now();
    const mergedDoc: StoredDocument = {
      id: `merged-${now}`,
      name: `مستند مدمج (${targets.length}).pdf`,
      format: 'pdf',
      size: mergedBuf.byteLength,
      pageCount: totalPages,
      createdAt: now,
      updatedAt: now,
      binaryData: mergedBuf,
    };
    await handleCreateOrUpdateDoc(mergedDoc);
    setActiveEditorDoc(mergedDoc);
    notify(`تم دمج ${targets.length} ملفات PDF في مستند واحد`);
  };

  const handleSaveScanPdf = async (doc: StoredDocument, openInEditor = false) => {
    await handleCreateOrUpdateDoc(doc);
    setActiveEditorDoc(doc);
    if (openInEditor) {
      setActiveTab('editor');
      notify('تم حفظ المسح وفتحه في استوديو التوقيع');
    } else {
      setActiveTab('files');
      notify('تم حفظ المستند الممسوح في مكتبتك');
    }
  };

  const handleSaveSignature = async (sig: SavedSignature) => {
    await saveSignatureItem(sig);
    const updated = await getAllSignatures();
    setSignatures(updated);
  };

  const handleDeleteSignature = async (id: string) => {
    await deleteSignatureById(id);
    const updated = await getAllSignatures();
    setSignatures(updated);
    notify('تم حذف التوقيع من المحفوظات');
  };

  const docCounts = useMemo(
    () => ({
      all: documents.length,
      pdf: documents.filter((d) => d.format === 'pdf').length,
      word: documents.filter((d) => d.format === 'docx' || d.format === 'doc').length,
      scanned: documents.filter((d) => d.isScanned).length,
    }),
    [documents]
  );

  const recentDocs = useMemo(
    () => [...documents].sort((a, b) => b.updatedAt - a.updatedAt).slice(0, 6),
    [documents]
  );

  const totalStorageBytes = useMemo(
    () => documents.reduce((sum, d) => sum + (d.size || 0), 0),
    [documents]
  );

  const openScannerCamera = useCallback(() => {
    setCameraLaunchKey((k) => k + 1);
    setActiveTab('scanner');
  }, []);

  const tabTitles: Record<AppTab, string> = {
    files: 'المستندات',
    scanner: 'الماسح الضوئي',
    editor: 'التوقيع والتحرير',
    converter: 'التحويل',
  };

  return (
    <div className="min-h-screen flex flex-col bg-[#F4F7FB] dark:bg-[#0b1520] text-slate-900 dark:text-slate-100">
      <input
        ref={fabInputRef}
        type="file"
        multiple
        accept=".pdf,.doc,.docx,.rtf,.txt,.html,.htm,image/*"
        className="hidden"
        onChange={async (e) => {
          if (e.target.files && e.target.files.length > 0) {
            await handleImportFiles(e.target.files);
            e.target.value = '';
          }
        }}
      />

      {/* Unified Right-Edge Swipeable Side Navigation Drawer */}
      <SideDrawer
        open={drawerOpen}
        onOpen={() => setDrawerOpen(true)}
        onClose={() => setDrawerOpen(false)}
        activeTab={activeTab}
        activeFilter={activeFilter}
        docCounts={docCounts}
        theme={theme}
        onToggleTheme={() => setTheme((t) => (t === 'light' ? 'dark' : 'light'))}
        onNavigateTab={setActiveTab}
        onSelectFilter={setActiveFilter}
        onSelectConverterPreset={(preset) => {
          setConverterTargetDoc(null);
          setConverterPreset({ ...preset, id: Date.now() });
          setActiveTab('converter');
        }}
        onOpenSettings={() => setSettingsSheetOpen(true)}
      />

      {/* Sleek Top App Bar (56px) */}
      <header className="sticky top-0 z-30 h-14 px-3 md:px-6 bg-[#F4F7FB]/90 dark:bg-[#0b1520]/95 backdrop-blur-md flex items-center justify-between gap-2 pt-safe">
        <div className="flex items-center gap-2 min-w-0">
          <button
            type="button"
            onClick={() => setDrawerOpen(true)}
            aria-label="فتح القائمة الجانبية"
            className="min-h-[44px] min-w-[44px] flex items-center justify-center rounded-full text-slate-700 dark:text-slate-100 hover:bg-slate-200/60 dark:hover:bg-[#1a2938] transition-colors shrink-0"
          >
            <Menu className="w-5 h-5" />
          </button>
          <h1 className="text-base md:text-lg font-bold text-slate-900 dark:text-white truncate">
            {tabTitles[activeTab]}
          </h1>
        </div>

        <div className="flex items-center gap-1 shrink-0">
          <button
            type="button"
            onClick={() => fabInputRef.current?.click()}
            className="min-h-[40px] px-2.5 rounded-full text-slate-600 dark:text-slate-300 hover:text-cyan-600 dark:hover:text-cyan-300 hover:bg-slate-200/60 dark:hover:bg-[#1a2938] text-xs font-semibold flex items-center gap-1.5 whitespace-nowrap shrink-0 transition-colors"
          >
            <Upload className="w-4 h-4 shrink-0" />
            <span>استيراد</span>
          </button>

          <button
            type="button"
            onClick={() => setRecentSheetOpen(true)}
            className="min-h-[40px] px-2.5 rounded-full text-cyan-700 dark:text-cyan-300/90 hover:bg-slate-200/60 dark:hover:bg-[#1a2938] text-xs font-semibold flex items-center gap-1.5 whitespace-nowrap shrink-0 transition-colors"
          >
            <span>مؤخراً</span>
            <Clock className="w-4 h-4 shrink-0" />
          </button>

          <PWAInstallButton />
        </div>
      </header>

      {/* Offline Banner */}
      {!isOnline && (
        <div className="bg-amber-500 text-slate-950 px-4 py-1.5 text-xs font-bold flex items-center justify-center gap-2">
          <WifiOff className="w-4 h-4" />
          <span>وضع عدم الاتصال — تعمل جميع الأدوات محلياً على جهازك</span>
        </div>
      )}

      {/* Active Screen Viewport */}
      <main className="flex-1 w-full max-w-6xl mx-auto px-4 md:px-6 pt-3">
        {loadingInit ? (
          <div className="py-24 text-center text-sm font-semibold text-slate-500 dark:text-slate-400">
            جارٍ تحميل المستندات...
          </div>
        ) : (
          <AnimatePresence mode="wait">
            <motion.div
              key={activeTab}
              initial={{ opacity: 0, y: 8 }}
              animate={{ opacity: 1, y: 0 }}
              exit={{ opacity: 0, y: -6 }}
              transition={{ duration: 0.16, ease: [0.16, 1, 0.3, 1] }}
            >
              {activeTab === 'files' && (
                <FilesHub
                  documents={documents}
                  activeFilter={activeFilter}
                  onFilterChange={setActiveFilter}
                  onOpenEditor={(doc) => {
                    setActiveEditorDoc(doc);
                    setActiveTab('editor');
                  }}
                  onOpenConverter={(doc) => {
                    setConverterPreset(null);
                    setConverterTargetDoc(doc);
                    setActiveTab('converter');
                  }}
                  onOpenScanner={openScannerCamera}
                  onImportFiles={handleImportFiles}
                  onRenameDocument={handleRenameDoc}
                  onDeleteDocument={handleDeleteDoc}
                  onShareDocument={handleShareDoc}
                  onMergePdfs={handleMergePdfs}
                />
              )}

              {activeTab === 'scanner' && (
                <ScannerStudio
                  cameraLaunchKey={cameraLaunchKey}
                  onSaveDocument={handleSaveScanPdf}
                  onNotify={notify}
                />
              )}

              {activeTab === 'editor' && (
                <DocumentEditor
                  documents={documents}
                  activeDoc={activeEditorDoc}
                  onSelectDoc={setActiveEditorDoc}
                  onUpdateDocument={handleCreateOrUpdateDoc}
                  onCreateDocument={handleCreateOrUpdateDoc}
                  onRenameDocument={handleRenameDoc}
                  signatures={signatures}
                  onSaveSignature={handleSaveSignature}
                  onDeleteSignature={handleDeleteSignature}
                  onNotify={notify}
                />
              )}

              {activeTab === 'converter' && (
                <ConverterStudio
                  documents={documents}
                  initialDoc={converterTargetDoc}
                  preset={converterPreset}
                  onSaveNewDocument={handleCreateOrUpdateDoc}
                  onNotify={notify}
                />
              )}
            </motion.div>
          </AnimatePresence>
        )}
      </main>

      {/* Prominent Lower-Right Glowing Circular Cyan Camera Scanner FAB ("مسح جديد") */}
      {activeTab !== 'scanner' && (
        <div className="fixed bottom-5 right-5 z-30 pb-safe">
          <button
            type="button"
            onClick={openScannerCamera}
            aria-label="مسح جديد بالكاميرا"
            title="مسح جديد"
            className="m3-press w-[72px] h-[72px] rounded-full bg-gradient-to-b from-[#38e8ff] to-[#06b6d4] hover:brightness-110 text-white shadow-[0_0_28px_rgba(34,211,238,0.55)] flex flex-col items-center justify-center gap-1 transition-all"
          >
            <Camera className="w-6 h-6 stroke-[2]" />
            <span className="text-[10px] font-bold leading-none whitespace-nowrap">
              مسح جديد
            </span>
          </button>
        </div>
      )}

      {/* Recent Documents Bottom Sheet ("مؤخراً") */}
      <BottomSheet
        open={recentSheetOpen}
        onClose={() => setRecentSheetOpen(false)}
        title="المستندات الأخيرة"
        subtitle="أحدث الملفات التي تم فتحها أو تعديلها"
      >
        {recentDocs.length === 0 ? (
          <div className="py-8 text-center text-xs text-slate-500 dark:text-slate-400">
            لا توجد مستندات حديثة بعد.
          </div>
        ) : (
          <div className="space-y-1.5">
            {recentDocs.map((doc) => {
              const isWord = doc.format === 'docx' || doc.format === 'doc';
              const isPdf = doc.format === 'pdf';
              return (
                <button
                  key={doc.id}
                  type="button"
                  onClick={() => {
                    setActiveEditorDoc(doc);
                    setActiveTab('editor');
                    setRecentSheetOpen(false);
                  }}
                  className="w-full min-h-[54px] px-3.5 py-2.5 rounded-2xl flex items-center gap-3 text-right hover:bg-slate-100 dark:hover:bg-slate-800/70 transition-colors"
                >
                  <div
                    className={`w-10 h-10 rounded-xl flex items-center justify-center shrink-0 ${
                      doc.isScanned
                        ? 'bg-emerald-500/15 text-emerald-500 dark:text-emerald-400'
                        : isPdf
                        ? 'bg-amber-500/15 text-amber-600 dark:text-amber-400'
                        : isWord
                        ? 'bg-sky-500/15 text-sky-600 dark:text-sky-400'
                        : 'bg-slate-200 dark:bg-slate-800 text-slate-500'
                    }`}
                  >
                    {doc.isScanned ? (
                      <ScanLine className="w-5 h-5" />
                    ) : isWord ? (
                      <FileType2 className="w-5 h-5" />
                    ) : (
                      <FileText className="w-5 h-5" />
                    )}
                  </div>
                  <div className="min-w-0 flex-1">
                    <div className="text-sm font-bold text-slate-900 dark:text-slate-100 truncate">
                      {doc.name}
                    </div>
                    <div className="text-[11px] text-slate-500 dark:text-slate-400 mt-0.5 flex items-center gap-1.5">
                      <span>{formatRelativeDate(doc.updatedAt)}</span>
                      <span aria-hidden="true">·</span>
                      <span className="font-mono-num">{formatBytes(doc.size)}</span>
                      {doc.signed && (
                        <>
                          <span aria-hidden="true">·</span>
                          <span className="text-emerald-500 font-semibold">موقّع</span>
                        </>
                      )}
                    </div>
                  </div>
                </button>
              );
            })}
          </div>
        )}
      </BottomSheet>

      {/* Settings Bottom Sheet ("الإعدادات") */}
      <BottomSheet
        open={settingsSheetOpen}
        onClose={() => setSettingsSheetOpen(false)}
        title="الإعدادات"
        subtitle="مظهر التطبيق والتخزين المحلي"
      >
        <div className="space-y-4">
          <div className="p-3.5 rounded-2xl bg-slate-50 dark:bg-[#0b1520] border border-slate-200 dark:border-slate-800 flex items-center justify-between gap-3">
            <div>
              <div className="text-sm font-bold text-slate-900 dark:text-slate-100">
                مظهر التطبيق
              </div>
              <div className="text-xs text-slate-500 dark:text-slate-400 mt-0.5">
                {theme === 'dark' ? 'النظام الداكن (مُفعّل)' : 'الوضع الفاتح'}
              </div>
            </div>
            <button
              type="button"
              onClick={() => setTheme((t) => (t === 'light' ? 'dark' : 'light'))}
              className="min-h-[42px] px-4 rounded-xl bg-cyan-500 hover:bg-cyan-400 text-slate-950 text-xs font-bold flex items-center gap-2 shrink-0"
            >
              {theme === 'dark' ? (
                <>
                  <Sun className="w-4 h-4" />
                  <span>التبديل للفاتح</span>
                </>
              ) : (
                <>
                  <Moon className="w-4 h-4" />
                  <span>التبديل للداكن</span>
                </>
              )}
            </button>
          </div>

          <div className="p-3.5 rounded-2xl bg-slate-50 dark:bg-[#0b1520] border border-slate-200 dark:border-slate-800 grid grid-cols-3 gap-2 text-center">
            <div>
              <div className="text-base font-extrabold font-mono-num text-cyan-600 dark:text-cyan-400">
                {documents.length}
              </div>
              <div className="text-[11px] text-slate-500 dark:text-slate-400">المستندات</div>
            </div>
            <div>
              <div className="text-base font-extrabold font-mono-num text-emerald-600 dark:text-emerald-400">
                {signatures.length}
              </div>
              <div className="text-[11px] text-slate-500 dark:text-slate-400">التوقيعات</div>
            </div>
            <div>
              <div className="text-base font-extrabold font-mono-num text-amber-600 dark:text-amber-400">
                {formatBytes(totalStorageBytes)}
              </div>
              <div className="text-[11px] text-slate-500 dark:text-slate-400">المساحة</div>
            </div>
          </div>

          <div className="flex items-center justify-end">
            <PWAInstallButton />
          </div>
        </div>
      </BottomSheet>

      {/* Material 3 Snackbar */}
      <Snackbar message={snackbar} onDismiss={() => setSnackbar(null)} />
    </div>
  );
}
