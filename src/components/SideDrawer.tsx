import React, { useEffect, useRef, useState } from 'react';
import {
  ArrowLeft,
  ArrowLeftRight,
  FileImage,
  FileText,
  FileType2,
  FolderOpen,
  Home,
  Images,
  Moon,
  PenTool,
  RefreshCw,
  ScanLine,
  Settings,
  Sun,
  X,
} from 'lucide-react';
import {
  AppTab,
  ConverterShortcutPreset,
  DocumentFilter,
} from '../types/document';
import { PWAInstallButton } from './PWAInstallButton';

interface SideDrawerProps {
  open: boolean;
  onOpen: () => void;
  onClose: () => void;
  activeTab: AppTab;
  activeFilter: DocumentFilter;
  docCounts: {
    all: number;
    pdf: number;
    word: number;
    scanned: number;
  };
  theme: 'light' | 'dark';
  onToggleTheme: () => void;
  onNavigateTab: (tab: AppTab) => void;
  onSelectFilter: (filter: DocumentFilter) => void;
  onSelectConverterPreset: (preset: Omit<ConverterShortcutPreset, 'id'>) => void;
  onOpenSettings: () => void;
}

const DRAWER_WIDTH = 312;

export const SideDrawer: React.FC<SideDrawerProps> = ({
  open,
  onOpen,
  onClose,
  activeTab,
  activeFilter,
  docCounts,
  theme,
  onToggleTheme,
  onNavigateTab,
  onSelectFilter,
  onSelectConverterPreset,
  onOpenSettings,
}) => {
  const [dragOffsetPx, setDragOffsetPx] = useState<number | null>(null);

  const edgeDragRef = useRef<{
    startX: number;
    startY: number;
    startTime: number;
    active: boolean;
  } | null>(null);

  const panelDragRef = useRef<{
    startX: number;
    startY: number;
    startTime: number;
    dragging: boolean;
  } | null>(null);

  useEffect(() => {
    if (!open) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [open, onClose]);

  // Right-edge swipe-to-open (supports both touch & mouse drag on RTL start edge)
  const handleEdgePointerDown = (e: React.PointerEvent<HTMLDivElement>) => {
    if (open) return;
    e.currentTarget.setPointerCapture(e.pointerId);
    edgeDragRef.current = {
      startX: e.clientX,
      startY: e.clientY,
      startTime: Date.now(),
      active: false,
    };
  };

  const handleEdgePointerMove = (e: React.PointerEvent<HTMLDivElement>) => {
    const st = edgeDragRef.current;
    if (!st) return;
    const dxLeft = st.startX - e.clientX;
    const dy = Math.abs(e.clientY - st.startY);

    if (!st.active) {
      if (dxLeft > 8 && dxLeft > dy) {
        st.active = true;
      } else {
        return;
      }
    }

    const offset = Math.max(0, Math.min(DRAWER_WIDTH, DRAWER_WIDTH - dxLeft));
    setDragOffsetPx(offset);
  };

  const handleEdgePointerUp = (e: React.PointerEvent<HTMLDivElement>) => {
    const st = edgeDragRef.current;
    edgeDragRef.current = null;
    if (!st || !st.active) {
      setDragOffsetPx(null);
      return;
    }

    const dxLeft = st.startX - e.clientX;
    const elapsed = Math.max(1, Date.now() - st.startTime);
    const velocity = dxLeft / elapsed;
    setDragOffsetPx(null);

    if (dxLeft > DRAWER_WIDTH * 0.3 || velocity > 0.35) {
      onOpen();
    }
  };

  // Drawer panel swipe-right-to-close
  const handlePanelPointerDown = (e: React.PointerEvent<HTMLElement>) => {
    if (!open) return;
    panelDragRef.current = {
      startX: e.clientX,
      startY: e.clientY,
      startTime: Date.now(),
      dragging: false,
    };
  };

  const handlePanelPointerMove = (e: React.PointerEvent<HTMLElement>) => {
    const st = panelDragRef.current;
    if (!st) return;
    const dxRight = e.clientX - st.startX;
    const dy = Math.abs(e.clientY - st.startY);

    if (!st.dragging) {
      if (dxRight > 14 && dxRight > dy * 1.25) {
        st.dragging = true;
        try {
          e.currentTarget.setPointerCapture(e.pointerId);
        } catch {
          // Ignore if pointer capture is unavailable
        }
      } else {
        return;
      }
    }

    setDragOffsetPx(Math.max(0, Math.min(DRAWER_WIDTH, dxRight)));
  };

  const handlePanelPointerUp = (e: React.PointerEvent<HTMLElement>) => {
    const st = panelDragRef.current;
    panelDragRef.current = null;
    if (!st || !st.dragging) {
      setDragOffsetPx(null);
      return;
    }

    const dxRight = e.clientX - st.startX;
    const elapsed = Math.max(1, Date.now() - st.startTime);
    const velocity = dxRight / elapsed;
    setDragOffsetPx(null);

    if (dxRight > DRAWER_WIDTH * 0.3 || velocity > 0.35) {
      onClose();
    }
  };

  const isDragging = dragOffsetPx !== null;
  const visible = open || isDragging;
  const translateX = isDragging ? dragOffsetPx : open ? 0 : DRAWER_WIDTH;
  const backdropOpacity = isDragging
    ? Math.max(0, Math.min(1, 1 - dragOffsetPx / DRAWER_WIDTH))
    : open
    ? 1
    : 0;

  const conversionShortcuts: Array<{
    id: string;
    label: string;
    preset: Omit<ConverterShortcutPreset, 'id'>;
    icon: React.ComponentType<{ className?: string }>;
  }> = [
    {
      id: 'pdf-to-word',
      label: 'PDF ← Word (DOCX)',
      preset: { mode: 'docs', preferredSourceFormat: 'pdf', targetFormat: 'docx' },
      icon: ArrowLeftRight,
    },
    {
      id: 'word-to-pdf',
      label: 'Word ← PDF',
      preset: { mode: 'docs', preferredSourceFormat: 'word', targetFormat: 'pdf' },
      icon: ArrowLeftRight,
    },
    {
      id: 'pdf-to-img',
      label: 'PDF ← صور (PNG / JPG)',
      preset: { mode: 'pdf2img', preferredSourceFormat: 'pdf' },
      icon: FileImage,
    },
    {
      id: 'img-to-pdf',
      label: 'صور ← PDF',
      preset: { mode: 'img2pdf' },
      icon: Images,
    },
    {
      id: 'to-doc',
      label: 'تحويل إلى Word كلاسيكي (DOC)',
      preset: { mode: 'docs', targetFormat: 'doc' },
      icon: FileType2,
    },
    {
      id: 'to-rtf',
      label: 'تحويل إلى نص منسق (RTF)',
      preset: { mode: 'docs', targetFormat: 'rtf' },
      icon: FileText,
    },
    {
      id: 'to-html',
      label: 'تحويل إلى صفحة ويب (HTML)',
      preset: { mode: 'docs', targetFormat: 'html' },
      icon: FileText,
    },
    {
      id: 'to-txt',
      label: 'استخراج نص خام (TXT)',
      preset: { mode: 'docs', targetFormat: 'txt' },
      icon: FileText,
    },
  ];

  return (
    <>
      {/* Invisible right-edge swipe handle when drawer is closed */}
      {!open && (
        <div
          aria-hidden="true"
          onPointerDown={handleEdgePointerDown}
          onPointerMove={handleEdgePointerMove}
          onPointerUp={handleEdgePointerUp}
          onPointerCancel={handleEdgePointerUp}
          style={{ touchAction: 'pan-y' }}
          className="fixed top-14 bottom-0 right-0 w-6 z-30 cursor-grab active:cursor-grabbing"
        />
      )}

      {/* Backdrop Overlay */}
      <div
        onClick={onClose}
        aria-hidden={!visible}
        style={{
          opacity: backdropOpacity,
          transition: isDragging ? 'none' : 'opacity 200ms cubic-bezier(0.16, 1, 0.3, 1)',
        }}
        className={`fixed inset-0 z-40 bg-slate-950/60 backdrop-blur-[2px] ${
          visible ? 'pointer-events-auto' : 'pointer-events-none'
        }`}
      />

      {/* Right-Edge Slide-Out Navigation Drawer */}
      <aside
        role="dialog"
        aria-modal={open}
        aria-label="القائمة الجانبية للتنقل"
        onPointerDown={handlePanelPointerDown}
        onPointerMove={handlePanelPointerMove}
        onPointerUp={handlePanelPointerUp}
        onPointerCancel={handlePanelPointerUp}
        style={{
          width: `${DRAWER_WIDTH}px`,
          transform: `translateX(${translateX}px)`,
          transition: isDragging ? 'none' : 'transform 220ms cubic-bezier(0.16, 1, 0.3, 1)',
          touchAction: 'pan-y',
        }}
        className={`fixed top-0 right-0 bottom-0 z-50 max-w-[85vw] bg-white dark:bg-[#0f1d2b] border-l border-slate-200/80 dark:border-slate-800/70 rounded-l-3xl shadow-2xl flex flex-col pt-safe pb-safe ${
          visible ? 'pointer-events-auto' : 'pointer-events-none'
        }`}
      >
        {/* Drawer Header */}
        <div className="h-14 px-5 flex items-center justify-between border-b border-slate-100 dark:border-slate-800/60 shrink-0">
          <div className="flex items-center gap-2.5">
            <span className="text-base font-bold text-slate-900 dark:text-slate-100 whitespace-nowrap">
              الرئيسية
            </span>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="إغلاق القائمة الجانبية"
            className="min-h-[44px] min-w-[44px] flex items-center justify-center rounded-full text-slate-500 dark:text-slate-400 hover:bg-slate-100 dark:hover:bg-slate-800"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        {/* Scrollable Drawer Body */}
        <div className="flex-1 overflow-y-auto py-3 space-y-5">
          {/* Primary Sections: الرئيسية، التوقيع، التحويل، الإعدادات */}
          <nav aria-label="الأقسام الرئيسية" className="space-y-1">
            <button
              type="button"
              onClick={() => {
                onSelectFilter('all');
                onNavigateTab('files');
                onClose();
              }}
              className={`w-full min-h-[48px] px-5 flex items-center gap-3 text-sm transition-colors ${
                activeTab === 'files' && activeFilter === 'all'
                  ? 'bg-cyan-500/10 dark:bg-[#1a2938] text-cyan-700 dark:text-white font-bold border-r-2 border-cyan-400'
                  : 'text-slate-700 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-[#162433] font-semibold'
              }`}
            >
              <Home className="w-4 h-4 shrink-0" />
              <span className="whitespace-nowrap">الرئيسية</span>
            </button>

            <button
              type="button"
              onClick={() => {
                onNavigateTab('editor');
                onClose();
              }}
              className={`w-full min-h-[48px] px-5 flex items-center gap-3 text-sm transition-colors ${
                activeTab === 'editor'
                  ? 'bg-cyan-500/10 dark:bg-[#1a2938] text-cyan-700 dark:text-white font-bold border-r-2 border-cyan-400'
                  : 'text-slate-700 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-[#162433] font-semibold'
              }`}
            >
              <PenTool className="w-4 h-4 shrink-0" />
              <span className="whitespace-nowrap">التوقيع</span>
            </button>

            <button
              type="button"
              onClick={() => {
                onNavigateTab('converter');
                onClose();
              }}
              className={`w-full min-h-[48px] px-5 flex items-center gap-3 text-sm transition-colors ${
                activeTab === 'converter'
                  ? 'bg-cyan-500/10 dark:bg-[#1a2938] text-cyan-700 dark:text-white font-bold border-r-2 border-cyan-400'
                  : 'text-slate-700 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-[#162433] font-semibold'
              }`}
            >
              <RefreshCw className="w-4 h-4 shrink-0" />
              <span className="whitespace-nowrap">التحويل</span>
            </button>

            <button
              type="button"
              onClick={() => {
                onClose();
                onOpenSettings();
              }}
              className="w-full min-h-[48px] px-5 flex items-center gap-3 text-sm text-slate-700 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-[#162433] font-semibold transition-colors"
            >
              <Settings className="w-4 h-4 shrink-0" />
              <span className="whitespace-nowrap">الإعدادات</span>
            </button>
          </nav>

          {/* Document Filters */}
          <div className="pt-3 px-3 border-t border-slate-100 dark:border-slate-800/70 space-y-1">
            <div className="px-3.5 pb-1 text-xs font-bold text-slate-500 dark:text-slate-400">
              تصفية المستندات
            </div>
            {(
              [
                { id: 'all', label: 'كل المستندات', count: docCounts.all, icon: FolderOpen },
                { id: 'pdf', label: 'ملفات PDF', count: docCounts.pdf, icon: FileText },
                { id: 'word', label: 'مستندات Word', count: docCounts.word, icon: FileType2 },
                { id: 'scanned', label: 'ممسوحة ضوئياً', count: docCounts.scanned, icon: ScanLine },
              ] as const
            ).map((item) => {
              const Icon = item.icon;
              const isSelected = activeTab === 'files' && activeFilter === item.id;
              return (
                <button
                  key={item.id}
                  type="button"
                  onClick={() => {
                    onSelectFilter(item.id);
                    onNavigateTab('files');
                    onClose();
                  }}
                  className={`w-full min-h-[44px] px-3.5 rounded-xl flex items-center justify-between text-sm transition-colors ${
                    isSelected
                      ? 'bg-cyan-500/15 text-cyan-700 dark:text-cyan-300 font-bold'
                      : 'text-slate-700 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800/50 font-medium'
                  }`}
                >
                  <span className="flex items-center gap-3 min-w-0">
                    <Icon className="w-4 h-4 shrink-0 text-slate-500 dark:text-slate-400" />
                    <span className="truncate">{item.label}</span>
                  </span>
                  <span className="text-xs font-mono-num text-slate-500 dark:text-slate-400 shrink-0">
                    {item.count}
                  </span>
                </button>
              );
            })}
          </div>

          {/* Direct Format Conversion Shortcuts (From -> To) */}
          <div className="pt-3 px-3 border-t border-slate-100 dark:border-slate-800/80 space-y-1">
            <div className="px-3.5 pb-1 text-xs font-bold text-slate-500 dark:text-slate-400">
              التحويل السريع (من ← إلى)
            </div>
            {conversionShortcuts.map((shortcut) => {
              const Icon = shortcut.icon;
              return (
                <button
                  key={shortcut.id}
                  type="button"
                  onClick={() => {
                    onSelectConverterPreset(shortcut.preset);
                    onClose();
                  }}
                  className="w-full min-h-[44px] px-3.5 rounded-xl flex items-center justify-between gap-2 text-xs font-semibold text-slate-700 dark:text-slate-200 hover:bg-cyan-500/10 hover:text-cyan-700 dark:hover:text-cyan-300 transition-colors text-right"
                >
                  <span className="flex items-center gap-2.5 min-w-0">
                    <Icon className="w-4 h-4 shrink-0 text-cyan-600 dark:text-cyan-400" />
                    <span className="truncate">{shortcut.label}</span>
                  </span>
                  <ArrowLeft className="w-3.5 h-3.5 shrink-0 text-slate-400" />
                </button>
              );
            })}
          </div>
        </div>

        {/* Drawer Footer: Theme Toggle & PWA Install */}
        <div className="p-3 border-t border-slate-100 dark:border-slate-800/80 flex items-center gap-2 shrink-0">
          <button
            type="button"
            onClick={onToggleTheme}
            className="flex-1 min-h-[44px] px-3.5 rounded-xl bg-slate-100 dark:bg-[#0b1520] text-slate-800 dark:text-slate-100 text-xs font-bold flex items-center justify-center gap-2 hover:bg-slate-200 dark:hover:bg-slate-800 transition-colors whitespace-nowrap"
          >
            {theme === 'light' ? (
              <>
                <Moon className="w-4 h-4 shrink-0 text-cyan-500" />
                <span>الوضع الداكن</span>
              </>
            ) : (
              <>
                <Sun className="w-4 h-4 shrink-0 text-amber-400" />
                <span>الوضع الفاتح</span>
              </>
            )}
          </button>
          <PWAInstallButton />
        </div>
      </aside>
    </>
  );
};
