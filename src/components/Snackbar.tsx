import React from 'react';
import { AnimatePresence, motion } from 'motion/react';
import { CheckCircle2, AlertCircle, Info, X } from 'lucide-react';

export interface SnackbarMessage {
  id: number;
  text: string;
  tone?: 'success' | 'error' | 'info';
  actionLabel?: string;
  onAction?: () => void;
}

interface SnackbarProps {
  message: SnackbarMessage | null;
  onDismiss: () => void;
}

export const Snackbar: React.FC<SnackbarProps> = ({ message, onDismiss }) => {
  return (
    <div className="fixed bottom-24 md:bottom-6 inset-x-4 md:inset-x-auto md:left-6 z-50 flex justify-center md:justify-start pointer-events-none">
      <AnimatePresence>
        {message && (
          <motion.div
            key={message.id}
            initial={{ opacity: 0, y: 20, scale: 0.96 }}
            animate={{ opacity: 1, y: 0, scale: 1 }}
            exit={{ opacity: 0, y: 12, scale: 0.96 }}
            transition={{ duration: 0.18, ease: [0.16, 1, 0.3, 1] }}
            className="pointer-events-auto flex items-center gap-3 w-full max-w-md rounded-2xl bg-[#0f1d2b] dark:bg-slate-100 text-white dark:text-slate-900 border border-slate-700/60 dark:border-transparent px-4 py-3 shadow-xl"
          >
            {message.tone === 'error' ? (
              <AlertCircle className="w-5 h-5 text-rose-400 dark:text-rose-600 shrink-0" />
            ) : message.tone === 'info' ? (
              <Info className="w-5 h-5 text-cyan-400 dark:text-cyan-600 shrink-0" />
            ) : (
              <CheckCircle2 className="w-5 h-5 text-emerald-400 dark:text-emerald-600 shrink-0" />
            )}
            <span className="text-sm font-medium flex-1 leading-snug">{message.text}</span>
            {message.actionLabel && message.onAction && (
              <button
                type="button"
                onClick={() => {
                  message.onAction?.();
                  onDismiss();
                }}
                className="text-xs font-bold text-cyan-300 dark:text-cyan-700 px-2 py-1 rounded-lg hover:bg-white/10 dark:hover:bg-slate-900/10 shrink-0 whitespace-nowrap"
              >
                {message.actionLabel}
              </button>
            )}
            <button
              type="button"
              onClick={onDismiss}
              aria-label="إغلاق التنبيه"
              className="p-1.5 rounded-full hover:bg-white/10 dark:hover:bg-slate-900/10 shrink-0"
            >
              <X className="w-4 h-4" />
            </button>
          </motion.div>
        )}
      </AnimatePresence>
    </div>
  );
};
