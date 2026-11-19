import { useEffect, type ReactNode } from 'react';
import { UI_TEXT } from '../config';

interface ConfirmDialogProps {
  open: boolean;
  title: string;
  message: string;
  confirmLabel: string;
  cancelLabel?: string;
  confirmTone?: 'primary' | 'danger';
  busy?: boolean;
  onConfirm: () => void;
  onCancel: () => void;
  children?: ReactNode;
}

export function ConfirmDialog({
  open,
  title,
  message,
  confirmLabel,
  cancelLabel = UI_TEXT.admin.cancelButton,
  confirmTone = 'primary',
  busy = false,
  onConfirm,
  onCancel,
  children,
}: ConfirmDialogProps) {
  useEffect(() => {
    if (!open) return;
    function onKeyDown(e: KeyboardEvent) {
      if (e.key === 'Escape' && !busy) {
        onCancel();
      }
    }
    document.addEventListener('keydown', onKeyDown);
    return () => document.removeEventListener('keydown', onKeyDown);
  }, [open, busy, onCancel]);

  if (!open) return null;

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-black/30 p-4"
      onClick={() => {
        if (!busy) onCancel();
      }}
      role="dialog"
      aria-modal="true"
      aria-labelledby="confirm-dialog-title"
    >
      <div
        className="glass-panel w-full max-w-lg p-6"
        onClick={(e) => e.stopPropagation()}
      >
        <h3
          id="confirm-dialog-title"
          className="text-[17px] font-semibold text-[#1d1d1f] tracking-[-0.01em]"
        >
          {title}
        </h3>
        <p className="mt-2 text-[14px] leading-relaxed text-[#525257]">{message}</p>

        {children && <div className="mt-4">{children}</div>}

        <div className="mt-6 flex items-center justify-end gap-3">
          <button
            type="button"
            disabled={busy}
            onClick={onCancel}
            className="glass-btn-secondary px-5 py-2.5 text-[13px] font-medium disabled:opacity-50 whitespace-nowrap shrink-0"
          >
            {cancelLabel}
          </button>
          <button
            type="button"
            disabled={busy}
            onClick={onConfirm}
            className={`${
              confirmTone === 'danger'
                ? 'rounded-full bg-[#ff3b30] hover:bg-[#e0352b] text-white shadow-[0_4px_12px_rgba(255,59,48,0.28)] transition-all'
                : 'glass-btn-primary'
            } px-5 py-2.5 text-[13px] font-medium disabled:opacity-50 whitespace-nowrap shrink-0`}
          >
            {confirmLabel}
          </button>
        </div>
      </div>
    </div>
  );
}
