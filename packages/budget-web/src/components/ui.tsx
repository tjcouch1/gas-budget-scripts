import {
  useEffect,
  useLayoutEffect,
  useRef,
  useState,
  type ComponentProps,
  type CSSProperties,
  type ReactNode,
  type RefObject,
} from "react";
import { createPortal } from "react-dom";

export function Button({
  variant = "secondary",
  size = "md",
  className = "",
  ...props
}: ComponentProps<"button"> & {
  variant?: "primary" | "secondary" | "danger" | "ghost";
  size?: "md" | "sm";
}) {
  const sizing = size === "sm" ? "min-h-9 px-3 py-1" : "min-h-11 px-4 py-2";
  const styles = {
    primary: "bg-teal-700 text-white hover:bg-teal-800 disabled:bg-teal-700/40",
    secondary:
      "bg-white text-slate-800 ring-1 ring-slate-300 hover:bg-slate-50 disabled:opacity-50 dark:bg-slate-800 dark:text-slate-100 dark:ring-slate-600 dark:hover:bg-slate-700",
    danger: "bg-red-600 text-white hover:bg-red-700 disabled:opacity-50",
    ghost:
      "text-slate-700 hover:bg-slate-200/60 dark:text-slate-200 dark:hover:bg-slate-700/60",
  }[variant];
  return (
    <button
      type="button"
      className={`${sizing} rounded-lg text-sm font-medium transition-colors disabled:cursor-not-allowed ${styles} ${className}`}
      {...props}
    />
  );
}

export const inputClass =
  "min-h-11 w-full rounded-lg border border-slate-300 bg-white px-3 py-2 text-base text-slate-900 outline-none focus:border-teal-600 focus:ring-2 focus:ring-teal-600/30 dark:border-slate-600 dark:bg-slate-900 dark:text-slate-100";

/** Modal dialog; on small screens it is a bottom sheet that can be dragged down to dismiss. */
export function Dialog({
  title,
  heading,
  onClose,
  children,
  wide = false,
  role = "dialog",
  id,
  anchorRef,
  footer,
}: {
  /** Accessible name of the dialog; also the visible heading unless `heading` is given. */
  title: string;
  /** Replaces the visible heading (e.g. an editable title). */
  heading?: ReactNode;
  onClose?: () => void;
  children: ReactNode;
  /** true: sm:max-w-3xl; "xl": also lg:max-w-6xl (two-column editors). */
  wide?: boolean | "xl";
  /** "alertdialog" for a warning that needs a decision */
  role?: "dialog" | "alertdialog";
  id?: string;
  /**
   * The button that opened it: on wide screens it is a popover under that button (right edges
   * aligned) instead of a centered modal. Focus moves in, and back to the button on close.
   */
  anchorRef?: RefObject<HTMLElement | null>;
  /** Actions that stay visible while the content above them scrolls. */
  footer?: ReactNode;
}) {
  const panelRef = useRef<HTMLDivElement>(null);
  const [anchor, setAnchor] = useState({ top: 0, right: 0 });
  useLayoutEffect(() => {
    const button = anchorRef?.current;
    if (!button) return;
    const place = () => {
      const rect = button.getBoundingClientRect();
      setAnchor({
        top: rect.bottom + 8,
        right: document.documentElement.clientWidth - rect.right,
      });
    };
    place();
    panelRef.current?.focus();
    window.addEventListener("resize", place);
    window.addEventListener("scroll", place, true);
    return () => {
      window.removeEventListener("resize", place);
      window.removeEventListener("scroll", place, true);
      button.focus();
    };
  }, [anchorRef]);
  const [dragY, setDragY] = useState(0);
  const dragStart = useRef<number | null>(null);
  useEffect(() => {
    if (!onClose) return;
    const onKey = (e: KeyboardEvent) => {
      if (e.key === "Escape") onClose();
    };
    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
  }, [onClose]);
  const dismissable = onClose !== undefined;
  const width =
    wide === "xl"
      ? "sm:max-w-3xl lg:flex lg:h-[92vh] lg:max-w-6xl lg:flex-col lg:overflow-hidden"
      : wide
        ? "sm:max-w-3xl"
        : "sm:max-w-lg";
  const layout = anchorRef
    ? "flex max-h-[85dvh] flex-col outline-none sm:absolute sm:top-(--anchor-top) sm:right-(--anchor-right) sm:max-h-[min(44rem,calc(100dvh-var(--anchor-top)-1rem))] sm:w-96 sm:ring-1 sm:ring-slate-200 sm:dark:ring-slate-700"
    : `max-h-[92vh] overflow-y-auto ${width}`;
  return (
    <div
      className={`fixed inset-0 z-40 flex items-end justify-center bg-slate-900/50 sm:items-center ${anchorRef ? "sm:bg-transparent" : ""}`}
      onClick={(e) => {
        if (e.target === e.currentTarget) onClose?.();
      }}
    >
      <div
        ref={panelRef}
        id={id}
        tabIndex={anchorRef ? -1 : undefined}
        role={role}
        aria-modal="true"
        aria-label={title}
        style={
          {
            ...(dragY > 0 ? { transform: `translateY(${dragY}px)` } : {}),
            ...(anchorRef
              ? {
                  "--anchor-top": `${anchor.top}px`,
                  "--anchor-right": `${anchor.right}px`,
                }
              : {}),
          } as CSSProperties
        }
        className={`pb-safe w-full rounded-t-2xl bg-white p-4 pt-2 shadow-xl sm:rounded-2xl sm:pt-4 dark:bg-slate-900 ${layout}`}
      >
        {dismissable && (
          <div
            data-testid="drag-handle"
            aria-hidden="true"
            className="mx-auto mb-2 flex h-6 w-full cursor-grab touch-none items-center justify-center sm:hidden"
            onPointerDown={(e) => {
              dragStart.current = e.clientY;
              e.currentTarget.setPointerCapture?.(e.pointerId);
            }}
            onPointerMove={(e) => {
              if (dragStart.current !== null)
                setDragY(Math.max(0, e.clientY - dragStart.current));
            }}
            onPointerUp={(e) => {
              const dy =
                dragStart.current === null ? 0 : e.clientY - dragStart.current;
              dragStart.current = null;
              setDragY(0);
              if (dy > DRAG_DISMISS_PX) onClose?.();
            }}
            onPointerCancel={() => {
              dragStart.current = null;
              setDragY(0);
            }}
          >
            <span className="h-1.5 w-10 rounded-full bg-slate-300 dark:bg-slate-600" />
          </div>
        )}
        <div className="mb-3 flex items-start justify-between gap-3">
          {heading ?? <h2 className="text-lg font-semibold">{title}</h2>}
          {onClose && (
            <button
              type="button"
              aria-label="Close"
              onClick={onClose}
              className="min-h-11 min-w-11 shrink-0 rounded-lg text-xl text-slate-500 hover:bg-slate-100 dark:hover:bg-slate-800"
            >
              ×
            </button>
          )}
        </div>
        {/* "xl" fills the dialog height on wide screens so its columns can scroll on their own */}
        {wide === "xl" ? (
          <div className="lg:flex lg:min-h-0 lg:flex-1 lg:flex-col">
            {children}
          </div>
        ) : footer ? (
          <>
            <div className="min-h-0 flex-1 overflow-y-auto overscroll-contain">
              {children}
            </div>
            <div className="shrink-0 border-t border-slate-200 pt-3 dark:border-slate-700">
              {footer}
            </div>
          </>
        ) : (
          children
        )}
      </div>
    </div>
  );
}

/** Dragging the sheet down further than this dismisses it. */
const DRAG_DISMISS_PX = 90;

/**
 * Save / Discard / Go back guard for closing a dialog that has unsaved changes.
 * `requestClose` closes at once when nothing changed, otherwise opens the prompt
 * (and toggles it off again, so Escape while it is open means "Go back").
 */
export function useUnsavedGuard({
  dirty,
  onDiscard,
}: {
  dirty: boolean;
  onDiscard: () => void;
}) {
  const [prompting, setPrompting] = useState(false);
  const requestClose = () => {
    if (!dirty) onDiscard();
    else setPrompting((p) => !p);
  };
  return { prompting, setPrompting, requestClose };
}

export function UnsavedPrompt({
  canSave,
  onSave,
  onDiscard,
  onBack,
}: {
  canSave: boolean;
  onSave: () => void;
  onDiscard: () => void;
  onBack: () => void;
}) {
  return createPortal(
    <div className="fixed inset-0 z-50 flex items-end justify-center bg-slate-900/60 p-4 sm:items-center">
      <div
        role="alertdialog"
        aria-modal="true"
        aria-label="Unsaved changes"
        className="w-full max-w-sm space-y-3 rounded-2xl bg-white p-4 shadow-xl dark:bg-slate-900"
      >
        <h2 className="text-lg font-semibold">Unsaved changes</h2>
        <p className="text-sm text-slate-600 dark:text-slate-400">
          Save your changes before closing, or discard them?
        </p>
        <div className="flex flex-col gap-2">
          <Button variant="primary" onClick={onSave} disabled={!canSave}>
            Save
          </Button>
          <Button variant="danger" onClick={onDiscard}>
            Discard
          </Button>
          <Button autoFocus onClick={onBack}>
            Go back
          </Button>
        </div>
      </div>
    </div>,
    document.body,
  );
}

/**
 * Modal confirmation for a destructive action. Nothing happens until the red confirm button is
 * pressed; Cancel has focus, and Escape cancels (without closing the dialog underneath).
 */
export function ConfirmDialog({
  title,
  children,
  confirmLabel,
  onConfirm,
  onCancel,
}: {
  title: string;
  children: ReactNode;
  confirmLabel: string;
  onConfirm: () => void;
  onCancel: () => void;
}) {
  useEffect(() => {
    // Capture phase on window runs before the drawer's Escape handler, which must not run.
    const onKey = (e: KeyboardEvent) => {
      if (e.key !== "Escape") return;
      e.stopPropagation();
      onCancel();
    };
    window.addEventListener("keydown", onKey, true);
    return () => window.removeEventListener("keydown", onKey, true);
  }, [onCancel]);
  return createPortal(
    <div className="fixed inset-0 z-50 flex items-end justify-center bg-slate-900/60 p-4 sm:items-center">
      <div
        role="alertdialog"
        aria-modal="true"
        aria-label={title}
        className="w-full max-w-sm space-y-3 rounded-2xl bg-white p-4 shadow-xl dark:bg-slate-900"
      >
        <h2 className="text-lg font-semibold">{title}</h2>
        <div className="text-sm text-slate-600 dark:text-slate-400">
          {children}
        </div>
        <div className="flex flex-col gap-2">
          <Button variant="danger" onClick={onConfirm}>
            {confirmLabel}
          </Button>
          <Button autoFocus onClick={onCancel}>
            Cancel
          </Button>
        </div>
      </div>
    </div>,
    document.body,
  );
}
