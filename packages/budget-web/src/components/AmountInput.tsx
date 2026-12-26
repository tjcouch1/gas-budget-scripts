import { useEffect, useRef, useState, type InputHTMLAttributes } from "react";
import { useTouchDevice } from "../lib/touch.ts";
import { inputClass } from "./ui.tsx";

/** True when the text holds anything besides digits, one ".", and a leading "-". */
export function hasFormulaChars(value: string): boolean {
  return !/^-?\d*\.?\d*$/.test(value.trim());
}

/**
 * An amount field: the decimal keyboard by default (phones have no + * / there), with, on touch
 * devices only, a small button inside the right edge that switches this field to the full keyboard
 * while it is focused.
 * Content that already holds formula characters opens with the full keyboard and no button.
 */
export function AmountInput({
  wrapperClassName = "min-w-0 flex-1",
  className = "",
  value,
  onBlur,
  onFocus,
  ...props
}: Omit<InputHTMLAttributes<HTMLInputElement>, "inputMode" | "value"> & {
  value: string;
  wrapperClassName?: string;
}) {
  const ref = useRef<HTMLInputElement>(null);
  // While focused the mode is fixed (decided at focus or by the button); null = follow the content.
  const [locked, setLocked] = useState<"text" | "decimal" | null>(null);
  const switching = useRef<{ start: number; end: number } | null>(null);
  const textMode =
    (locked ?? (hasFormulaChars(value) ? "text" : "decimal")) === "text";
  const mode = textMode ? "text" : "decimal";
  const touch = useTouchDevice();
  const showButton = touch && mode === "decimal";

  // After the button switched modes, refocus (the keyboard re-opens in the new mode) at the old cursor.
  useEffect(() => {
    const sel = switching.current;
    if (!sel || locked !== "text") return;
    const timer = setTimeout(() => {
      const el = ref.current;
      if (el) {
        el.focus();
        el.setSelectionRange(sel.start, sel.end);
      }
      switching.current = null;
    }, 0);
    return () => clearTimeout(timer);
  }, [locked]);

  const useFullKeyboard = () => {
    const el = ref.current;
    if (!el) return;
    const len = el.value.length;
    switching.current = {
      start: el.selectionStart ?? len,
      end: el.selectionEnd ?? len,
    };
    setLocked("text");
    el.blur();
  };

  return (
    <div className={`relative ${wrapperClassName}`}>
      <input
        ref={ref}
        {...props}
        className={`${inputClass} ${className} ${showButton ? "pr-12" : ""}`}
        inputMode={mode}
        value={value}
        onFocus={(e) => {
          if (!switching.current)
            setLocked(hasFormulaChars(e.target.value) ? "text" : "decimal");
          onFocus?.(e);
        }}
        onBlur={(e) => {
          if (!switching.current) setLocked(null);
          onBlur?.(e);
        }}
      />
      {showButton && (
        <button
          type="button"
          aria-label="Use full keyboard"
          title="Use full keyboard"
          // Keep focus in the input while pressing
          onMouseDown={(e) => e.preventDefault()}
          onClick={useFullKeyboard}
          className="absolute right-1 top-1/2 flex size-9 -translate-y-1/2 items-center justify-center rounded-md text-xs font-semibold text-slate-600 hover:bg-slate-100 dark:text-slate-300 dark:hover:bg-slate-700"
        >
          ƒx
        </button>
      )}
    </div>
  );
}
