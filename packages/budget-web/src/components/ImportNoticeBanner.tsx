import { useState } from "react";
import type { SyncEngine } from "../sync/engine.ts";
import type { EngineSnapshot } from "../sync/types.ts";
import { ImportedRowsDialog } from "./ImportedRowsDialog.tsx";

/**
 * The last receipt import's notice ("Imported N receipts."). Its message opens the imported rows;
 * it stays (across reloads too) until the user dismisses it with ×.
 */
export function ImportNoticeBanner({
  engine,
  snapshot,
  onShowInAll,
}: {
  engine: SyncEngine;
  snapshot: EngineSnapshot;
  /** Shows a row (its current index) in the All filter of its pay period. */
  onShowInAll: (sheetName: string, rowIndex: number) => void;
}) {
  const [open, setOpen] = useState(false);
  const notice = snapshot.importNotice;
  if (!notice) return null;
  return (
    <>
      <div
        role={notice.kind === "error" ? "alert" : "status"}
        className={`mb-3 flex items-start justify-between gap-2 rounded-xl p-3 text-sm ${
          notice.kind === "error"
            ? "bg-red-100 text-red-900"
            : "bg-emerald-100 text-emerald-900"
        }`}
      >
        <button
          type="button"
          className="text-left underline decoration-dotted underline-offset-2"
          title="Show the imported rows"
          onClick={() => setOpen(true)}
        >
          {notice.message}
        </button>
        <button
          type="button"
          aria-label="Dismiss import notice"
          onClick={() => {
            setOpen(false);
            engine.dismissImportNotice();
          }}
        >
          ×
        </button>
      </div>
      {open && (
        <ImportedRowsDialog
          engine={engine}
          snapshot={snapshot}
          notice={notice}
          onClose={() => setOpen(false)}
          onShowInAll={(sheetName, rowIndex) => {
            setOpen(false);
            onShowInAll(sheetName, rowIndex);
          }}
        />
      )}
    </>
  );
}
