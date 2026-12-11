import { useEffect, useMemo, useState } from "react";
import type {
  EnvelopeRowDto,
  ImportedRowDto,
  TransactionRowDto,
} from "@budget/shared";
import { formatShortDate } from "../lib/format.ts";
import { findImportedRow } from "../lib/imported-rows.ts";
import {
  getRecentEnvelopes,
  recordRecentEnvelope,
  useInlineEnvelopeChips,
} from "../lib/preferences.ts";
import { orderEnvelopeOptions, type ViewRow } from "../lib/rows.ts";
import type { SyncEngine } from "../sync/engine.ts";
import { liveEnvelopes } from "../sync/envelopes.ts";
import { buildViewRows } from "../sync/optimistic.ts";
import type { EngineSnapshot, ImportNotice } from "../sync/types.ts";
import { RowButton, rowStatus } from "./ExpensesView.tsx";
import { TransactionSheet } from "./TransactionSheet.tsx";
import { Dialog } from "./ui.tsx";

/** What the dialog needs of one sheet: its pay-period state if cached, else its All-view tab. */
interface SheetSource {
  sheetName: string;
  taxMultiplier: number;
  transactions: (TransactionRowDto | null)[];
  envelopeOptions: string[] | null;
  paidWithOptions: string[] | null;
  /** Live balances; only a cached pay-period state has them. */
  envelopes: EnvelopeRowDto[] | null;
  /** The rows as shown (queued edits applied), keyed `<sheet>#row:<index>`. */
  viewRows: ViewRow[];
}

function sheetSource(
  snapshot: EngineSnapshot,
  sheetName: string,
): SheetSource | null {
  const state = snapshot.states[sheetName];
  const tab = snapshot.all?.sheets.find((s) => s.name === sheetName);
  const base = state
    ? {
        taxMultiplier: state.taxMultiplier,
        transactions: state.transactions,
        envelopeOptions: state.envelopeOptions,
        paidWithOptions: state.paidWithOptions,
        envelopes: liveEnvelopes(state, snapshot.queue),
      }
    : tab && snapshot.all
      ? {
          taxMultiplier: snapshot.all.taxMultiplier,
          transactions: tab.transactions,
          envelopeOptions: tab.envelopeOptions,
          paidWithOptions: tab.paidWithOptions,
          envelopes: null,
        }
      : null;
  if (!base) return null;
  return {
    sheetName,
    ...base,
    viewRows: buildViewRows(
      {
        sheetName,
        taxMultiplier: base.taxMultiplier,
        transactions: base.transactions,
      },
      snapshot.queue,
      true,
    ),
  };
}

type Entry =
  | { ref: ImportedRowDto; kind: "loading" | "unavailable" }
  | { ref: ImportedRowDto; kind: "row"; row: ViewRow; source: SheetSource };

/**
 * The rows the last receipt import added (opened from the import notice). Each row works like in
 * the transactions list: tap opens it for editing, the inline envelope controls categorize it,
 * and "Show in All" jumps to it on its pay period. Rows are found again by fingerprint (or date
 * and name) when other rows moved or the row was edited; one that cannot be found is shown as
 * unavailable.
 */
export function ImportedRowsDialog({
  engine,
  snapshot,
  notice,
  onClose,
  onShowInAll,
}: {
  engine: SyncEngine;
  snapshot: EngineSnapshot;
  notice: ImportNotice;
  onClose: () => void;
  /** Shows the row (its current index) in the All filter of its pay period. */
  onShowInAll: (sheetName: string, rowIndex: number) => void;
}) {
  const [inlineChips] = useInlineEnvelopeChips();
  const [open, setOpen] = useState<{ sheetName: string; key: string } | null>(
    null,
  );

  const sheetNames = useMemo(
    () => [...new Set(notice.rows.map((r) => r.sheetName))],
    [notice.rows],
  );
  const sources = useMemo(
    () =>
      new Map(sheetNames.map((name) => [name, sheetSource(snapshot, name)])),
    [sheetNames, snapshot],
  );

  // Sheets with no cached rows are loaded once (read only; the current pay period is unchanged)
  const missingKey = JSON.stringify(
    sheetNames.filter((name) => !sources.get(name)),
  );
  /** Sheets whose load finished (still missing afterwards: unavailable). */
  const [attempted, setAttempted] = useState<string[]>([]);
  useEffect(() => {
    const missing = JSON.parse(missingKey) as string[];
    if (missing.length === 0) return;
    let cancelled = false;
    void engine.loadAll(missing).finally(() => {
      if (!cancelled) setAttempted((done) => [...done, ...missing]);
    });
    return () => {
      cancelled = true;
    };
  }, [missingKey, engine]);

  const entries: Entry[] = notice.rows.map((ref) => {
    const source = sources.get(ref.sheetName);
    if (!source)
      return {
        ref,
        kind: attempted.includes(ref.sheetName) ? "unavailable" : "loading",
      };
    const server = findImportedRow(ref, source.transactions);
    const row =
      server &&
      source.viewRows.find(
        (r) =>
          !r.synthetic && r.key === `${ref.sheetName}#row:${server.rowIndex}`,
      );
    return row
      ? { ref, kind: "row", row, source }
      : { ref, kind: "unavailable" };
  });

  const serverRowOf = (source: SheetSource, row: ViewRow) =>
    source.transactions.find((t) => t?.rowIndex === row.rowIndex) ?? null;

  const openSource = open ? sources.get(open.sheetName) : null;
  const openRow =
    openSource?.viewRows.find((r) => r.key === open?.key && !r.synthetic) ??
    null;
  if (open && openSource && openRow) {
    const group =
      openRow.splitGroupId === null
        ? [openRow]
        : openSource.viewRows.filter(
            (r) => !r.synthetic && r.splitGroupId === openRow.splitGroupId,
          );
    const servers = (rows: ViewRow[]) => {
      const list = rows.map((r) => serverRowOf(openSource, r));
      return list.every((r) => r !== null) ? list : null;
    };
    const sheetName = openSource.sheetName;
    return (
      <TransactionSheet
        key={openRow.key}
        rows={group}
        focusRowIndex={openRow.rowIndex}
        taxMultiplier={openSource.taxMultiplier}
        envelopeOptions={
          openSource.envelopeOptions &&
          orderEnvelopeOptions(
            openSource.envelopeOptions,
            openSource.viewRows.filter((r) => !r.synthetic),
            getRecentEnvelopes(),
          )
        }
        envelopeLayoutOptions={openSource.envelopeOptions}
        envelopes={openSource.envelopes}
        paidWithOptions={openSource.paidWithOptions}
        onUpdate={(row, changes) => {
          const server = serverRowOf(openSource, row);
          if (server) engine.enqueueUpdate(sheetName, server, changes);
        }}
        onSplit={(row, splits, parent) => {
          const server = serverRowOf(openSource, row);
          if (server) engine.enqueueSplit(sheetName, server, splits, parent);
        }}
        onSaveGroup={(rows, edit) => {
          const list = servers(rows);
          if (list) engine.enqueueGroupUpdate(sheetName, list, edit);
        }}
        onDelete={(rows) => {
          const list = servers(rows);
          if (list) engine.enqueueDelete(sheetName, list);
        }}
        onClose={() => setOpen(null)}
      />
    );
  }

  return (
    <Dialog title="Imported receipts" onClose={onClose}>
      <p className="mb-3 text-sm text-slate-600 dark:text-slate-400">
        {notice.message}
      </p>
      <ul className="space-y-1">
        {entries.map((entry, i) => {
          const { ref } = entry;
          const showSheet = ref.sheetName !== entries[i - 1]?.ref.sheetName;
          return (
            <li key={`${ref.sheetName}#${ref.rowIndex}`}>
              {showSheet && (
                <h3 className="px-1 pb-1 pt-2 text-sm font-semibold text-slate-600 dark:text-slate-300">
                  {ref.sheetName}
                </h3>
              )}
              {entry.kind === "row" ? (
                <div className="overflow-hidden rounded-xl shadow-sm ring-1 ring-slate-200 dark:ring-slate-700">
                  <RowButton
                    row={entry.row}
                    dim={false}
                    status={rowStatus(entry.row, snapshot)}
                    highlighted={false}
                    envelopeChoices={entry.source.envelopeOptions}
                    envelopes={entry.source.envelopes}
                    useChips={inlineChips}
                    onCategorize={(row, envelope) => {
                      const server = serverRowOf(entry.source, row);
                      if (!server) return;
                      recordRecentEnvelope(envelope, row.name);
                      engine.enqueueUpdate(ref.sheetName, server, {
                        envelope,
                      });
                    }}
                    onOpen={(row) =>
                      setOpen({ sheetName: ref.sheetName, key: row.key })
                    }
                    onShowInAll={(row) =>
                      onShowInAll(ref.sheetName, row.rowIndex)
                    }
                  />
                </div>
              ) : (
                <div className="flex min-h-14 items-center gap-3 rounded-xl px-3 py-2 text-sm text-slate-500 ring-1 ring-dashed ring-slate-300 dark:ring-slate-600">
                  <span className="flex min-w-0 flex-1 flex-col">
                    <span className="truncate font-medium">
                      {ref.name || "(no name)"}
                    </span>
                    <span className="text-xs">{formatShortDate(ref.date)}</span>
                  </span>
                  <span className="shrink-0 text-xs">
                    {entry.kind === "loading"
                      ? "Loading…"
                      : "Unavailable: no longer on the sheet"}
                  </span>
                </div>
              )}
            </li>
          );
        })}
      </ul>
    </Dialog>
  );
}
