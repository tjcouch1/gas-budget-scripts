import {
  getSplitGroupKey,
  type ImportedRowDto,
  type TransactionRowDto,
} from "@budget/shared";

/** Same date, and the same name before any " | " (a split adds an item note after it). */
const sameReceipt = (row: TransactionRowDto, ref: ImportedRowDto) =>
  row.date === ref.date &&
  getSplitGroupKey(row.name).trim() === getSplitGroupKey(ref.name).trim();

/** The only element matching `test`, or null when none or several do. */
function unique(
  rows: (TransactionRowDto | null)[],
  test: (row: TransactionRowDto) => boolean,
): TransactionRowDto | null {
  let found: TransactionRowDto | null = null;
  for (const row of rows) {
    if (!row || !test(row)) continue;
    if (found) return null;
    found = row;
  }
  return found;
}

/**
 * Finds a row a receipt import added in its sheet's current rows, although rows may have moved
 * (a split above it inserts rows) or the row itself was edited since:
 * 1. the row at the imported index, unchanged (same fingerprint);
 * 2. else the one row anywhere with that fingerprint;
 * 3. else the row at the imported index if it is still the same receipt (same date, and the same
 *    name before " | "): edited in place, e.g. categorized or split;
 * 4. else the one row anywhere that is the same receipt.
 * Null when the row is gone or several rows fit equally (never a guess).
 */
export function findImportedRow(
  ref: ImportedRowDto,
  rows: (TransactionRowDto | null)[],
): TransactionRowDto | null {
  const atIndex = rows[ref.rowIndex] ?? null;
  if (atIndex && atIndex.fingerprint === ref.fingerprint) return atIndex;
  const byFingerprint = unique(rows, (r) => r.fingerprint === ref.fingerprint);
  if (byFingerprint) return byFingerprint;
  // Several unchanged copies (duplicates) and none at the index: ambiguous
  if (rows.some((r) => r?.fingerprint === ref.fingerprint)) return null;
  if (atIndex && sameReceipt(atIndex, ref)) return atIndex;
  return unique(rows, (r) => sameReceipt(r, ref));
}
