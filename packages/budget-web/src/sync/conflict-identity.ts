import { getSplitGroupKey, type TransactionRowDto } from "@budget/shared";
import type { Conflict } from "./types.ts";

/**
 * Whether two names seem to be the same transaction like the sheet's split grouping
 * (`doTransactionRowInfosSeemEqual`): equal, the same text before "|", or the same first third.
 */
function namesSeemEqual(a: string, b: string): boolean {
  if (a === b) return true;
  if (!a || !b) return false;
  if (getSplitGroupKey(a) === getSplitGroupKey(b)) return true;
  const third = Math.floor(Math.min(a.length / 3, b.length / 3));
  return a.substring(0, third) === b.substring(0, third);
}

/**
 * True when the row now at the conflicting index looks like a different transaction than the one
 * the change was made on: another date, or a name that does not seem the same (see
 * `namesSeemEqual`; a rename that keeps the start, like "Shell" to "Shell Station", is the same
 * transaction). The server checks a change
 * against the row at its index, so when rows moved (e.g. a split above inserted rows, or rows were
 * deleted in the sheet) the "current" row of a conflict can be an unrelated row; "Overwrite with
 * Mine" would then write over it.
 */
export function isOtherTransaction(
  base: TransactionRowDto,
  current: TransactionRowDto | null,
): boolean {
  if (!current) return false;
  return current.date !== base.date || !namesSeemEqual(current.name, base.name);
}

/** The base row a single-row conflict compares with (a delete's row at the current index). */
function conflictBaseRow(conflict: Conflict): TransactionRowDto {
  const { mutation, current } = conflict;
  if (mutation.action === "deleteTransaction")
    return (
      mutation.payload.rows.find((r) => r.rowIndex === current?.rowIndex)
        ?.baseRow ?? mutation.baseRow
    );
  return mutation.baseRow;
}

/** True when "Overwrite with Mine" must not be offered for this (single-row) conflict. */
export function conflictTargetsOtherTransaction(conflict: Conflict): boolean {
  if (conflict.mutation.action === "updateSplitGroup") return false;
  return isOtherTransaction(conflictBaseRow(conflict), conflict.current);
}
