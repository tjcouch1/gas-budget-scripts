import { useMemo } from "react";
import type {
  EnvelopeRowDto,
  PayPeriodStateDto,
  TransactionRowDto,
} from "@budget/shared";
import { formatMoney } from "../lib/format.ts";
import { buildViewRows } from "./optimistic.ts";
import type { QueuedMutation } from "./types.ts";

/**
 * Envelope table columns (indexes of `EnvelopeRowDto.display`/`values`) that follow the
 * transactions' spending, with the sign of the change: Spent and Spent YTD go up with spending,
 * Remain and Remain Cumul go down. The other columns (sizes, averages, projections) are left as
 * the sheet last sent them.
 */
const SPENDING_COLUMNS: { index: number; sign: 1 | -1 }[] = [
  { index: 2, sign: 1 }, // Spent
  { index: 3, sign: -1 }, // Remain
  { index: 4, sign: -1 }, // Remain Cumul
  { index: 6, sign: 1 }, // Spent YTD
];

/** Smallest change (in dollars) that is shown. */
const EPSILON = 0.000001;
const roundCents = (n: number) => Math.round(n * 100) / 100;

/**
 * The sum of the costs in each envelope. A cost is the evaluated number (formulas included);
 * income is a negative cost, so it lowers the envelope's spending, like the sheet's Spent column.
 */
function spendingByEnvelope(
  rows: Iterable<Pick<TransactionRowDto, "cost" | "envelope"> | null>,
): Map<string, number> {
  const sums = new Map<string, number>();
  for (const row of rows) {
    if (!row || row.cost === null || !Number.isFinite(row.cost)) continue;
    const name = row.envelope.trim();
    if (!name) continue;
    sums.set(name, (sums.get(name) ?? 0) + row.cost);
  }
  return sums;
}

/** `after - before` per envelope, without the envelopes that did not change. */
function spendingDeltas(
  before: Map<string, number>,
  after: Map<string, number>,
): Map<string, number> {
  const deltas = new Map<string, number>();
  for (const name of new Set([...before.keys(), ...after.keys()])) {
    const delta = (after.get(name) ?? 0) - (before.get(name) ?? 0);
    if (Math.abs(delta) > EPSILON) deltas.set(name, delta);
  }
  return deltas;
}

/**
 * The envelope table with each envelope's spending changed by `deltas` (dollars of spending per
 * envelope name). Changed cells get the number formatted as currency; the same array comes back
 * when nothing changes.
 */
export function applySpendingDeltas(
  envelopes: EnvelopeRowDto[],
  deltas: Map<string, number>,
): EnvelopeRowDto[] {
  if (deltas.size === 0) return envelopes;
  let changed = false;
  const next = envelopes.map((envelope) => {
    const delta = deltas.get(envelope.name);
    if (delta === undefined) return envelope;
    const values = [...envelope.values];
    const display = [...envelope.display];
    for (const { index, sign } of SPENDING_COLUMNS) {
      const value = values[index];
      if (value === null || value === undefined) continue;
      values[index] = roundCents(value + sign * delta);
      display[index] = formatMoney(values[index]);
      changed = true;
    }
    return { ...envelope, values, display };
  });
  return changed ? next : envelopes;
}

/**
 * The envelope table after `before` rows were replaced by `after` rows on the sheet (e.g. a row
 * the server sent back without a fresh envelope table): keeps a cached table consistent with the
 * cached transactions it came with.
 */
export function envelopesAfterRowChanges(
  envelopes: EnvelopeRowDto[] | null,
  before: (TransactionRowDto | null | undefined)[],
  after: (TransactionRowDto | null | undefined)[],
): EnvelopeRowDto[] | null {
  if (!envelopes) return envelopes;
  return applySpendingDeltas(
    envelopes,
    spendingDeltas(
      spendingByEnvelope(before.map((r) => r ?? null)),
      spendingByEnvelope(after.map((r) => r ?? null)),
    ),
  );
}

/**
 * The one source of envelope balances in the app: the sheet's last envelope table with every
 * local change since then applied. The server's table matches the server's transactions it came
 * with (the engine keeps them in step, see `envelopesAfterRowChanges`), so the local change is
 * exactly the spending of the optimistic rows (`buildViewRows`: queued and in-flight edits, new
 * rows, deletes, splits, and split group saves, with formula costs evaluated) minus the spending
 * of the server's rows. Once the server confirms a change, it leaves the queue in the same step
 * that its result enters the cache, so nothing is counted twice; a fresh table from the server
 * replaces everything.
 */
export function liveEnvelopes(
  state: PayPeriodStateDto | undefined,
  queue: QueuedMutation[],
): EnvelopeRowDto[] | null {
  if (!state?.envelopes) return null;
  if (!queue.some((m) => m.sheetName === state.sheetName))
    return state.envelopes;
  const viewRows = buildViewRows(state, queue);
  return applySpendingDeltas(
    state.envelopes,
    spendingDeltas(
      spendingByEnvelope(state.transactions),
      spendingByEnvelope(viewRows),
    ),
  );
}

/** `liveEnvelopes`, memoized for a component. */
export function useLiveEnvelopes(
  state: PayPeriodStateDto | undefined,
  queue: QueuedMutation[],
): EnvelopeRowDto[] | null {
  return useMemo(() => liveEnvelopes(state, queue), [state, queue]);
}
