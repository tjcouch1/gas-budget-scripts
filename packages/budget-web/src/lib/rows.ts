import type {
  EnvelopeRowDto,
  PayPeriodStateDto,
  TransactionRowDto,
} from "@budget/shared";

/** A row as displayed: a server row, possibly with queued (optimistic) edits applied. */
export interface ViewRow extends TransactionRowDto {
  /** True when a queued mutation affects this row. */
  pending?: boolean;
  /** True for placeholder children of a queued split (no real row yet). */
  synthetic?: boolean;
  /** True when this row has a queued split. */
  splitPending?: boolean;
  /** The tab the row belongs to. Set by `buildViewRows`. */
  sheetName?: string;
  /** Key for React lists. */
  key: string;
}

export type FilterId = "incomplete" | "all" | "issues";

export const FILTERS: { id: FilterId; label: string }[] = [
  { id: "incomplete", label: "Incomplete" },
  { id: "all", label: "All" },
  { id: "issues", label: "Errors/Notes" },
];

export type MissingField = "envelope" | "cost" | "name" | "date" | "paidWith";

export const MISSING_FIELD_LABEL: Record<MissingField, string> = {
  envelope: "No envelope",
  cost: "No cost",
  name: "No name",
  date: "No date",
  paidWith: "No paid with",
};

/** The required fields (envelope, cost, name, date, paid with) a row lacks, in display order. */
export function missingFields(row: TransactionRowDto): MissingField[] {
  const missing: MissingField[] = [];
  if (row.envelope.trim() === "") missing.push("envelope");
  if (row.cost === null && row.costDisplay.trim() === "") missing.push("cost");
  if (row.name.trim() === "") missing.push("name");
  if (row.date.trim() === "") missing.push("date");
  if (row.paidWith.trim() === "") missing.push("paidWith");
  return missing;
}

/** Lacks a required field. A row with every field blank is an empty sheet row, not a transaction. */
export function isIncomplete(row: TransactionRowDto): boolean {
  const n = missingFields(row).length;
  return n > 0 && n < 5;
}

export function matchesFilter(row: ViewRow, filter: FilterId): boolean {
  switch (filter) {
    case "all":
      return true;
    case "incomplete":
      return isIncomplete(row);
    case "issues":
      return row.isError || row.isNote || row.note.trim() !== "";
  }
}

/** Shown in place of a blank name, and searchable as such. */
export const NO_NAME = "(no name)";

export function matchesSearch(row: ViewRow, query: string): boolean {
  const q = query.trim().toLowerCase();
  if (!q) return true;
  // The placeholder matches from its start only, so ordinary searches don't list every blank name
  const typed = q.replace(/^\(/, "");
  if (!row.name.trim() && typed.length >= 4 && "no name)".startsWith(typed))
    return true;
  return [row.name, row.envelope, row.paidWith, row.date, row.costDisplay].some(
    (field) => field.toLowerCase().includes(q),
  );
}

/** The "Details" filter: rows lacking a field, or rows of one envelope. */
export type DetailsFilter =
  "any" | `missing:${MissingField}` | `envelope:${string}`;

export const MISSING_FILTERS: {
  id: `missing:${MissingField}`;
  label: string;
}[] = [
  { id: "missing:envelope", label: "Missing envelope" },
  { id: "missing:cost", label: "Missing cost" },
  { id: "missing:name", label: "Missing name" },
  { id: "missing:date", label: "Missing date" },
  { id: "missing:paidWith", label: "Missing paid with" },
];

/** A stored or chosen value as a details filter; "any" for anything unknown. */
export function parseDetailsFilter(value: unknown): DetailsFilter {
  if (typeof value !== "string") return "any";
  if (value.startsWith("envelope:") && value.length > "envelope:".length)
    return value as DetailsFilter;
  return MISSING_FILTERS.find((f) => f.id === value)?.id ?? "any";
}

export function detailsLabel(details: DetailsFilter): string {
  if (details.startsWith("envelope:"))
    return `Envelope ${details.slice("envelope:".length)}`;
  return MISSING_FILTERS.find((f) => f.id === details)?.label ?? "Any";
}

export function matchesDetails(row: ViewRow, details: DetailsFilter): boolean {
  if (details === "any") return true;
  if (details.startsWith("envelope:"))
    return row.envelope === details.slice("envelope:".length);
  return missingFields(row).some((f) => details === `missing:${f}`);
}

/** The tab, the search text and the details filter, all on the same row. */
export function matchesView(
  row: ViewRow,
  filter: FilterId,
  query: string,
  details: DetailsFilter = "any",
): boolean {
  return (
    matchesFilter(row, filter) &&
    matchesSearch(row, query) &&
    matchesDetails(row, details)
  );
}

export interface RowGroup {
  id: string;
  rows: ViewRow[];
}

/**
 * Filters rows and nests split groups. A group is kept whole (parent plus
 * children, in order) when any member matches, so the split context is never lost.
 */
export function groupRows(
  rows: ViewRow[],
  filter: FilterId,
  query: string,
  /** Rows that stay listed even when they no longer match (e.g. just categorized, still saving). */
  keep: (row: ViewRow) => boolean = () => false,
  details: DetailsFilter = "any",
): RowGroup[] {
  const groups: RowGroup[] = [];
  for (const row of rows) {
    const last = groups[groups.length - 1];
    if (row.splitGroupId !== null && last?.id === `g:${row.splitGroupId}`) {
      last.rows.push(row);
    } else {
      groups.push({
        id:
          row.splitGroupId !== null ? `g:${row.splitGroupId}` : `r:${row.key}`,
        rows: [row],
      });
    }
  }
  return groups.filter((g) =>
    g.rows.some((r) => keep(r) || matchesView(r, filter, query, details)),
  );
}

export type SortId =
  | "sheet"
  | "date-asc"
  | "date-desc"
  | "name-asc"
  | "name-desc"
  | "cost-asc"
  | "cost-desc"
  | "envelope-asc"
  | "envelope-desc";

export const SORTS: { id: SortId; label: string }[] = [
  { id: "sheet", label: "Sheet order" },
  { id: "date-asc", label: "Date (oldest first)" },
  { id: "date-desc", label: "Date (newest first)" },
  { id: "name-asc", label: "Name (A-Z)" },
  { id: "name-desc", label: "Name (Z-A)" },
  { id: "cost-asc", label: "Cost (low to high)" },
  { id: "cost-desc", label: "Cost (high to low)" },
  { id: "envelope-asc", label: "Envelope (A-Z)" },
  { id: "envelope-desc", label: "Envelope (Z-A)" },
];

/**
 * Orders groups by their parent row (the group's first row); children stay in sheet order under
 * it. Pay periods keep their order (each one is sorted on its own). Rows lacking the sorted
 * value go first in either direction (they usually still need filling in). Ties keep sheet order.
 */
export function sortGroups(groups: RowGroup[], sort: SortId): RowGroup[] {
  if (sort === "sheet") return groups;
  const [field, dir] = sort.split("-") as [string, "asc" | "desc"];
  const sign = dir === "asc" ? 1 : -1;
  const valueOf = (row: ViewRow): string | number | null => {
    switch (field) {
      case "date":
        return row.date || null;
      case "name":
        return row.name.trim() ? row.name.toLowerCase() : null;
      case "cost":
        return row.cost !== null && Number.isFinite(row.cost) ? row.cost : null;
      default:
        return row.envelope ? row.envelope.toLowerCase() : null;
    }
  };
  const compare = (a: RowGroup, b: RowGroup): number => {
    const x = valueOf(a.rows[0]);
    const y = valueOf(b.rows[0]);
    if (x === null || y === null) return x === y ? 0 : x === null ? -1 : 1;
    return x < y ? -sign : x > y ? sign : 0;
  };
  // Consecutive groups of one pay period form a run, sorted on its own
  const result: RowGroup[] = [];
  for (let i = 0; i < groups.length;) {
    let j = i + 1;
    while (
      j < groups.length &&
      groups[j].rows[0].sheetName === groups[i].rows[0].sheetName
    )
      j++;
    result.push(...groups.slice(i, j).sort(compare));
    i = j;
  }
  return result;
}

/** Non-null rows of a state, in sheet order. */
export function stateRows(state: PayPeriodStateDto | undefined): ViewRow[] {
  if (!state) return [];
  return state.transactions
    .filter((t): t is TransactionRowDto => t !== null)
    .map((t) => ({ ...t, key: `row:${t.rowIndex}` }));
}

/** A row that may be split: not a child in the middle of a group. */
export function isSplitChild(row: ViewRow, all: ViewRow[]): boolean {
  if (row.splitGroupId === null) return false;
  const first = all.find((r) => r.splitGroupId === row.splitGroupId);
  return first !== undefined && first.rowIndex !== row.rowIndex;
}

export function isSplitParent(row: ViewRow, all: ViewRow[]): boolean {
  if (row.splitGroupId === null) return false;
  const first = all.find((r) => r.splitGroupId === row.splitGroupId);
  return (
    first?.rowIndex === row.rowIndex &&
    all.some(
      (r) => r.splitGroupId === row.splitGroupId && r.rowIndex !== row.rowIndex,
    )
  );
}

/**
 * Envelope choices with the recently chosen ones first (most recent first),
 * then the rest by how often they are used in the current sheet (most used
 * first), then sheet order, so the likely choice is one tap away.
 */
export function orderEnvelopeOptions(
  options: string[],
  rows: TransactionRowDto[],
  recent: string[] = [],
): string[] {
  const counts = new Map<string, number>();
  for (const r of rows) {
    if (r.envelope) counts.set(r.envelope, (counts.get(r.envelope) ?? 0) + 1);
  }
  return options
    .map((name, i) => ({
      name,
      i,
      n: counts.get(name) ?? 0,
      r: recent.indexOf(name) >= 0 ? recent.indexOf(name) : Infinity,
    }))
    .sort((a, b) =>
      a.r !== b.r ? (a.r < b.r ? -1 : 1) : b.n - a.n || a.i - b.i,
    )
    .map((o) => o.name);
}

/** `Remain` is column 4 of the envelope table, i.e. index 3 of `display`/`values`. */
export const ENVELOPE_COLUMNS = [
  "Available Cumul",
  "Size",
  "Spent",
  "Remain",
  "Remain Cumul",
  "Size YTD",
  "Spent YTD",
  "Spent Avg YTD",
  "Size Projected",
  "Spent Projected",
] as const;
export const CORE_COLUMN_INDEXES = [1, 2, 3, 4] as const;
export const REMAIN_INDEX = 3;

export function envelopeRemain(
  envelopes: EnvelopeRowDto[] | null,
  name: string,
): { display: string; value: number | null } | null {
  const row = envelopes?.find((e) => e.name === name);
  if (!row) return null;
  return {
    display: row.display[REMAIN_INDEX] ?? "",
    value: row.values[REMAIN_INDEX] ?? null,
  };
}
