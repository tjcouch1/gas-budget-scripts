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

/** Fields the Missing checkboxes offer; a missing envelope is an Envelope choice instead. */
export type MissingFilter = Exclude<MissingField, "envelope">;

export const MISSING_FILTERS: { id: MissingFilter; label: string }[] = [
  { id: "cost", label: "Cost" },
  { id: "name", label: "Name" },
  { id: "date", label: "Date" },
  { id: "paidWith", label: "Paid with" },
];

/** The "No envelope" entry among the chosen envelopes (no envelope has an empty name). */
export const NO_ENVELOPE = "";

/** The checkbox filters. A group with nothing checked does not narrow the list. */
export interface RowFilters {
  envelopes: string[];
  missing: MissingFilter[];
}

export const NO_FILTERS: RowFilters = { envelopes: [], missing: [] };

/** The stored form of the single "Details" choice this replaced. */
function migrateDetails(details: unknown): RowFilters {
  if (typeof details !== "string") return NO_FILTERS;
  if (details === "missing:envelope")
    return { envelopes: [NO_ENVELOPE], missing: [] };
  if (details.startsWith("envelope:")) {
    const name = details.slice("envelope:".length);
    return name ? { envelopes: [name], missing: [] } : NO_FILTERS;
  }
  const field = MISSING_FILTERS.find((f) => details === `missing:${f.id}`);
  return field ? { envelopes: [], missing: [field.id] } : NO_FILTERS;
}

/** The filters in a stored settings object, tolerating anything. */
export function parseRowFilters(stored: Record<string, unknown>): RowFilters {
  const { envelopes, missing, details } = stored;
  if (envelopes === undefined && missing === undefined)
    return migrateDetails(details);
  const unique = (value: unknown): unknown[] =>
    Array.isArray(value) ? [...new Set<unknown>(value)] : [];
  return {
    envelopes: unique(envelopes).filter((x) => typeof x === "string"),
    missing: unique(missing).filter((x): x is MissingFilter =>
      MISSING_FILTERS.some((f) => f.id === x),
    ),
  };
}

/** One entry per checked box: its label, and the filters without it. */
export function activeFilters(
  filters: RowFilters,
): { key: string; label: string; without: RowFilters }[] {
  return [
    ...filters.envelopes.map((name) => ({
      key: `envelope:${name}`,
      label: name === NO_ENVELOPE ? MISSING_FIELD_LABEL.envelope : name,
      without: {
        ...filters,
        envelopes: filters.envelopes.filter((x) => x !== name),
      },
    })),
    ...filters.missing.map((field) => ({
      key: `missing:${field}`,
      label: MISSING_FIELD_LABEL[field],
      without: {
        ...filters,
        missing: filters.missing.filter((x) => x !== field),
      },
    })),
  ];
}

/** The filters in words: "Gas or Home; and No cost". */
export function filtersLabel(filters: RowFilters): string {
  const labels = activeFilters(filters).map((f) => f.label);
  const split = filters.envelopes.length;
  return [labels.slice(0, split), labels.slice(split)]
    .filter((group) => group.length > 0)
    .map((group) => group.join(" or "))
    .join("; and ");
}

/** Any checked envelope, AND lacking any checked field. */
export function matchesRowFilters(row: ViewRow, filters: RowFilters): boolean {
  const { envelopes, missing } = filters;
  const envelope = row.envelope.trim() === "" ? NO_ENVELOPE : row.envelope;
  if (envelopes.length > 0 && !envelopes.includes(envelope)) return false;
  return (
    missing.length === 0 ||
    missingFields(row).some((f) => (missing as MissingField[]).includes(f))
  );
}

/** The tab, the search text and the checkbox filters, all on the same row. */
export function matchesView(
  row: ViewRow,
  filter: FilterId,
  query: string,
  filters: RowFilters = NO_FILTERS,
): boolean {
  return (
    matchesFilter(row, filter) &&
    matchesSearch(row, query) &&
    matchesRowFilters(row, filters)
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
  filters: RowFilters = NO_FILTERS,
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
    g.rows.some((r) => keep(r) || matchesView(r, filter, query, filters)),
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
