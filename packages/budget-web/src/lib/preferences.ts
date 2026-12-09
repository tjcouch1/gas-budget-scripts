import { useSyncExternalStore } from "react";
import { FILTERS, type FilterId } from "./rows.ts";

/** Per-device preference (not a secret): whether Envelope choosers start expanded. */
export const ENVELOPE_EXPANDED_KEY = "budget.envelopeExpanded";

export function getEnvelopeExpanded(): boolean {
  try {
    return localStorage.getItem(ENVELOPE_EXPANDED_KEY) === "1";
  } catch {
    return false;
  }
}

export function setEnvelopeExpanded(expanded: boolean): void {
  try {
    localStorage.setItem(ENVELOPE_EXPANDED_KEY, expanded ? "1" : "0");
  } catch {
    // storage unavailable: the preference just does not persist
  }
}

export const DETAILS_OPEN_KEY = "budget.detailsOpen";
export const PAID_WITH_EXPANDED_KEY = "budget.paidWithExpanded";

function readFlag(key: string): boolean {
  try {
    return localStorage.getItem(key) === "1";
  } catch {
    return false;
  }
}
function writeFlag(key: string, on: boolean): void {
  try {
    localStorage.setItem(key, on ? "1" : "0");
  } catch {
    // storage unavailable: the preference just does not persist
  }
}

export const getDetailsOpen = () => readFlag(DETAILS_OPEN_KEY);
export const setDetailsOpen = (open: boolean) =>
  writeFlag(DETAILS_OPEN_KEY, open);
export const getPaidWithExpanded = () => readFlag(PAID_WITH_EXPANDED_KEY);
export const setPaidWithExpanded = (expanded: boolean) =>
  writeFlag(PAID_WITH_EXPANDED_KEY, expanded);

/** Per-device recently chosen envelopes, most recent first (kept short). */
export const RECENT_ENVELOPES_KEY = "budget.recentEnvelopes";
const RECENT_ENVELOPES_MAX = 30;

export function getRecentEnvelopes(): string[] {
  try {
    const parsed: unknown = JSON.parse(
      localStorage.getItem(RECENT_ENVELOPES_KEY) ?? "[]",
    );
    return Array.isArray(parsed)
      ? parsed.filter((x): x is string => typeof x === "string")
      : [];
  } catch {
    return [];
  }
}

/** Moves the envelope to the front of the recently-used list. */
export function recordRecentEnvelope(name: string): void {
  if (!name) return;
  try {
    const next = [name, ...getRecentEnvelopes().filter((n) => n !== name)];
    localStorage.setItem(
      RECENT_ENVELOPES_KEY,
      JSON.stringify(next.slice(0, RECENT_ENVELOPES_MAX)),
    );
  } catch {
    // storage unavailable: the order just does not persist
  }
}

/** Per-device display preference: rows missing an envelope show the chip selector instead of the dropdown. */
export const INLINE_ENVELOPE_CHIPS_KEY = "budget.inlineEnvelopeChips";
const inlineChipListeners = new Set<() => void>();

/** Defaults to on; only an explicit stored "0" turns it off. */
export const getInlineEnvelopeChips = () => {
  try {
    return localStorage.getItem(INLINE_ENVELOPE_CHIPS_KEY) !== "0";
  } catch {
    return true;
  }
};
export function setInlineEnvelopeChips(on: boolean): void {
  writeFlag(INLINE_ENVELOPE_CHIPS_KEY, on);
  inlineChipListeners.forEach((l) => l());
}
function subscribeInlineChips(listener: () => void): () => void {
  inlineChipListeners.add(listener);
  window.addEventListener("storage", listener);
  return () => {
    inlineChipListeners.delete(listener);
    window.removeEventListener("storage", listener);
  };
}
export function useInlineEnvelopeChips(): [boolean, (on: boolean) => void] {
  return [
    useSyncExternalStore(subscribeInlineChips, getInlineEnvelopeChips),
    setInlineEnvelopeChips,
  ];
}

// ---------------------------------------------------------------------------
// Expenses filter settings: ONE object under one key. Add new fields to
// ExpensesFilterSettings (and its default/validation below); unknown or missing
// stored fields are tolerated and unknown ones are kept when saving.
// ---------------------------------------------------------------------------

export const EXPENSES_FILTER_KEY = "budget.expensesFilter";
const EXPENSES_FILTER_VERSION = 1;

export interface ExpensesFilterSettings {
  filter: FilterId;
  search: string;
}

const DEFAULT_EXPENSES_FILTER: ExpensesFilterSettings = {
  filter: "incomplete",
  search: "",
};

function readStoredFilterObject(): Record<string, unknown> {
  try {
    const parsed: unknown = JSON.parse(
      localStorage.getItem(EXPENSES_FILTER_KEY) ?? "null",
    );
    return typeof parsed === "object" && parsed !== null
      ? (parsed as Record<string, unknown>)
      : {};
  } catch {
    return {};
  }
}

export function getExpensesFilterSettings(): ExpensesFilterSettings {
  const stored = readStoredFilterObject();
  const filter = FILTERS.find((f) => f.id === stored.filter)?.id;
  return {
    filter: filter ?? DEFAULT_EXPENSES_FILTER.filter,
    search:
      typeof stored.search === "string"
        ? stored.search
        : DEFAULT_EXPENSES_FILTER.search,
  };
}

export function setExpensesFilterSettings(
  patch: Partial<ExpensesFilterSettings>,
): void {
  try {
    localStorage.setItem(
      EXPENSES_FILTER_KEY,
      JSON.stringify({
        ...readStoredFilterObject(),
        ...getExpensesFilterSettings(),
        ...patch,
        v: EXPENSES_FILTER_VERSION,
      }),
    );
  } catch {
    // storage unavailable: the filter just does not persist
  }
}

// ---------------------------------------------------------------------------
// Envelope chip values (own block, kept apart from the filter settings above):
// which balance the envelope chips show under each name. Per device.
// ---------------------------------------------------------------------------

/** "cumulative": Remain Cumul (default); "remaining": this sheet's Remain; "both": both lines. */
export type EnvelopeChipValues = "cumulative" | "remaining" | "both";

export const ENVELOPE_CHIP_VALUES_KEY = "budget.envelopeChipValues";
const ENVELOPE_CHIP_VALUES: readonly EnvelopeChipValues[] = [
  "cumulative",
  "remaining",
  "both",
];
const envelopeChipValuesListeners = new Set<() => void>();

export function getEnvelopeChipValues(): EnvelopeChipValues {
  try {
    const stored = localStorage.getItem(ENVELOPE_CHIP_VALUES_KEY);
    return ENVELOPE_CHIP_VALUES.find((v) => v === stored) ?? "cumulative";
  } catch {
    return "cumulative";
  }
}

export function setEnvelopeChipValues(value: EnvelopeChipValues): void {
  try {
    localStorage.setItem(ENVELOPE_CHIP_VALUES_KEY, value);
  } catch {
    // storage unavailable: the preference just does not persist
  }
  envelopeChipValuesListeners.forEach((l) => l());
}

function subscribeEnvelopeChipValues(listener: () => void): () => void {
  envelopeChipValuesListeners.add(listener);
  window.addEventListener("storage", listener);
  return () => {
    envelopeChipValuesListeners.delete(listener);
    window.removeEventListener("storage", listener);
  };
}

export function useEnvelopeChipValues(): [
  EnvelopeChipValues,
  (value: EnvelopeChipValues) => void,
] {
  return [
    useSyncExternalStore(subscribeEnvelopeChipValues, getEnvelopeChipValues),
    setEnvelopeChipValues,
  ];
}
