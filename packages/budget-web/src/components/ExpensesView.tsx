import { useEffect, useId, useMemo, useRef, useState } from "react";
import type { EnvelopeRowDto, PayPeriodStateDto } from "@budget/shared";
import { formatCost, formatShortDate } from "../lib/format.ts";
import {
  activeFilters,
  filtersLabel,
  FILTERS,
  groupRows,
  matchesFilter,
  matchesView,
  NO_FILTERS,
  NO_NAME,
  MISSING_FIELD_LABEL,
  missingFields,
  orderEnvelopeOptions,
  SORTS,
  sortGroups,
  type FilterId,
  type RowFilters,
  type SortId,
  type ViewRow,
} from "../lib/rows.ts";
import type { SyncEngine } from "../sync/engine.ts";
import {
  getExpensesFilterSettings,
  getRecentEnvelopes,
  recordRecentEnvelope,
  setExpensesFilterSettings,
  useInlineEnvelopeChips,
} from "../lib/preferences.ts";
import { useLiveEnvelopes } from "../sync/envelopes.ts";
import { buildViewRows } from "../sync/optimistic.ts";
import type { EngineSnapshot } from "../sync/types.ts";
import { EnvelopeChipChooser } from "./EnvelopeChipChooser.tsx";
import { FilterSortPanel } from "./FilterSortPanel.tsx";
import { NewExpenseSheet } from "./NewExpenseSheet.tsx";
import { TransactionSheet } from "./TransactionSheet.tsx";
import { Button, inputClass } from "./ui.tsx";

export type SaveStatus = "conflict" | "offline" | "saving" | "saved";

const STATUS_LABEL: Record<SaveStatus, string> = {
  conflict: "Conflict",
  offline: "Queued – offline",
  saving: "Saving…",
  saved: "Saved ✓",
};

const STATUS_COLOR: Record<SaveStatus, string> = {
  conflict: "text-red-600",
  offline: "text-amber-600",
  saving: "text-sky-600",
  saved: "text-emerald-600",
};

/** Where a row's changes stand: not yet at the sheet, in conflict, or just confirmed. */
export function rowStatus(
  row: ViewRow,
  s: Pick<EngineSnapshot, "conflicts" | "offline" | "recentlySaved">,
): SaveStatus | null {
  if (row.synthetic)
    return row.pending ? (s.offline ? "offline" : "saving") : null;
  const same = (m: { sheetName: string; rowIndex: number }) =>
    m.sheetName === row.sheetName && m.rowIndex === row.rowIndex;
  if (s.conflicts.some((c) => same(c.mutation))) return "conflict";
  if (row.pending) return s.offline ? "offline" : "saving";
  if (s.recentlySaved.some(same)) return "saved";
  return null;
}

export function RowButton({
  row,
  dim,
  status,
  highlighted,
  envelopeChoices,
  envelopes,
  useChips,
  onCategorize,
  onOpen,
  onShowInAll,
}: {
  row: ViewRow;
  dim: boolean;
  status: SaveStatus | null;
  highlighted: boolean;
  /** Envelopes a row missing its envelope can be put in from the list; null hides the dropdown. */
  envelopeChoices: string[] | null;
  /** Balances shown on the inline chips. */
  envelopes: EnvelopeRowDto[] | null;
  /** Show the chip selector (full width, below the row) instead of the dropdown. */
  useChips: boolean;
  onCategorize: (row: ViewRow, envelope: string) => void;
  onOpen: (row: ViewRow) => void;
  /** Present in the Incomplete and Errors/Notes filters: jump to the row in All. */
  onShowInAll: ((row: ViewRow) => void) | null;
}) {
  const missing = missingFields(row);
  const noEnvelope = missing.includes("envelope");
  // Remembered from when the row is created: the chips stay (showing the choice) after the row is
  // categorized. The setting itself applies live.
  const [startedNoEnvelope] = useState(noEnvelope);
  const chipsShown =
    useChips && (noEnvelope || startedNoEnvelope) && envelopeChoices !== null;
  const tone = row.isError
    ? "border-l-4 border-l-red-500"
    : row.isNote
      ? "border-l-4 border-l-pink-400"
      : row.note
        ? // A Name-cell note without a special background: a bar in the text color
          "border-l-4 border-l-slate-700 dark:border-l-slate-200"
        : missing.length > 0 && missing.length < 5
          ? "border-l-4 border-l-orange-400"
          : "";
  const nameBlock = (
    <span className="flex min-w-0 flex-1 flex-col text-left">
      <span className="truncate font-medium">{row.name || NO_NAME}</span>
      <span className="truncate text-xs text-slate-500 dark:text-slate-400">
        {formatShortDate(row.date)}
        {row.paidWith ? ` · ${row.paidWith}` : ""}
        {row.taxDeductible.trim() ? " · Tax deductible" : ""}
      </span>
      {missing.length > 0 && missing.length < 5 && (
        <span
          data-testid="missing-fields"
          className="truncate text-xs font-semibold text-orange-600"
        >
          {missing.map((f) => MISSING_FIELD_LABEL[f]).join(" · ")}
        </span>
      )}
      {status && (
        <span
          data-testid="row-status"
          data-row-status={status}
          className={`truncate text-xs font-medium ${STATUS_COLOR[status]}`}
        >
          {STATUS_LABEL[status]}
        </span>
      )}
    </span>
  );
  const costBlock = (
    <span className="flex shrink-0 flex-col items-end">
      <span className="font-medium tabular-nums">{formatCost(row) || "—"}</span>
      <span className="max-w-32 truncate text-xs text-slate-500">
        {row.envelope}
      </span>
    </span>
  );
  const cls = `flex min-h-14 w-full items-center bg-white dark:bg-slate-900 ${tone} ${
    dim ? "opacity-50" : ""
  } ${highlighted ? "ring-2 ring-inset ring-teal-500" : ""}`;
  if (row.synthetic) {
    return (
      <div className={`${cls} gap-3 px-3 py-2`} data-row-key={row.key}>
        {nameBlock}
        {costBlock}
      </div>
    );
  }
  const open =
    "flex items-center gap-3 self-stretch py-2 hover:bg-teal-50 dark:hover:bg-slate-800";
  const inner = (
    <>
      {noEnvelope && envelopeChoices && !chipsShown ? (
        <>
          <button
            type="button"
            className={`${open} min-w-0 flex-1 pl-3`}
            onClick={() => onOpen(row)}
          >
            {nameBlock}
          </button>
          <select
            aria-label={`Envelope for ${row.name || NO_NAME}`}
            className="mx-2 max-w-32 shrink-0 rounded-lg border border-slate-300 bg-white px-1 py-1 text-xs dark:border-slate-600 dark:bg-slate-800"
            value=""
            onChange={(e) => {
              if (e.target.value) onCategorize(row, e.target.value);
            }}
          >
            <option value="">Envelope…</option>
            {envelopeChoices.map((name) => (
              <option key={name} value={name}>
                {name}
              </option>
            ))}
          </select>
          {/* A tap target, not a second button: the name button opens the row for keyboards */}
          <div
            className={`${open} cursor-pointer pr-3`}
            onClick={() => onOpen(row)}
          >
            {costBlock}
          </div>
        </>
      ) : (
        <button
          type="button"
          className={`${open} min-w-0 flex-1 px-3`}
          onClick={() => onOpen(row)}
        >
          {nameBlock}
          {costBlock}
        </button>
      )}
      {onShowInAll && (
        <button
          type="button"
          aria-label="Show in All"
          title="Show in All"
          className="mr-2 flex size-9 shrink-0 items-center justify-center rounded-full text-slate-500 ring-1 ring-slate-300 hover:bg-teal-50 dark:text-slate-300 dark:ring-slate-600 dark:hover:bg-slate-800"
          onClick={() => onShowInAll(row)}
        >
          <svg
            aria-hidden="true"
            viewBox="0 0 24 24"
            className="size-4"
            fill="none"
            stroke="currentColor"
            strokeWidth="2"
            strokeLinecap="round"
            strokeLinejoin="round"
          >
            <path d="M5 12h14M13 6l6 6-6 6" />
          </svg>
        </button>
      )}
    </>
  );
  if (chipsShown && envelopeChoices)
    return (
      <div
        className={cls
          .replace("flex min-h-14", "min-h-14")
          .replace(" items-center", "")}
        data-row-key={row.key}
      >
        <div className="flex min-h-14 w-full items-center">{inner}</div>
        <div className="w-full px-3 pb-2">
          <EnvelopeChipChooser
            inline
            name={row.name}
            value={row.envelope}
            options={orderEnvelopeOptions(
              envelopeChoices,
              [],
              getRecentEnvelopes(),
            )}
            envelopes={envelopes}
            onSelect={(v) => onCategorize(row, v)}
          />
        </div>
      </div>
    );
  return (
    <div className={cls} data-row-key={row.key}>
      {inner}
    </div>
  );
}

export function ExpensesView({
  engine,
  sheetName,
  state,
  rows: currentRows,
  showAll,
  allSheetNames = null,
  dateBounds = null,
  snapshot,
  jumpTo = null,
  onJumpTaken,
}: {
  engine: SyncEngine;
  sheetName: string;
  /** The selected pay period; undefined while it is loading. */
  state: PayPeriodStateDto | undefined;
  /** Rows of the selected pay period, with queued edits applied. */
  rows: ViewRow[];
  /** True when the pay-period dropdown is on "All". */
  showAll: boolean;
  /** Pay periods the multi-period view shows (a date range); null for every pay period. */
  allSheetNames?: string[] | null;
  /** Limits the multi-period view to transactions dated inside (yyyy-MM-dd, inclusive). */
  dateBounds?: { start: string; end: string } | null;
  snapshot: Pick<
    EngineSnapshot,
    | "all"
    | "loadingAll"
    | "loadAllFailed"
    | "queue"
    | "conflicts"
    | "offline"
    | "recentlySaved"
  >;
  /**
   * A request (from outside the list, e.g. the imported rows) to show a row of `sheetName` in
   * the All filter, scrolled to and highlighted once that pay period is shown. A new `seq`
   * repeats the request.
   */
  jumpTo?: { sheetName: string; rowIndex: number; seq: number } | null;
  /** Called once the view has taken over `jumpTo`. */
  onJumpTaken?: () => void;
}) {
  const [inlineChips] = useInlineEnvelopeChips();
  // Restored from, and saved to, the one filter-settings object in preferences.
  const [filter, setFilterState] = useState<FilterId>(
    () => getExpensesFilterSettings().filter,
  );
  const [query, setQueryState] = useState(
    () => getExpensesFilterSettings().search,
  );
  const setFilter = (next: FilterId) => {
    setFilterState(next);
    setExpensesFilterSettings({ filter: next });
  };
  const [sort, setSortState] = useState<SortId>(
    () => getExpensesFilterSettings().sort,
  );
  const setSort = (next: SortId) => {
    setSortState(next);
    setExpensesFilterSettings({ sort: next });
  };
  const setQuery = (next: string) => {
    setQueryState(next);
    setExpensesFilterSettings({ search: next });
  };
  const [filters, setFiltersState] = useState<RowFilters>(() => {
    const { envelopes, missing } = getExpensesFilterSettings();
    return { envelopes, missing };
  });
  const setFilters = (next: RowFilters) => {
    setFiltersState(next);
    setExpensesFilterSettings(next);
  };
  const [panelOpen, setPanelOpen] = useState(false);
  const panelId = useId();
  const panelButton = useRef<HTMLButtonElement>(null);
  const [openKey, setOpenKey] = useState<string | null>(null);
  const [adding, setAdding] = useState(false);
  const [jumpKey, setJumpKey] = useState<string | null>(null);
  const [highlightKey, setHighlightKey] = useState<string | null>(null);
  const listRef = useRef<HTMLUListElement>(null);
  const { all, loadingAll, loadAllFailed, queue } = snapshot;
  // Balances with every local change applied, shared by every envelope chip of this view
  const envelopes = useLiveEnvelopes(state, queue);

  // Multi-period views read several tabs, so they load on demand only (cached rows show
  // meanwhile), in small batches whose rows appear as they arrive.
  const sheetNamesKey = allSheetNames ? JSON.stringify(allSheetNames) : "";
  useEffect(() => {
    if (showAll)
      void engine.loadAll(
        sheetNamesKey ? (JSON.parse(sheetNamesKey) as string[]) : undefined,
      );
  }, [showAll, sheetNamesKey, engine]);

  const allRows = useMemo(
    () =>
      showAll && all
        ? all.sheets
            .filter(
              (sheet) => !allSheetNames || allSheetNames.includes(sheet.name),
            )
            .flatMap((sheet) =>
              buildViewRows(
                {
                  sheetName: sheet.name,
                  taxMultiplier: all.taxMultiplier,
                  transactions: sheet.transactions,
                },
                queue,
                true,
              ),
            )
        : [],
    [showAll, all, queue, allSheetNames],
  );
  // A calendar month cuts across pay periods; rows without a date belong to none
  const datedRows = useMemo(
    () =>
      dateBounds
        ? allRows.filter(
            (r) => r.date >= dateBounds.start && r.date <= dateBounds.end,
          )
        : allRows,
    [allRows, dateBounds],
  );
  const undated = dateBounds
    ? allRows.filter((r) => !r.synthetic && r.date.trim() === "").length
    : 0;
  const rows = showAll ? datedRows : currentRows;

  // Rows whose save is in flight or just confirmed stay listed so the user sees the result.
  const { conflicts, offline, recentlySaved } = snapshot;
  const statuses = useMemo(() => {
    const map = new Map<string, SaveStatus>();
    for (const r of rows) {
      const status = rowStatus(r, { conflicts, offline, recentlySaved });
      if (status) map.set(r.key, status);
    }
    return map;
  }, [rows, conflicts, offline, recentlySaved]);
  const groups = useMemo(
    () =>
      sortGroups(
        groupRows(rows, filter, query, (r) => statuses.has(r.key), filters),
        sort,
      ),
    [rows, filter, query, statuses, sort, filters],
  );
  const counts = useMemo(() => {
    const result = {} as Record<FilterId, number>;
    for (const f of FILTERS)
      result[f.id] = rows.filter(
        (r) => !r.synthetic && matchesFilter(r, f.id),
      ).length;
    return result;
  }, [rows]);
  const openRow = rows.find((r) => r.key === openKey && !r.synthetic) ?? null;
  // The tab the open row lives in: edits and splits go to it with its own fingerprint.
  const openSheetName = openRow?.sheetName ?? sheetName;
  const openAllSheet =
    showAll && openRow
      ? all?.sheets.find((x) => x.name === openSheetName)
      : undefined;
  // The whole split group opens together, in sheet order (queued split placeholders are not editable).
  const openGroup = !openRow
    ? []
    : openRow.splitGroupId === null
      ? [openRow]
      : rows.filter(
          (r) =>
            !r.synthetic &&
            r.splitGroupId === openRow.splitGroupId &&
            (r.sheetName ?? sheetName) === openSheetName,
        );
  const serverRows = openAllSheet
    ? openAllSheet.transactions
    : (state?.transactions ?? []);
  /** The row as last pulled: edits and splits carry its fingerprint. */
  const serverRowOf = (row: ViewRow) =>
    serverRows.find((t) => t?.rowIndex === row.rowIndex) ?? null;
  const canOpen =
    openGroup.length > 0 && openGroup.every((r) => serverRowOf(r) !== null);
  const rawEnvelopeOptions = openAllSheet
    ? openAllSheet.envelopeOptions
    : (state?.envelopeOptions ?? null);
  const options = useMemo(
    () =>
      rawEnvelopeOptions
        ? orderEnvelopeOptions(
            rawEnvelopeOptions,
            rows.filter((r) => !r.synthetic && r.sheetName === openSheetName),
            getRecentEnvelopes(),
          )
        : null,
    // The recent order is re-read whenever a sheet opens or closes
    [rawEnvelopeOptions, rows, openSheetName, openKey, adding],
  );

  // The envelopes of the filter panel, in sheet order (several tabs: each name once)
  const listedEnvelopes = showAll
    ? (all?.sheets ?? [])
        .filter((sheet) => !allSheetNames || allSheetNames.includes(sheet.name))
        .flatMap((sheet) => sheet.envelopeOptions ?? [])
    : (state?.envelopeOptions ?? envelopes?.map((e) => e.name) ?? []);
  // A checked envelope the data lacks stays listed: the filter is never invisible
  const filterEnvelopes = [
    ...new Set([...listedEnvelopes, ...filters.envelopes]),
  ].filter((name) => name !== "");
  const chips = activeFilters(filters);
  const sortLabel =
    sort === "date-desc" ? null : SORTS.find((x) => x.id === sort)?.label;
  const matching = rows.filter(
    (r) => !r.synthetic && matchesView(r, filter, query, filters),
  ).length;

  /** The All-view tab a listed row lives in (null outside All). */
  const sheetOf = (row: ViewRow) =>
    showAll && all
      ? (all.sheets.find((x) => x.name === row.sheetName) ?? null)
      : null;
  const inlineChoices = (row: ViewRow): string[] | null =>
    sheetOf(row)?.envelopeOptions ?? state?.envelopeOptions ?? null;
  const inlineEnvelopes = (): EnvelopeRowDto[] | null => envelopes;
  const categorize = (row: ViewRow, envelope: string) => {
    const sheet = sheetOf(row);
    const server = (sheet?.transactions ?? state?.transactions ?? []).find(
      (t) => t?.rowIndex === row.rowIndex,
    );
    if (!server) return;
    recordRecentEnvelope(envelope, row.name);
    engine.enqueueUpdate(sheet?.name ?? state?.sheetName ?? sheetName, server, {
      envelope,
    });
  };

  // A jump requested from outside waits until its pay period is the one shown
  const [jumpSheet, setJumpSheet] = useState<string | null>(null);
  const jumpSeq = jumpTo?.seq;
  useEffect(() => {
    if (!jumpTo) return;
    setQuery("");
    setFilter("all");
    setFilters(NO_FILTERS);
    setJumpKey(`row:${jumpTo.rowIndex}`);
    setJumpSheet(jumpTo.sheetName);
    // Taken: a later remount of this view (tab switch) must not repeat it
    onJumpTaken?.();
    // Only a new request (seq) starts a jump
  }, [jumpSeq]);

  // "Show in All": switch the filter, then scroll to the row once the All list is rendered.
  useEffect(() => {
    if (!jumpKey || filter !== "all") return;
    if (jumpSheet !== null && (showAll || state?.sheetName !== jumpSheet))
      return;
    const el = [
      ...(listRef.current?.querySelectorAll<HTMLElement>("[data-row-key]") ??
        []),
    ].find((x) => x.dataset.rowKey === jumpKey);
    // The row of another pay period may arrive with that pay period's fresh state
    if (!el && jumpSheet !== null) return;
    el?.scrollIntoView?.({ block: "center" });
    setHighlightKey(jumpKey);
    setJumpKey(null);
    setJumpSheet(null);
    const timer = setTimeout(() => setHighlightKey(null), 2000);
    return () => clearTimeout(timer);
  }, [jumpKey, jumpSheet, filter, groups, showAll, state?.sheetName]);

  return (
    <div>
      <div className="sticky top-0 z-10 space-y-2 bg-slate-50 pb-2 pt-1 dark:bg-slate-950">
        <div className="flex gap-2">
          <input
            className={`${inputClass} min-w-0 flex-1`}
            type="search"
            aria-label="Search"
            placeholder={
              showAll
                ? "Search all pay periods"
                : "Search name, envelope, paid with, date"
            }
            value={query}
            onChange={(e) => setQuery(e.target.value)}
          />
          <Button
            ref={panelButton}
            className={`flex shrink-0 items-center gap-2 ${
              chips.length ? "ring-2! ring-teal-600!" : ""
            }`}
            aria-label={
              chips.length
                ? `Filter & sort, ${chips.length} ${chips.length === 1 ? "filter" : "filters"} active`
                : "Filter & sort"
            }
            aria-haspopup="dialog"
            aria-expanded={panelOpen}
            aria-controls={panelOpen ? panelId : undefined}
            onClick={() => setPanelOpen(true)}
          >
            <svg
              aria-hidden="true"
              viewBox="0 0 24 24"
              className="size-4"
              fill="none"
              stroke="currentColor"
              strokeWidth="2"
              strokeLinecap="round"
            >
              <path d="M4 6h16M7 12h10M10 18h4" />
            </svg>
            Filter &amp; sort
            {chips.length > 0 && (
              <span className="min-w-5 rounded-full bg-teal-700 px-1 text-xs leading-5 text-white">
                {chips.length}
              </span>
            )}
          </Button>
        </div>
        {(chips.length > 0 || sortLabel) && (
          <div className="no-scrollbar flex gap-2 overflow-x-auto sm:flex-wrap">
            {sortLabel && (
              <button
                type="button"
                aria-label={`Sorted by ${sortLabel}. Change sort`}
                className="min-h-11 shrink-0 rounded-full px-3 text-sm text-slate-600 ring-1 ring-inset ring-slate-300 dark:text-slate-300 dark:ring-slate-600"
                onClick={() => setPanelOpen(true)}
              >
                <span aria-hidden="true">⇅ </span>
                {sortLabel}
              </button>
            )}
            {chips.map((chip) => (
              <button
                key={chip.key}
                type="button"
                aria-label={`Remove filter ${chip.label}`}
                className="flex min-h-11 shrink-0 items-center gap-2 rounded-full bg-teal-50 px-3 text-sm font-medium text-teal-900 ring-1 ring-inset ring-teal-600 dark:bg-teal-950 dark:text-teal-200"
                onClick={() => {
                  setFilters(chip.without);
                  // The chip is gone: keep keyboard focus nearby
                  panelButton.current?.focus();
                }}
              >
                <span className="max-w-48 truncate">{chip.label}</span>
                <span aria-hidden="true">×</span>
              </button>
            ))}
          </div>
        )}
        <div
          className="flex gap-2 overflow-x-auto"
          role="tablist"
          aria-label="Filter"
        >
          {FILTERS.map((f) => (
            <button
              key={f.id}
              type="button"
              role="tab"
              aria-selected={filter === f.id}
              onClick={() => setFilter(f.id)}
              className={`min-h-11 shrink-0 rounded-full px-4 text-sm ring-1 ${
                filter === f.id
                  ? "bg-teal-700 text-white ring-teal-700"
                  : "bg-white ring-slate-300 dark:bg-slate-800 dark:ring-slate-600"
              }`}
            >
              {f.label} <span className="opacity-70">{counts[f.id]}</span>
            </button>
          ))}
        </div>
      </div>

      {panelOpen && (
        <FilterSortPanel
          id={panelId}
          anchorRef={panelButton}
          sort={sort}
          onSort={setSort}
          envelopes={filterEnvelopes}
          filters={filters}
          onFilters={setFilters}
          matching={matching}
          onClose={() => setPanelOpen(false)}
        />
      )}

      {showAll && all && (loadingAll || loadAllFailed) && (
        <p role="status" className="pb-2 text-center text-sm text-slate-500">
          {loadingAll
            ? "Loading more pay periods…"
            : "Some pay periods could not be loaded yet. Tap Sync to try again."}
        </p>
      )}

      {undated > 0 && (
        <p
          data-testid="undated-note"
          className="pb-2 text-center text-sm text-slate-500"
        >
          {undated === 1
            ? "1 transaction without a date is hidden."
            : `${undated} transactions without a date are hidden.`}
        </p>
      )}

      {showAll && allSheetNames?.length === 0 ? (
        <p role="status" className="py-10 text-center text-slate-500">
          No pay periods in this range.
        </p>
      ) : showAll && !all ? (
        <p role="status" className="py-10 text-center text-slate-500">
          {loadingAll
            ? "Loading pay periods…"
            : "These pay periods could not be loaded yet. Check your connection and tap Sync to try again."}
        </p>
      ) : !showAll && !state ? (
        <p role="status" className="py-10 text-center text-slate-500">
          Loading this pay period…
        </p>
      ) : groups.length === 0 ? (
        <p className="py-10 text-center text-slate-500">
          {rows.length === 0
            ? dateBounds
              ? "No transactions dated in this month."
              : "No transactions in this pay period yet."
            : chips.length > 0
              ? `Nothing matches. Filters: ${filtersLabel(filters)}.`
              : filter === "incomplete" && !query
                ? "Nothing is incomplete."
                : "Nothing matches."}
        </p>
      ) : (
        <ul ref={listRef} className="space-y-3">
          {groups.map((g, gi) => (
            <li key={g.id} className="space-y-1">
              {showAll &&
                g.rows[0].sheetName !== groups[gi - 1]?.rows[0].sheetName && (
                  <h3 className="px-1 pt-2 text-sm font-semibold text-slate-600 dark:text-slate-300">
                    {g.rows[0].sheetName}
                  </h3>
                )}
              <div className="divide-y divide-slate-100 overflow-hidden rounded-xl shadow-sm ring-1 ring-slate-200 dark:divide-slate-800 dark:ring-slate-700">
                {g.rows.map((r) => (
                  <RowButton
                    key={r.key}
                    row={r}
                    dim={
                      !statuses.has(r.key) &&
                      !matchesView(r, filter, query, filters)
                    }
                    status={statuses.get(r.key) ?? null}
                    highlighted={highlightKey === r.key}
                    envelopeChoices={inlineChoices(r)}
                    envelopes={inlineEnvelopes()}
                    useChips={inlineChips}
                    onCategorize={categorize}
                    onShowInAll={
                      filter === "all"
                        ? null
                        : (row) => {
                            setQuery("");
                            setFilter("all");
                            setFilters(NO_FILTERS);
                            setJumpKey(row.key);
                          }
                    }
                    onOpen={(row) => setOpenKey(row.key)}
                  />
                ))}
              </div>
            </li>
          ))}
        </ul>
      )}

      {/* At the end of the list (not sticky): new rows go after the last row of the selected tab. */}
      {!showAll && state && (
        <Button
          variant="secondary"
          className="mt-4 w-full"
          onClick={() => setAdding(true)}
        >
          New expense
        </Button>
      )}

      {adding && state && !showAll && (
        <NewExpenseSheet
          period={state.sheets.find((x) => x.name === state.sheetName) ?? null}
          envelopeOptions={options}
          envelopeLayoutOptions={state.envelopeOptions}
          envelopes={envelopes}
          paidWithOptions={state.paidWithOptions}
          onSave={(fields) => engine.enqueueAdd(state.sheetName, fields)}
          onClose={() => setAdding(false)}
        />
      )}

      {openRow && canOpen && (
        <TransactionSheet
          key={openRow.key}
          rows={openGroup}
          focusRowIndex={openRow.rowIndex}
          taxMultiplier={
            all && openAllSheet
              ? all.taxMultiplier
              : (state?.taxMultiplier ?? 1)
          }
          envelopeOptions={options}
          envelopeLayoutOptions={rawEnvelopeOptions}
          envelopes={
            state && openSheetName === state.sheetName ? envelopes : null
          }
          paidWithOptions={
            openAllSheet
              ? openAllSheet.paidWithOptions
              : (state?.paidWithOptions ?? null)
          }
          onUpdate={(row, changes) => {
            const server = serverRowOf(row);
            if (server) engine.enqueueUpdate(openSheetName, server, changes);
          }}
          onSplit={(row, splits, parent) => {
            const server = serverRowOf(row);
            if (server)
              engine.enqueueSplit(openSheetName, server, splits, parent);
          }}
          onSaveGroup={(group, edit) => {
            const servers = group.map(serverRowOf);
            if (servers.every((r) => r !== null))
              engine.enqueueGroupUpdate(openSheetName, servers, edit);
          }}
          onDelete={(group) => {
            const servers = group.map(serverRowOf);
            if (servers.every((r) => r !== null))
              engine.enqueueDelete(openSheetName, servers);
          }}
          onClose={() => setOpenKey(null)}
        />
      )}
    </div>
  );
}
