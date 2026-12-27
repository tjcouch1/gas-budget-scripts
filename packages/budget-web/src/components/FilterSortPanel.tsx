import type { ReactNode, RefObject } from "react";
import {
  MISSING_FIELD_LABEL,
  MISSING_FILTERS,
  NO_ENVELOPE,
  NO_FILTERS,
  SORTS,
  type RowFilters,
  type SortId,
} from "../lib/rows.ts";
import { Button, Dialog, inputClass } from "./ui.tsx";

const legendClass =
  "mb-1 text-xs font-semibold uppercase tracking-wide text-slate-500 dark:text-slate-400";

function toggled<T>(list: T[], item: T, on: boolean): T[] {
  return on ? [...list, item] : list.filter((x) => x !== item);
}

function CheckGroup({
  legend,
  children,
}: {
  legend: string;
  children: ReactNode;
}) {
  return (
    <fieldset className="mt-4 min-w-0">
      <legend className={legendClass}>{legend}</legend>
      <div className="grid grid-cols-2 gap-x-3">{children}</div>
    </fieldset>
  );
}

function Check({
  label,
  checked,
  onChange,
}: {
  label: string;
  checked: boolean;
  onChange: (on: boolean) => void;
}) {
  return (
    <label className="flex min-h-11 min-w-0 cursor-pointer items-center gap-2 text-sm">
      <input
        type="checkbox"
        className="size-5 shrink-0 accent-teal-700"
        checked={checked}
        onChange={(e) => onChange(e.target.checked)}
      />
      <span className="break-words">{label}</span>
    </label>
  );
}

/** The sort and filter choices of the expense list; every change applies at once. */
export function FilterSortPanel({
  id,
  anchorRef,
  sort,
  onSort,
  envelopes,
  filters,
  onFilters,
  matching,
  onClose,
}: {
  id: string;
  anchorRef: RefObject<HTMLButtonElement | null>;
  sort: SortId;
  onSort: (sort: SortId) => void;
  /** Envelope names in sheet order ("No envelope" is added first). */
  envelopes: string[];
  filters: RowFilters;
  onFilters: (filters: RowFilters) => void;
  /** Transactions the list currently matches. */
  matching: number;
  onClose: () => void;
}) {
  const active = filters.envelopes.length + filters.missing.length > 0;
  return (
    <Dialog
      id={id}
      title="Filter & sort"
      anchorRef={anchorRef}
      onClose={onClose}
      footer={
        <div className="space-y-2">
          <p
            role="status"
            className="text-center text-sm text-slate-600 dark:text-slate-400"
          >
            {matching} matching{" "}
            {matching === 1 ? "transaction" : "transactions"}
          </p>
          <div className="grid grid-cols-2 gap-2">
            <Button disabled={!active} onClick={() => onFilters(NO_FILTERS)}>
              Clear filters
            </Button>
            <Button variant="primary" onClick={onClose}>
              Done
            </Button>
          </div>
        </div>
      }
    >
      <label className="block">
        <span className={`block ${legendClass}`}>Sort</span>
        <select
          className={inputClass}
          value={sort}
          onChange={(e) => onSort(e.target.value as SortId)}
        >
          {SORTS.map((x) => (
            <option key={x.id} value={x.id}>
              {x.label}
            </option>
          ))}
        </select>
      </label>
      <CheckGroup legend="Envelope">
        {[NO_ENVELOPE, ...envelopes].map((name) => (
          <Check
            key={name}
            label={name === NO_ENVELOPE ? MISSING_FIELD_LABEL.envelope : name}
            checked={filters.envelopes.includes(name)}
            onChange={(on) =>
              onFilters({
                ...filters,
                envelopes: toggled(filters.envelopes, name, on),
              })
            }
          />
        ))}
      </CheckGroup>
      <CheckGroup legend="Missing">
        {MISSING_FILTERS.map((f) => (
          <Check
            key={f.id}
            label={f.label}
            checked={filters.missing.includes(f.id)}
            onChange={(on) =>
              onFilters({
                ...filters,
                missing: toggled(filters.missing, f.id, on),
              })
            }
          />
        ))}
      </CheckGroup>
    </Dialog>
  );
}
