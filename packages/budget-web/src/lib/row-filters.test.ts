import { describe, expect, it } from "vitest";
import { makeRow } from "../test/fixtures.ts";
import {
  EXPENSES_FILTER_KEY,
  getExpensesFilterSettings,
  setExpensesFilterSettings,
} from "./preferences.ts";
import {
  groupRows,
  filtersLabel,
  matchesRowFilters,
  matchesSearch,
  NO_FILTERS,
  type RowFilters,
  type ViewRow,
} from "./rows.ts";

const view = (i: number, over: Partial<ViewRow> = {}): ViewRow => ({
  ...makeRow(i, over),
  key: `row:${i}`,
});

describe("searching for the (no name) placeholder", () => {
  it("does not match blank names for short or unrelated text", () => {
    for (const q of ["a", "no", "am", "name", "("])
      expect(matchesSearch(view(1, { name: "" }), q)).toBe(false);
  });

  it("matches blank names, in full or in part, in any case", () => {
    const blank = view(0, { name: "  " });
    for (const q of ["(no name)", "No Name", "no na"])
      expect(matchesSearch(blank, q)).toBe(true);
    expect(matchesSearch(view(1, { name: "Aldi" }), "no name")).toBe(false);
  });

  it("still matches rows that literally contain the text", () => {
    expect(matchesSearch(view(0, { name: "No Name Deli" }), "no name")).toBe(
      true,
    );
  });
});

const only = (patch: Partial<RowFilters>): RowFilters => ({
  ...NO_FILTERS,
  ...patch,
});

describe("matchesRowFilters", () => {
  const bare = view(0, {
    name: "",
    date: "",
    cost: null,
    costDisplay: "",
    paidWith: "",
  });
  const full = view(1, { name: "Aldi", envelope: "Gas" });

  it("matches everything with nothing checked", () => {
    expect(matchesRowFilters(full, NO_FILTERS)).toBe(true);
    expect(matchesRowFilters(bare, NO_FILTERS)).toBe(true);
  });

  it("matches rows lacking the checked field", () => {
    for (const field of [
      "envelope",
      "cost",
      "name",
      "date",
      "paidWith",
    ] as const) {
      expect(matchesRowFilters(bare, only({ missing: [field] }))).toBe(true);
      expect(matchesRowFilters(full, only({ missing: [field] }))).toBe(false);
    }
  });

  it("matches a row lacking any of the checked fields", () => {
    const noDate = view(2, { name: "Aldi", date: "" });
    expect(matchesRowFilters(noDate, only({ missing: ["cost", "date"] }))).toBe(
      true,
    );
  });

  it("matches any checked envelope exactly, and the empty name as No envelope", () => {
    expect(matchesRowFilters(full, only({ envelopes: ["Gas"] }))).toBe(true);
    expect(matchesRowFilters(full, only({ envelopes: ["Ga"] }))).toBe(false);
    expect(matchesRowFilters(full, only({ envelopes: ["Home", "Gas"] }))).toBe(
      true,
    );
    expect(matchesRowFilters(bare, only({ envelopes: [""] }))).toBe(true);
    expect(matchesRowFilters(full, only({ envelopes: [""] }))).toBe(false);
  });

  it("combines the two groups with AND", () => {
    const noDate = view(2, { envelope: "Gas", date: "" });
    const both = only({ envelopes: ["Gas"], missing: ["date"] });
    expect(matchesRowFilters(noDate, both)).toBe(true);
    expect(matchesRowFilters(full, both)).toBe(false);
    expect(
      matchesRowFilters(view(3, { envelope: "Home", date: "" }), both),
    ).toBe(false);
  });

  it("keeps a split group whole when one member matches both search and filters", () => {
    const rows = [
      view(0, { name: "Mart | ", envelope: "Gas", splitGroupId: "1" }),
      view(1, { name: "Mart | Towels", envelope: "Home", splitGroupId: "1" }),
    ];
    const keep = () => false;
    expect(
      groupRows(rows, "all", "towels", keep, only({ envelopes: ["Home"] }))[0]
        .rows,
    ).toHaveLength(2);
    // Search and filters must match the same row
    expect(
      groupRows(rows, "all", "towels", keep, only({ envelopes: ["Gas"] })),
    ).toEqual([]);
  });
});

describe("filtersLabel", () => {
  it("names each group's choices", () => {
    expect(filtersLabel(only({ envelopes: ["", "Gas"] }))).toBe(
      "No envelope or Gas",
    );
    expect(
      filtersLabel(only({ envelopes: ["Gas"], missing: ["cost", "paidWith"] })),
    ).toBe("Gas; and No cost or No paid with");
  });
});

describe("the stored filters", () => {
  const load = (value: object) => {
    localStorage.setItem(EXPENSES_FILTER_KEY, JSON.stringify(value));
    const { envelopes, missing } = getExpensesFilterSettings();
    return { envelopes, missing };
  };

  it("keeps a stored missing envelope, apart from the envelope choice", () => {
    expect(load({ envelopes: [], missing: ["envelope", "cost"] })).toEqual(
      only({ missing: ["envelope", "cost"] }),
    );
  });

  it("migrates the old single details choice", () => {
    expect(load({ details: "any" })).toEqual(NO_FILTERS);
    expect(load({ details: "envelope:Dining Out" })).toEqual(
      only({ envelopes: ["Dining Out"] }),
    );
    expect(load({ details: "missing:envelope" })).toEqual(
      only({ envelopes: [""] }),
    );
    for (const field of ["cost", "name", "date", "paidWith"] as const)
      expect(load({ details: `missing:${field}` })).toEqual(
        only({ missing: [field] }),
      );
  });

  it("tolerates garbage", () => {
    for (const details of [5, "missing:nope", "envelope:", "other"])
      expect(load({ details })).toEqual(NO_FILTERS);
    expect(load({ envelopes: "Gas", missing: 3 })).toEqual(NO_FILTERS);
    expect(
      load({
        envelopes: [1, "Gas", "Gas", null, ""],
        missing: ["cost", "category", "nope", "cost"],
      }),
    ).toEqual(only({ envelopes: ["Gas", ""], missing: ["cost"] }));
  });

  it("round-trips choices and drops the old field on saving", () => {
    localStorage.setItem(
      EXPENSES_FILTER_KEY,
      JSON.stringify({ details: "missing:date", sort: "sheet" }),
    );
    setExpensesFilterSettings({ envelopes: ["Gas", "Home"] });
    expect(getExpensesFilterSettings()).toMatchObject({
      sort: "sheet",
      envelopes: ["Gas", "Home"],
      missing: ["date"],
    });
    expect(
      JSON.parse(localStorage.getItem(EXPENSES_FILTER_KEY)!),
    ).not.toHaveProperty("details");
  });
});
