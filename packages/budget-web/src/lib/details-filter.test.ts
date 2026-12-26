import { describe, expect, it } from "vitest";
import { makeRow } from "../test/fixtures.ts";
import {
  EXPENSES_FILTER_KEY,
  getExpensesFilterSettings,
  setExpensesFilterSettings,
} from "./preferences.ts";
import {
  groupRows,
  matchesDetails,
  matchesSearch,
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

describe("matchesDetails", () => {
  const bare = view(0, {
    name: "",
    date: "",
    cost: null,
    costDisplay: "",
    paidWith: "",
  });
  const full = view(1, { name: "Aldi", envelope: "Gas" });

  it("matches everything for Any", () => {
    expect(matchesDetails(full, "any")).toBe(true);
  });

  it("matches rows lacking the chosen field", () => {
    for (const field of [
      "envelope",
      "cost",
      "name",
      "date",
      "paidWith",
    ] as const) {
      expect(matchesDetails(bare, `missing:${field}`)).toBe(true);
      expect(matchesDetails(full, `missing:${field}`)).toBe(false);
    }
  });

  it("matches the exact envelope", () => {
    expect(matchesDetails(full, "envelope:Gas")).toBe(true);
    expect(matchesDetails(full, "envelope:Ga")).toBe(false);
  });

  it("keeps a split group whole when one member matches both search and details", () => {
    const rows = [
      view(0, { name: "Mart | ", envelope: "Gas", splitGroupId: "1" }),
      view(1, { name: "Mart | Towels", envelope: "Home", splitGroupId: "1" }),
    ];
    const keep = () => false;
    expect(
      groupRows(rows, "all", "towels", keep, "envelope:Home")[0].rows,
    ).toHaveLength(2);
    // Search and details must match the same row
    expect(groupRows(rows, "all", "towels", keep, "envelope:Gas")).toEqual([]);
  });
});

describe("the stored details filter", () => {
  it("defaults to any for old or bad stored values", () => {
    localStorage.setItem(
      EXPENSES_FILTER_KEY,
      JSON.stringify({ filter: "all", search: "x", v: 1 }),
    );
    expect(getExpensesFilterSettings()).toMatchObject({
      filter: "all",
      search: "x",
      details: "any",
    });
    for (const details of [5, "missing:nope", "envelope:", "other"]) {
      localStorage.setItem(EXPENSES_FILTER_KEY, JSON.stringify({ details }));
      expect(getExpensesFilterSettings().details).toBe("any");
    }
  });

  it("round-trips a choice", () => {
    setExpensesFilterSettings({ details: "envelope:Dining Out" });
    expect(getExpensesFilterSettings().details).toBe("envelope:Dining Out");
  });
});
