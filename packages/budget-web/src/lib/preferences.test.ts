import { beforeEach, describe, expect, it, vi } from "vitest";
import {
  ENVELOPE_EXPANDED_KEY,
  getEnvelopeExpanded,
  setEnvelopeExpanded,
} from "./preferences.ts";

describe("envelope expanded preference", () => {
  beforeEach(() => localStorage.clear());

  it("defaults to collapsed and round-trips", () => {
    expect(getEnvelopeExpanded()).toBe(false);
    setEnvelopeExpanded(true);
    expect(localStorage.getItem(ENVELOPE_EXPANDED_KEY)).toBe("1");
    expect(getEnvelopeExpanded()).toBe(true);
    setEnvelopeExpanded(false);
    expect(getEnvelopeExpanded()).toBe(false);
  });

  it("survives unavailable storage", () => {
    const spy = vi
      .spyOn(Storage.prototype, "getItem")
      .mockImplementation(() => {
        throw new Error("blocked");
      });
    vi.spyOn(Storage.prototype, "setItem").mockImplementation(() => {
      throw new Error("blocked");
    });
    expect(getEnvelopeExpanded()).toBe(false);
    expect(() => setEnvelopeExpanded(true)).not.toThrow();
    spy.mockRestore();
    vi.restoreAllMocks();
  });
});

describe("recent envelopes", () => {
  beforeEach(() => localStorage.clear());

  it("keeps the most recent choice first without duplicates", async () => {
    const { getRecentEnvelopes, recordRecentEnvelope } =
      await import("./preferences.ts");
    expect(getRecentEnvelopes()).toEqual([]);
    recordRecentEnvelope("Gas");
    recordRecentEnvelope("Groceries");
    recordRecentEnvelope("Gas");
    recordRecentEnvelope("");
    expect(getRecentEnvelopes()).toEqual(["Gas", "Groceries"]);
  });

  it("ignores corrupt storage", async () => {
    const { getRecentEnvelopes } = await import("./preferences.ts");
    localStorage.setItem("budget.recentEnvelopes", "{oops");
    expect(getRecentEnvelopes()).toEqual([]);
  });
});

describe("inline envelope chips preference", () => {
  beforeEach(() => localStorage.clear());

  it("defaults to chips, round-trips, and honors a stored false", async () => {
    const { getInlineEnvelopeChips, setInlineEnvelopeChips } =
      await import("./preferences.ts");
    expect(getInlineEnvelopeChips()).toBe(true);
    setInlineEnvelopeChips(false);
    expect(localStorage.getItem("budget.inlineEnvelopeChips")).toBe("0");
    expect(getInlineEnvelopeChips()).toBe(false);
    setInlineEnvelopeChips(true);
    expect(localStorage.getItem("budget.inlineEnvelopeChips")).toBe("1");
    expect(getInlineEnvelopeChips()).toBe(true);
  });
});

describe("expenses filter settings", () => {
  beforeEach(() => localStorage.clear());

  it("defaults to the Incomplete filter with no search", async () => {
    const { getExpensesFilterSettings } = await import("./preferences.ts");
    expect(getExpensesFilterSettings()).toEqual({
      filter: "incomplete",
      search: "",
    });
  });

  it("stores everything in one versioned object under one key", async () => {
    const { getExpensesFilterSettings, setExpensesFilterSettings } =
      await import("./preferences.ts");
    setExpensesFilterSettings({ filter: "issues" });
    setExpensesFilterSettings({ search: "aldi" });
    expect(getExpensesFilterSettings()).toEqual({
      filter: "issues",
      search: "aldi",
    });
    const keys = Object.keys(localStorage).filter((k) => k.includes("ilter"));
    expect(keys).toEqual(["budget.expensesFilter"]);
    expect(
      JSON.parse(localStorage.getItem("budget.expensesFilter")!),
    ).toMatchObject({ v: 1, filter: "issues", search: "aldi" });
  });

  it("tolerates unknown or missing fields and invalid values, and keeps unknown fields on save", async () => {
    const { getExpensesFilterSettings, setExpensesFilterSettings } =
      await import("./preferences.ts");
    localStorage.setItem(
      "budget.expensesFilter",
      JSON.stringify({ v: 7, filter: "bogus", future: { a: 1 } }),
    );
    expect(getExpensesFilterSettings()).toEqual({
      filter: "incomplete",
      search: "",
    });
    setExpensesFilterSettings({ search: "x" });
    expect(
      JSON.parse(localStorage.getItem("budget.expensesFilter")!),
    ).toMatchObject({ future: { a: 1 }, search: "x" });
    localStorage.setItem("budget.expensesFilter", "{oops");
    expect(getExpensesFilterSettings().filter).toBe("incomplete");
    localStorage.setItem("budget.expensesFilter", "null");
    expect(getExpensesFilterSettings().search).toBe("");
  });

  it("survives unavailable storage", async () => {
    const { getExpensesFilterSettings, setExpensesFilterSettings } =
      await import("./preferences.ts");
    vi.spyOn(Storage.prototype, "setItem").mockImplementation(() => {
      throw new Error("blocked");
    });
    expect(() => setExpensesFilterSettings({ search: "a" })).not.toThrow();
    vi.restoreAllMocks();
    expect(getExpensesFilterSettings().search).toBe("");
  });
});
