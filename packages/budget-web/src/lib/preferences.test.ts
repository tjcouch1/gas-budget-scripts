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
      sort: "date-desc",
      envelopes: [],
      missing: [],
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
      sort: "date-desc",
      envelopes: [],
      missing: [],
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
      sort: "date-desc",
      envelopes: [],
      missing: [],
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

describe("expenses sort preference", () => {
  beforeEach(() => localStorage.clear());

  it("defaults to date, newest first, also for old stored values without a sort", async () => {
    const { getExpensesFilterSettings, EXPENSES_FILTER_KEY } =
      await import("./preferences.ts");
    expect(getExpensesFilterSettings().sort).toBe("date-desc");
    localStorage.setItem(
      EXPENSES_FILTER_KEY,
      JSON.stringify({ v: 1, filter: "all", search: "x" }),
    );
    expect(getExpensesFilterSettings()).toEqual({
      filter: "all",
      search: "x",
      sort: "date-desc",
      envelopes: [],
      missing: [],
    });
  });
  it("round-trips a sort and ignores an unknown one", async () => {
    const {
      getExpensesFilterSettings,
      setExpensesFilterSettings,
      EXPENSES_FILTER_KEY,
    } = await import("./preferences.ts");
    setExpensesFilterSettings({ sort: "cost-desc" });
    expect(getExpensesFilterSettings().sort).toBe("cost-desc");
    localStorage.setItem(
      EXPENSES_FILTER_KEY,
      JSON.stringify({ sort: "bogus" }),
    );
    expect(getExpensesFilterSettings().sort).toBe("date-desc");
  });
  it("keeps a stored Sheet order choice", async () => {
    const {
      getExpensesFilterSettings,
      setExpensesFilterSettings,
      EXPENSES_FILTER_KEY,
    } = await import("./preferences.ts");
    setExpensesFilterSettings({ sort: "sheet" });
    expect(getExpensesFilterSettings().sort).toBe("sheet");
    expect(JSON.parse(localStorage.getItem(EXPENSES_FILTER_KEY)!).sort).toBe(
      "sheet",
    );
  });
});

describe("recent envelopes per name", () => {
  beforeEach(() => localStorage.clear());

  it("normalizes the name to the part before ' | ', trimmed and lower-case", async () => {
    const { envelopeNameKey } = await import("./preferences.ts");
    expect(envelopeNameKey("Walmart")).toBe("walmart");
    expect(envelopeNameKey("  WALMART | groceries ")).toBe("walmart");
    expect(envelopeNameKey("")).toBe("");
  });

  it("records under the name key and globally; names with a shared key share recents", async () => {
    const {
      recordRecentEnvelope,
      getRecentEnvelopes,
      getRecentEnvelopesForName,
    } = await import("./preferences.ts");
    recordRecentEnvelope("Groceries", "Walmart");
    recordRecentEnvelope("Gas", "Shell");
    recordRecentEnvelope("Household", "walmart | soap");
    expect(getRecentEnvelopesForName("Walmart | groceries")).toEqual([
      "Household",
      "Groceries",
    ]);
    expect(getRecentEnvelopesForName("Shell")).toEqual(["Gas"]);
    expect(getRecentEnvelopesForName("Unknown")).toEqual([]);
    expect(getRecentEnvelopes()).toEqual(["Household", "Gas", "Groceries"]);
  });

  it("records only globally without a name, and keeps the existing global data", async () => {
    localStorage.setItem("budget.recentEnvelopes", JSON.stringify(["Old"]));
    const {
      recordRecentEnvelope,
      getRecentEnvelopes,
      getRecentEnvelopesForName,
    } = await import("./preferences.ts");
    recordRecentEnvelope("Gas");
    expect(getRecentEnvelopes()).toEqual(["Gas", "Old"]);
    expect(getRecentEnvelopesForName("")).toEqual([]);
  });

  it("keeps only the 200 most recent names", async () => {
    const { recordRecentEnvelope, getRecentEnvelopesForName } =
      await import("./preferences.ts");
    for (let i = 0; i < 205; i++) recordRecentEnvelope("Gas", `Store ${i}`);
    expect(getRecentEnvelopesForName("Store 0")).toEqual([]);
    expect(getRecentEnvelopesForName("Store 4")).toEqual([]);
    expect(getRecentEnvelopesForName("Store 5")).toEqual(["Gas"]);
    expect(getRecentEnvelopesForName("Store 204")).toEqual(["Gas"]);
  });

  it("ignores corrupt storage", async () => {
    localStorage.setItem("budget.recentEnvelopesByName", "{oops");
    const { getRecentEnvelopesForName, recordRecentEnvelope } =
      await import("./preferences.ts");
    expect(getRecentEnvelopesForName("a")).toEqual([]);
    recordRecentEnvelope("Gas", "a");
    expect(getRecentEnvelopesForName("a")).toEqual(["Gas"]);
  });
});
