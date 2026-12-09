import { describe, expect, it } from "vitest";
import { makeRow, makeState } from "../test/fixtures.ts";
import {
  FILTERS,
  groupRows,
  isIncomplete,
  matchesFilter,
  missingFields,
  isSplitChild,
  isSplitParent,
  orderEnvelopeOptions,
  stateRows,
  type ViewRow,
} from "./rows.ts";

const rows = stateRows(
  makeState([
    makeRow(0, { name: "Aldi", envelope: "Groceries" }),
    makeRow(1, { name: "Target | milk", splitGroupId: "g1" }),
    makeRow(2, { name: "Target | toy", splitGroupId: "g1", envelope: "Gas" }),
    makeRow(3, { name: "Shell", taxDeductible: "Yes", envelope: "Gas" }),
    makeRow(4, { name: "Broken", isError: true, envelope: "Gas" }),
  ]),
);

describe("groupRows", () => {
  it("nests split groups and keeps them whole when any member matches", () => {
    const groups = groupRows(rows, "incomplete", "");
    expect(groups.map((g) => g.rows.map((r) => r.name))).toEqual([
      ["Target | milk", "Target | toy"],
    ]);
  });
  it("filters issues", () => {
    expect(groupRows(rows, "issues", "").map((g) => g.rows[0].name)).toEqual([
      "Broken",
    ]);
  });
  it("issues also include any row with a note (not just receipt-note backgrounds)", () => {
    const noted = stateRows(
      makeState([
        makeRow(0, { name: "Plain" }),
        makeRow(1, { name: "Noted", note: "for Pat" }),
        makeRow(2, { name: "Blank note", note: "  " }),
        makeRow(3, { name: "Receipt", isNote: true }),
      ]),
    );
    expect(groupRows(noted, "issues", "").map((g) => g.rows[0].name)).toEqual([
      "Noted",
      "Receipt",
    ]);
  });
  it("searches name, envelope, paid with and date", () => {
    expect(groupRows(rows, "all", "aldi")).toHaveLength(1);
    expect(groupRows(rows, "all", "gas")).toHaveLength(3);
    expect(groupRows(rows, "all", "2026-03")).toHaveLength(4);
    expect(groupRows(rows, "all", "credit")).toHaveLength(4);
  });
});

describe("split helpers", () => {
  it("identifies split parents and children", () => {
    expect(isSplitParent(rows[1], rows)).toBe(true);
    expect(isSplitChild(rows[1], rows)).toBe(false);
    expect(isSplitChild(rows[2], rows)).toBe(true);
    expect(isSplitParent(rows[0], rows)).toBe(false);
  });
});

describe("orderEnvelopeOptions", () => {
  it("puts the most used envelopes first, keeping sheet order for ties", () => {
    const used = rows.map((r) => ({
      ...r,
      envelope: r.envelope === "Gas" ? "C" : "",
    }));
    expect(orderEnvelopeOptions(["A", "B", "C"], used)).toEqual([
      "C",
      "A",
      "B",
    ]);
  });
});

describe("groupRows keep predicate", () => {
  it("keeps rows that no longer match the filter while the predicate says so", () => {
    const aldi: ViewRow = { ...makeRow(0, { envelope: "Gas" }), key: "row:0" };
    const shell: ViewRow = { ...makeRow(1), key: "row:1" };
    expect(groupRows([aldi, shell], "incomplete", "").map((g) => g.id)).toEqual(
      ["r:row:1"],
    );
    expect(
      groupRows([aldi, shell], "incomplete", "", (r) => r.key === "row:0"),
    ).toHaveLength(2);
  });
});

describe("orderEnvelopeOptions recency", () => {
  it("puts recently chosen envelopes first, most recent first", () => {
    expect(orderEnvelopeOptions(["A", "B", "C"], [], ["C", "B"])).toEqual([
      "C",
      "B",
      "A",
    ]);
    // Unknown recents are ignored
    expect(orderEnvelopeOptions(["A", "B"], [], ["Z"])).toEqual(["A", "B"]);
  });
});

describe("incomplete rows", () => {
  const view = (over: Parameters<typeof makeRow>[1]): ViewRow => ({
    ...makeRow(0, over),
    key: "row:0",
  });

  it("labels the filter Incomplete", () => {
    expect(FILTERS.find((f) => f.id === "incomplete")?.label).toBe(
      "Incomplete",
    );
  });
  it("lists each missing field in display order", () => {
    expect(missingFields(view({ envelope: "Gas" }))).toEqual([]);
    expect(missingFields(view({}))).toEqual(["envelope"]);
    expect(
      missingFields(
        view({
          envelope: " ",
          name: "",
          date: "",
          paidWith: "",
          cost: null,
          costDisplay: "",
        }),
      ),
    ).toEqual(["envelope", "cost", "name", "date", "paidWith"]);
  });
  it("treats a zero cost as present", () => {
    expect(
      missingFields(view({ envelope: "Gas", cost: 0, costDisplay: "$0.00" })),
    ).toEqual([]);
  });
  it("is incomplete when any of envelope, cost, name, date, paid with is missing", () => {
    for (const over of [
      {},
      { envelope: "Gas", name: "" },
      { envelope: "Gas", date: "" },
      { envelope: "Gas", paidWith: "" },
      { envelope: "Gas", cost: null, costDisplay: "" },
    ])
      expect(matchesFilter(view(over), "incomplete")).toBe(true);
    expect(matchesFilter(view({ envelope: "Gas" }), "incomplete")).toBe(false);
  });
  it("does not treat a fully blank row as a transaction", () => {
    const blank = view({
      envelope: "",
      name: "",
      date: "",
      paidWith: "",
      cost: null,
      costDisplay: "",
    });
    expect(isIncomplete(blank)).toBe(false);
    expect(matchesFilter(blank, "incomplete")).toBe(false);
  });
});
