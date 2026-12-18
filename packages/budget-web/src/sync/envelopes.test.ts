import { describe, expect, it } from "vitest";
import type { EnvelopeRowDto, PayPeriodStateDto } from "@budget/shared";
import { makeRow, makeState } from "../test/fixtures.ts";
import { liveEnvelopes } from "./envelopes.ts";
import type {
  AddMutation,
  DeleteMutation,
  GroupMutation,
  QueuedMutation,
  SplitMutation,
  UpdateMutation,
} from "./types.ts";

const SHEET = "3/3/26 - 3/16/26";
/** display/values indexes: Spent 2, Remain 3, Remain Cumul 4, Spent YTD 6 */
const SPENT = 2;
const REMAIN = 3;
const CUMUL = 4;
const SPENT_YTD = 6;

const env = (envelopes: EnvelopeRowDto[] | null, name: string) =>
  envelopes!.find((e) => e.name === name)!;

/** Groceries and Gas with a Spent YTD value too. */
function state(rows = [makeRow(0, { name: "Aldi", envelope: "Groceries" })]) {
  const s = makeState(rows);
  s.envelopes = s.envelopes!.map((e) => ({
    ...e,
    display: e.display.map((d, i) => (i === SPENT_YTD ? "$1,000.00" : d)),
    values: e.values.map((v, i) => (i === SPENT_YTD ? 1000 : v)),
  }));
  return s;
}

const base = (s: PayPeriodStateDto, rowIndex = 0) => {
  const row = s.transactions[rowIndex]!;
  return {
    sheetName: SHEET,
    rowIndex,
    baseFingerprint: row.fingerprint,
    baseRow: row,
    createdAt: 0,
  };
};

const update = (
  s: PayPeriodStateDto,
  changes: UpdateMutation["payload"]["changes"],
  rowIndex = 0,
): UpdateMutation => ({
  id: `u${rowIndex}`,
  ...base(s, rowIndex),
  action: "updateTransaction",
  payload: { changes },
});

describe("liveEnvelopes", () => {
  it("returns the server's envelopes unchanged when nothing is queued", () => {
    const s = state();
    expect(liveEnvelopes(s, [])).toBe(s.envelopes);
    expect(liveEnvelopes(undefined, [])).toBeNull();
    expect(liveEnvelopes({ ...s, envelopes: null }, [])).toBeNull();
  });

  it("moves a row's cost between envelopes when its envelope changes", () => {
    const s = state();
    const live = liveEnvelopes(s, [update(s, { envelope: "Gas" })]);
    const groceries = env(live, "Groceries");
    expect(groceries.values[SPENT]).toBe(110);
    expect(groceries.values[REMAIN]).toBe(290);
    expect(groceries.values[CUMUL]).toBe(290);
    expect(groceries.values[SPENT_YTD]).toBe(990);
    expect(groceries.display[REMAIN]).toBe("$290.00");
    expect(groceries.display[CUMUL]).toBe("$290.00");
    const gas = env(live, "Gas");
    expect(gas.values[SPENT]).toBe(140);
    expect(gas.values[REMAIN]).toBe(-40);
    expect(gas.display[REMAIN]).toBe("-$40.00");
    expect(gas.values[CUMUL]).toBe(-40);
    // Columns that do not follow spending keep the server's values
    expect(gas.display[0]).toBe("$0");
    expect(gas.values[1]).toBe(100);
  });

  it("uses the evaluated value of a math cost", () => {
    const s = state();
    const live = liveEnvelopes(s, [
      update(s, { costExpression: "2*7.5+0.25" }),
    ]);
    // 10 -> 15.25
    expect(env(live, "Groceries").values[REMAIN]).toBe(274.75);
    expect(env(live, "Groceries").display[REMAIN]).toBe("$274.75");
  });

  it("treats income (a negative cost) as negative spending", () => {
    const s = state([makeRow(0, { name: "Refund", cost: -6.5 })]);
    const live = liveEnvelopes(s, [update(s, { envelope: "Groceries" })]);
    expect(env(live, "Groceries").values[SPENT]).toBe(113.5);
    expect(env(live, "Groceries").values[REMAIN]).toBe(286.5);
    expect(env(live, "Groceries").values[CUMUL]).toBe(286.5);
  });

  it("counts queued new rows and removes queued deletes", () => {
    const s = state();
    const add: AddMutation = {
      id: "a",
      sheetName: SHEET,
      createdAt: 0,
      action: "addTransaction",
      payload: {
        requestId: "req-00000001",
        fields: {
          date: "2026-03-06",
          name: "Fuel",
          costExpression: "40",
          envelope: "Gas",
        },
      },
    };
    const del: DeleteMutation = {
      id: "d",
      ...base(s),
      action: "deleteTransaction",
      payload: { rows: [{ ...base(s) }] },
    };
    const live = liveEnvelopes(s, [add, del]);
    expect(env(live, "Gas").values[REMAIN]).toBe(-70);
    expect(env(live, "Groceries").values[REMAIN]).toBe(290);
  });

  it("moves a split item's share to its envelope (the parent keeps the rest)", () => {
    const s = state([
      makeRow(0, { name: "Target", cost: 50, envelope: "Groceries" }),
    ]);
    const split: SplitMutation = {
      id: "s",
      ...base(s),
      action: "splitTransaction",
      payload: {
        splits: [
          {
            itemNote: "fuel",
            expression: "20",
            preTax: false,
            envelope: "Gas",
          },
        ],
      },
    };
    const live = liveEnvelopes(s, [split]);
    expect(env(live, "Groceries").values[REMAIN]).toBe(300);
    expect(env(live, "Gas").values[REMAIN]).toBe(-50);
  });

  it("follows a split group save: a child's cost change moves the parent's remainder", () => {
    // The parent's cost is a formula with cell references (=50-R[1]C[0]); its value comes from the sheet
    const parent = makeRow(0, {
      name: "Target | ",
      cost: 30,
      costFormula: "=50-C6",
      envelope: "Groceries",
      splitGroupId: "0",
    });
    const child = makeRow(1, {
      name: "Target | fuel",
      cost: 20,
      envelope: "Gas",
      splitGroupId: "0",
    });
    const s = state([parent, child]);
    const group: GroupMutation = {
      id: "g",
      ...base(s),
      action: "updateSplitGroup",
      payload: {
        rows: [
          { ...base(s, 0) },
          { ...base(s, 1), changes: { costExpression: "25" } },
        ],
      },
    };
    const live = liveEnvelopes(s, [group]);
    // The child went up by 5 (Gas), so the parent's remainder went down by 5 (Groceries)
    expect(env(live, "Gas").values[REMAIN]).toBe(-35);
    expect(env(live, "Groceries").values[REMAIN]).toBe(285);
  });

  it("ignores rows of other sheets and envelopes the table does not list", () => {
    const s = state();
    const other: QueuedMutation = {
      ...update(s, { envelope: "Gas" }),
      sheetName: "2/17/26 - 3/2/26",
    };
    expect(liveEnvelopes(s, [other])).toBe(s.envelopes);
    const live = liveEnvelopes(s, [update(s, { envelope: "Unknown" })]);
    expect(env(live, "Groceries").values[REMAIN]).toBe(290);
  });
});
