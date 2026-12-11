import { describe, expect, it } from "vitest";
import type { PayPeriodStateDto, TransactionRowDto } from "@budget/shared";
import { ApiError, type ApiRequestBody, type CallApi } from "../api/client.ts";
import { MemoryKeyValueStore } from "../crypto/kv-store.ts";
import { flush, makeRow, makeState } from "../test/fixtures.ts";
import { SyncEngine } from "./engine.ts";
import { liveEnvelopes } from "./envelopes.ts";

const SHEET = "3/3/26 - 3/16/26";
const REMAIN = 3;
const CUMUL = 4;

function newEngine(handler: (req: ApiRequestBody) => unknown) {
  const callApi = (async (req: ApiRequestBody) => ({
    data: await handler(req),
    warnings: [],
  })) as CallApi;
  return new SyncEngine({
    callApi,
    store: new MemoryKeyValueStore(),
    retryDelaysMs: [],
    now: () => 1000,
  });
}

const rows = () => [
  makeRow(0, { name: "Aldi", envelope: "Groceries" }),
  makeRow(1, { name: "Shell", cost: 30 }),
];

/** Live Remain and Remain Cumul of an envelope. */
function live(engine: SyncEngine, name: string) {
  const snap = engine.getSnapshot();
  const e = liveEnvelopes(snap.states[SHEET], snap.queue)!.find(
    (x) => x.name === name,
  )!;
  return [e.values[REMAIN], e.values[CUMUL]];
}

describe("live envelope balances through the sync engine", () => {
  it("updates while the change is in flight and stays right after a row-only reply", async () => {
    let release: (r: TransactionRowDto) => void = () => {};
    const engine = newEngine((req) =>
      req.action === "getState"
        ? makeState(rows())
        : new Promise<TransactionRowDto>((r) => (release = r)),
    );
    await engine.init();
    expect(live(engine, "Gas")).toEqual([-30, -30]);
    const row = engine.getSnapshot().states[SHEET].transactions[1]!;
    engine.enqueueUpdate(SHEET, row, { envelope: "Gas" });
    await flush();
    // In flight: Gas already pays for Shell's $30
    expect(live(engine, "Gas")).toEqual([-60, -60]);
    // The server answers with the row only (no fresh envelope table)
    release({ ...row, envelope: "Gas", fingerprint: "newfp001" });
    await engine.flush();
    await flush();
    expect(engine.getSnapshot().queue).toHaveLength(0);
    // Counted once: not reverted to the old table, not doubled
    expect(live(engine, "Gas")).toEqual([-60, -60]);
  });

  it("takes the server's table as is when a full state comes back (no double counting)", async () => {
    const fresh = (): PayPeriodStateDto => {
      const s = makeState([
        rows()[0],
        makeRow(1, { name: "Shell", cost: 30, envelope: "Gas" }),
      ]);
      s.envelopes = s.envelopes!.map((e) =>
        e.name === "Gas"
          ? {
              ...e,
              values: e.values.map((v, i) =>
                i === REMAIN || i === CUMUL ? -60 : v,
              ),
            }
          : e,
      );
      return s;
    };
    let release: (s: PayPeriodStateDto) => void = () => {};
    const engine = newEngine((req) =>
      req.action === "getState"
        ? makeState(rows())
        : new Promise<PayPeriodStateDto>((r) => (release = r)),
    );
    await engine.init();
    const row = engine.getSnapshot().states[SHEET].transactions[1]!;
    engine.enqueueUpdate(SHEET, row, { envelope: "Gas" });
    await flush();
    release(fresh());
    await engine.flush();
    await flush();
    expect(live(engine, "Gas")).toEqual([-60, -60]);
  });

  it("shows the remote row's envelope after a conflict", async () => {
    const remote = makeRow(1, {
      name: "Shell",
      cost: 30,
      envelope: "Groceries",
      fingerprint: "remote01",
    });
    const engine = newEngine((req) => {
      if (req.action === "getState") return makeState(rows());
      throw new ApiError("conflict", "row changed", remote);
    });
    await engine.init();
    const row = engine.getSnapshot().states[SHEET].transactions[1]!;
    engine.enqueueUpdate(SHEET, row, { envelope: "Gas" });
    await engine.flush();
    expect(engine.getSnapshot().conflicts).toHaveLength(1);
    // The sheet now has Shell in Groceries: the cached table follows the remote row
    expect(live(engine, "Groceries")).toEqual([250, 250]);
    expect(live(engine, "Gas")).toEqual([-30, -30]);
  });

  it("keeps the table in step with a split group save that returns only the group's rows", async () => {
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
    let release: (r: unknown) => void = () => {};
    const engine = newEngine((req) =>
      req.action === "getState"
        ? makeState([parent, child])
        : new Promise((r) => (release = r)),
    );
    await engine.init();
    const [p, c] = engine.getSnapshot().states[SHEET].transactions;
    engine.enqueueGroupUpdate(SHEET, [p!, c!], {
      rowChanges: [undefined, { costExpression: "25" }],
    });
    await flush();
    expect(live(engine, "Gas")).toEqual([-35, -35]);
    expect(live(engine, "Groceries")).toEqual([285, 285]);
    release({
      rows: [
        { ...parent, cost: 25, fingerprint: "p2" },
        { ...child, cost: 25, fingerprint: "c2" },
      ],
    });
    await engine.flush();
    await flush();
    expect(engine.getSnapshot().queue).toHaveLength(0);
    expect(live(engine, "Gas")).toEqual([-35, -35]);
    expect(live(engine, "Groceries")).toEqual([285, 285]);
  });
});
