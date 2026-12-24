import { describe, expect, it } from "vitest";
import type { ImportedRowDto } from "@budget/shared";
import type { ApiRequestBody, CallApi } from "../api/client.ts";
import { MemoryKeyValueStore } from "../crypto/kv-store.ts";
import { makeRow, makeState } from "../test/fixtures.ts";
import { SyncEngine } from "./engine.ts";

const SHEET = "3/3/26 - 3/16/26";

function newEngine(
  handler: (req: ApiRequestBody) => unknown,
  store = new MemoryKeyValueStore(),
) {
  const callApi = (async (req: ApiRequestBody) => ({
    data: await handler(req),
    warnings: [],
  })) as CallApi;
  return new SyncEngine({
    callApi,
    store,
    retryDelaysMs: [],
    now: () => 1000,
  });
}

const imported = (): ImportedRowDto[] => {
  const row = makeRow(1, { name: "Shop" });
  return [
    {
      sheetName: SHEET,
      rowIndex: 1,
      fingerprint: row.fingerprint,
      date: row.date,
      name: row.name,
    },
  ];
};

const handler = (req: ApiRequestBody) =>
  req.action === "syncReceipts"
    ? {
        receiptInfosAdded: 1,
        numErrors: 0,
        errors: [],
        importedRows: imported(),
        state: makeState([makeRow(0), makeRow(1, { name: "Shop" })]),
      }
    : makeState([makeRow(0)]);

describe("the import notice", () => {
  it("keeps the imported rows with the message, apart from other notices", async () => {
    const engine = newEngine(handler);
    await engine.init();
    await engine.syncReceipts();
    const snap = engine.getSnapshot();
    expect(snap.importNotice).toEqual({
      kind: "info",
      message: "Imported 1 receipt.",
      rows: imported(),
    });
    // Shown once: as the import notice, not also as a plain notice
    expect(snap.notice).toBeNull();
  });

  it("survives a reload until it is dismissed", async () => {
    const store = new MemoryKeyValueStore();
    const engine = newEngine(handler, store);
    await engine.init();
    await engine.syncReceipts();
    await new Promise((r) => setTimeout(r, 0));

    const reloaded = newEngine(handler, store);
    await reloaded.init();
    expect(reloaded.getSnapshot().importNotice?.rows).toEqual(imported());

    reloaded.dismissImportNotice();
    expect(reloaded.getSnapshot().importNotice).toBeNull();
    await new Promise((r) => setTimeout(r, 0));
    const again = newEngine(handler, store);
    await again.init();
    expect(again.getSnapshot().importNotice).toBeNull();
  });

  it("is not replaced by a later plain notice, and clearing local data removes it", async () => {
    const engine = newEngine(handler);
    await engine.init();
    await engine.syncReceipts();
    engine.dismissNotice();
    expect(engine.getSnapshot().importNotice).not.toBeNull();
    await engine.clearLocalData();
    expect(engine.getSnapshot().importNotice).toBeNull();
  });

  it("keeps the plain notice when the server does not list imported rows", async () => {
    const engine = newEngine((req) =>
      req.action === "syncReceipts"
        ? {
            receiptInfosAdded: 0,
            numErrors: 0,
            errors: [],
            importedRows: [],
            state: makeState([makeRow(0)]),
          }
        : makeState([makeRow(0)]),
    );
    await engine.init();
    await engine.syncReceipts();
    expect(engine.getSnapshot().importNotice).toBeNull();
    expect(engine.getSnapshot().notice?.message).toBe("Imported 0 receipts.");
  });
});

describe("importing while an earlier request is still pending", () => {
  it("shows the importing state at once, then imports after the earlier request finishes", async () => {
    let releaseState!: () => void;
    const gate = new Promise<void>((resolve) => (releaseState = resolve));
    const sent: string[] = [];
    const engine = newEngine(async (req) => {
      sent.push(req.action);
      if (req.action === "getState") await gate;
      return handler(req);
    });
    const refreshing = engine.refresh(SHEET);
    const importing = engine.syncReceipts();
    // Nothing has been awaited: the state is already set
    expect(engine.getSnapshot().syncingReceipts).toBe(true);
    expect(sent).not.toContain("syncReceipts");
    releaseState();
    await Promise.all([refreshing, importing]);
    expect(sent).toEqual(["getState", "syncReceipts"]);
    expect(engine.getSnapshot().syncingReceipts).toBe(false);
  });
});
