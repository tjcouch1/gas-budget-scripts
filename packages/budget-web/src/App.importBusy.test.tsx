import { beforeEach, describe, expect, it, vi } from "vitest";
import { render, screen, waitFor } from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import { App } from "./App.tsx";
import { MemoryKeyValueStore } from "./crypto/kv-store.ts";
import { createServices } from "./services.ts";
import { makeRow, makeState } from "./test/fixtures.ts";

const SHEET = "3/3/26 - 3/16/26";
beforeEach(() => localStorage.clear());

describe("Import receipts button", () => {
  it("shows Importing… immediately even while the startup sync is still pending", async () => {
    const state = makeState([makeRow(0, { name: "Aldi" })]);
    const cacheStore = new MemoryKeyValueStore();
    await cacheStore.set("engine", {
      currentSheet: SHEET,
      states: { [SHEET]: state },
      queue: [],
      conflicts: [],
    });
    let release!: () => void;
    const gate = new Promise<void>((resolve) => (release = resolve));
    const sent: string[] = [];
    const fetchImpl = vi.fn(async (_url: string, init: RequestInit) => {
      const req = JSON.parse(init.body as string) as { action: string };
      sent.push(req.action);
      if (req.action === "getState") await gate;
      const data =
        req.action === "syncReceipts"
          ? {
              receiptInfosAdded: 0,
              numErrors: 0,
              errors: [],
              importedRows: [],
              state,
            }
          : state;
      return {
        text: () => Promise.resolve(JSON.stringify({ ok: true, data })),
      } as Response;
    });
    const services = createServices({
      vaultStore: new MemoryKeyValueStore(),
      cacheStore,
      fetchImpl: fetchImpl as unknown as typeof fetch,
    });
    await services.vault.save({
      gasWebAppUrl: "https://script.google.com/macros/s/TEST/exec",
      apiKey: "KEY",
    });
    render(<App services={services} />);
    await screen.findByText("Aldi");
    await waitFor(() => expect(sent).toContain("getState"));
    const button = screen.getByRole("button", { name: "Sync receipts" });
    await userEvent.setup().click(button);
    // The startup request has not finished, yet the button already says so
    expect(button).toHaveTextContent("Importing…");
    expect(button).toBeDisabled();
    expect(sent).not.toContain("syncReceipts");
    release();
    await waitFor(() => expect(sent).toContain("syncReceipts"));
    await waitFor(() => expect(button).toHaveTextContent("Import receipts"));
  });
});
