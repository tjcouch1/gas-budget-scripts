import { beforeEach, describe, expect, it, vi } from "vitest";
import { render, screen, waitFor, within } from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import type { ImportedRowDto, PayPeriodStateDto } from "@budget/shared";
import { App } from "./App.tsx";
import { MemoryKeyValueStore } from "./crypto/kv-store.ts";
import { createServices } from "./services.ts";
import { makeRow, makeState } from "./test/fixtures.ts";

const URL = "https://script.google.com/macros/s/TEST/exec";
const SHEET = "3/3/26 - 3/16/26";
const OLDER = "2/17/26 - 3/2/26";

beforeEach(() => localStorage.clear());

interface Sent {
  action: string;
  [k: string]: unknown;
}

const current = (): PayPeriodStateDto =>
  makeState([
    makeRow(0, { name: "Aldi", envelope: "Groceries" }),
    makeRow(1, { name: "Shop" }),
  ]);
const older = (): PayPeriodStateDto =>
  makeState(
    [
      makeRow(0, { name: "Old one", envelope: "Gas" }),
      makeRow(1, { name: "Old two", envelope: "Gas" }),
      makeRow(2, { name: "Older shop", date: "2026-02-20", envelope: "Gas" }),
    ],
    { sheetName: OLDER },
  );
const refOf = (state: PayPeriodStateDto, rowIndex: number): ImportedRowDto => {
  const row = state.transactions[rowIndex]!;
  return {
    sheetName: state.sheetName,
    rowIndex,
    fingerprint: row.fingerprint,
    date: row.date,
    name: row.name,
  };
};

async function setup(cacheStore = new MemoryKeyValueStore()) {
  const sent: Sent[] = [];
  const respond = (req: Sent) => {
    if (req.action === "getState")
      return req.sheetName === OLDER ? older() : current();
    if (req.action === "syncReceipts")
      return {
        receiptInfosAdded: 2,
        numErrors: 0,
        errors: [],
        importedRows: [refOf(current(), 1), refOf(older(), 2)],
        state: current(),
      };
    if (req.action === "getAllTransactions")
      return {
        taxMultiplier: 1.0825,
        sheets: [
          {
            name: OLDER,
            startDate: "2026-02-17",
            endDate: "2026-03-02",
            isGap: false,
            transactions: older().transactions,
            envelopeOptions: ["Groceries", "Gas"],
            paidWithOptions: ["Credit"],
          },
        ],
      };
    throw new Error(`unexpected ${req.action}`);
  };
  const fetchImpl = vi.fn((_url: string, init: RequestInit) => {
    const req = JSON.parse(init.body as string) as Sent;
    sent.push(req);
    return Promise.resolve({
      text: () =>
        Promise.resolve(JSON.stringify({ ok: true, data: respond(req) })),
    } as Response);
  });
  const services = createServices({
    vaultStore: new MemoryKeyValueStore(),
    cacheStore,
    fetchImpl: fetchImpl as unknown as typeof fetch,
  });
  await services.vault.save({ gasWebAppUrl: URL, apiKey: "KEY" });
  render(<App services={services} />);
  return { sent, user: userEvent.setup(), cacheStore };
}

/** The named row once its pay period loaded (until then a placeholder shows the name) */
const findRow = (container: HTMLElement, name: string) =>
  waitFor(() => {
    const row = within(container)
      .getByText(name)
      .closest<HTMLElement>("[data-row-key]");
    if (!row) throw new Error(`${name} is still loading`);
    return row;
  });

describe("the import notice and its rows", () => {
  it("opens the imported rows from the notice, which stays until dismissed", async () => {
    const { user } = await setup();
    await screen.findByText("Shop");
    await user.click(screen.getByRole("button", { name: "Sync receipts" }));
    await user.click(
      await screen.findByRole("button", { name: "Imported 2 receipts." }),
    );
    const dialog = screen.getByRole("dialog", { name: "Imported receipts" });
    expect(within(dialog).getByText("Shop")).toBeInTheDocument();
    expect(await within(dialog).findByText("Older shop")).toBeInTheDocument();
    // Clicking did not close the notice
    expect(
      screen.getByRole("button", { name: "Imported 2 receipts." }),
    ).toBeInTheDocument();
    await user.click(within(dialog).getByRole("button", { name: "Close" }));
    await user.click(
      screen.getByRole("button", { name: "Dismiss import notice" }),
    );
    expect(
      screen.queryByRole("button", { name: "Imported 2 receipts." }),
    ).toBeNull();
  });

  it("is shown again after a reload (kept in the app's local store)", async () => {
    const store = new MemoryKeyValueStore();
    await store.set("engine", {
      currentSheet: SHEET,
      states: { [SHEET]: current() },
      queue: [],
      conflicts: [],
      importNotice: {
        kind: "info",
        message: "Imported 1 receipt.",
        rows: [refOf(current(), 1)],
      },
    });
    await setup(store);
    expect(
      await screen.findByRole("button", { name: "Imported 1 receipt." }),
    ).toBeInTheDocument();
  });

  it("Show in All switches to the row's pay period, the All filter, and highlights the row", async () => {
    const { user, sent } = await setup();
    await screen.findByText("Shop");
    await user.click(screen.getByRole("button", { name: "Sync receipts" }));
    await user.click(
      await screen.findByRole("button", { name: "Imported 2 receipts." }),
    );
    const dialog = screen.getByRole("dialog", { name: "Imported receipts" });
    const olderRow = await findRow(dialog, "Older shop");
    await user.click(
      within(olderRow).getByRole("button", { name: "Show in All" }),
    );
    expect(
      screen.queryByRole("dialog", { name: "Imported receipts" }),
    ).toBeNull();
    await waitFor(() =>
      expect(screen.getByRole("combobox", { name: "Pay period" })).toHaveValue(
        OLDER,
      ),
    );
    await waitFor(() =>
      expect(
        sent.some((s) => s.action === "getState" && s.sheetName === OLDER),
      ).toBe(true),
    );
    expect(screen.getByRole("tab", { name: /^All/ })).toHaveAttribute(
      "aria-selected",
      "true",
    );
    await waitFor(() =>
      expect(
        screen.getByText("Older shop").closest("[data-row-key]"),
      ).toHaveClass("ring-2"),
    );
  });

  async function showOlderInAll() {
    localStorage.setItem(
      "budget.expensesFilter",
      JSON.stringify({ details: "missing:date" }),
    );
    const context = await setup();
    const { user } = context;
    await user.click(
      await screen.findByRole("button", { name: "Sync receipts" }),
    );
    await user.click(
      await screen.findByRole("button", { name: "Imported 2 receipts." }),
    );
    const dialog = screen.getByRole("dialog", { name: "Imported receipts" });
    const olderRow = await findRow(dialog, "Older shop");
    await user.click(
      within(olderRow).getByRole("button", { name: "Show in All" }),
    );
    await screen.findByText("Older shop");
    return context;
  }

  const filterButton = () =>
    screen.getByRole("button", { name: /^Filter & sort/ });

  it("Show in All from the notice clears the filters", async () => {
    window.location.hash = "#/expenses";
    await showOlderInAll();
    expect(filterButton()).not.toHaveAccessibleName(/active/);
  });

  it("a handled Show in All does not reset the filters when returning to Expenses", async () => {
    window.location.hash = "#/expenses";
    const { user } = await showOlderInAll();
    await user.click(filterButton());
    await user.click(screen.getByRole("checkbox", { name: "Gas" }));
    await user.click(screen.getByRole("button", { name: "Done" }));
    await user.click(screen.getByRole("button", { name: "Envelopes" }));
    await user.click(screen.getByRole("button", { name: "Expenses" }));
    expect(filterButton()).toHaveAccessibleName(/1 filter active$/);
    await user.click(filterButton());
    expect(screen.getByRole("checkbox", { name: "Gas" })).toBeChecked();
  });
});
