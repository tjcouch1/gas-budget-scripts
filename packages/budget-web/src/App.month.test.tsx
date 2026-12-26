import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { render, screen, waitFor, within } from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import type { SheetTransactionsDto, TransactionRowDto } from "@budget/shared";
import { App } from "./App.tsx";
import { MemoryKeyValueStore } from "./crypto/kv-store.ts";
import { createServices } from "./services.ts";
import { makeRow, makeState } from "./test/fixtures.ts";

beforeEach(() => {
  localStorage.setItem("budget.inlineEnvelopeChips", "0");
  window.location.hash = "#/expenses";
  vi.useFakeTimers({ toFake: ["Date"] });
  vi.setSystemTime(new Date(2026, 3, 10, 12));
});
afterEach(() => vi.useRealTimers());

const sheet = (
  startDate: string,
  endDate: string,
  rows: [string, string][],
): SheetTransactionsDto => ({
  name: `${startDate} to ${endDate}`,
  startDate,
  endDate,
  isGap: false,
  transactions: rows.map(([name, date], i): TransactionRowDto =>
    makeRow(i, { name, date }),
  ),
  envelopeOptions: ["Groceries"],
  paidWithOptions: null,
});

const SHEETS = [
  sheet("2026-04-24", "2026-05-07", [["Late April", "2026-04-30"]]),
  sheet("2026-03-27", "2026-04-23", [
    ["April first", "2026-04-01"],
    ["March last", "2026-03-31"],
    ["Undated", ""],
  ]),
  sheet("2026-02-27", "2026-03-26", [["March first", "2026-03-01"]]),
  sheet("2026-01-30", "2026-02-26", [["February", "2026-02-10"]]),
];

async function setup() {
  const requested: string[][] = [];
  const state = makeState([makeRow(0, { name: "Current" })], {
    sheets: SHEETS.map(({ name, startDate, endDate, isGap }) => ({
      name,
      startDate,
      endDate,
      isGap,
    })),
    sheetName: SHEETS[1].name,
  });
  const services = createServices({
    vaultStore: new MemoryKeyValueStore(),
    cacheStore: new MemoryKeyValueStore(),
    fetchImpl: vi.fn((_url: string, init: RequestInit) => {
      const req = JSON.parse(init.body as string) as {
        action: string;
        sheetNames?: string[];
      };
      let data: unknown = state;
      if (req.action === "getAllTransactions") {
        requested.push(req.sheetNames ?? []);
        data = {
          taxMultiplier: 1.0825,
          sheets: SHEETS.filter((s) => req.sheetNames?.includes(s.name)),
        };
      }
      return Promise.resolve({
        text: () => Promise.resolve(JSON.stringify({ ok: true, data })),
      });
    }) as unknown as typeof fetch,
  });
  await services.vault.save({
    gasWebAppUrl: "https://script.google.com/macros/s/TEST/exec",
    apiKey: "KEY",
  });
  render(<App services={services} />);
  await screen.findByRole("button", { name: /Current/ });
  const user = userEvent.setup();
  const choose = async (label: string) => {
    await user.selectOptions(screen.getByLabelText("Pay period"), label);
    await user.click(screen.getByRole("tab", { name: /^All/ }));
  };
  return { user, choose, requested };
}

const names = () =>
  [...document.querySelectorAll("[data-row-key] .font-medium.truncate")].map(
    (e) => e.textContent,
  );
const note = () => screen.queryByTestId("undated-note");

describe("This calendar month", () => {
  it("loads the overlapping sheets and lists only rows dated in the month", async () => {
    const { choose, requested } = await setup();
    await choose("This calendar month");
    await waitFor(() => expect(names()).toEqual(["Late April", "April first"]));
    expect(requested.flat()).toEqual([SHEETS[0].name, SHEETS[1].name]);
    expect(note()).toHaveTextContent("1 transaction without a date is hidden.");
    expect(screen.getByRole("tab", { name: /^All/ })).toHaveTextContent("2");
  });

  it("behaves like the other ranges: no arrows, no New expense, Show in All stays in the month", async () => {
    const { user, choose } = await setup();
    await choose("This calendar month");
    await screen.findByRole("button", { name: /April first/ });
    expect(
      screen.queryByRole("button", { name: "Newer pay period" }),
    ).toBeNull();
    expect(screen.queryByRole("button", { name: "New expense" })).toBeNull();
    await user.click(screen.getByRole("tab", { name: /^Incomplete/ }));
    const row = screen
      .getByText("April first")
      .closest<HTMLElement>("[data-row-key]")!;
    await user.click(within(row).getByRole("button", { name: "Show in All" }));
    expect(screen.getByLabelText("Pay period")).toHaveDisplayValue(
      "This calendar month",
    );
    expect(names()).toEqual(["Late April", "April first"]);
  });
});

describe("Last calendar month", () => {
  it("shows last month across sheets, without a note when every row is dated", async () => {
    vi.setSystemTime(new Date(2026, 2, 15));
    const { choose } = await setup();
    await choose("Last calendar month");
    await waitFor(() => expect(names()).toEqual(["February"]));
    expect(note()).toBeNull();
  });

  it("follows the current date while selected", async () => {
    const { user, choose } = await setup();
    await choose("Last calendar month");
    await waitFor(() => expect(names()).toEqual(["March last", "March first"]));
    vi.setSystemTime(new Date(2026, 4, 2));
    await user.click(screen.getByRole("tab", { name: /^Incomplete/ }));
    await user.click(screen.getByRole("button", { name: "Sync now" }));
    await waitFor(() => expect(names()).toEqual(["Late April", "April first"]));
  });

  it("says so when no pay period overlaps the month", async () => {
    vi.setSystemTime(new Date(2027, 5, 10));
    const { choose } = await setup();
    await choose("This calendar month");
    expect(
      screen.getByText("No pay periods in this range."),
    ).toBeInTheDocument();
  });
});
