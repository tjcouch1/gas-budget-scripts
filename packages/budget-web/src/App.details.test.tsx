import { beforeEach, describe, expect, it, vi } from "vitest";
import { render, screen, within } from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import type { TransactionRowDto } from "@budget/shared";
import { App } from "./App.tsx";
import { MemoryKeyValueStore } from "./crypto/kv-store.ts";
import { createServices } from "./services.ts";
import { makeRow, makeState } from "./test/fixtures.ts";

beforeEach(() => {
  localStorage.setItem("budget.inlineEnvelopeChips", "0");
  window.location.hash = "#/expenses";
});

const ROWS: TransactionRowDto[] = [
  makeRow(0, { name: "Aldi" }),
  makeRow(1, { name: "Shell", envelope: "Gas" }),
  makeRow(2, { name: "", envelope: "Groceries" }),
  makeRow(3, { name: "Lidl", envelope: "Groceries", paidWith: "" }),
];

async function setup(rows = ROWS, waitFor: RegExp | null = /Aldi/) {
  const state = makeState(rows, {
    envelopeOptions: ["Groceries", "Gas"],
  });
  const services = createServices({
    vaultStore: new MemoryKeyValueStore(),
    cacheStore: new MemoryKeyValueStore(),
    fetchImpl: vi.fn((_url: string, init: RequestInit) => {
      const { action } = JSON.parse(init.body as string) as { action: string };
      const data =
        action === "getAllTransactions"
          ? { taxMultiplier: 1, sheets: [] }
          : state;
      return Promise.resolve({
        text: () => Promise.resolve(JSON.stringify({ ok: true, data })),
      });
    }) as unknown as typeof fetch,
  });
  await services.vault.save({
    gasWebAppUrl: "https://script.google.com/macros/s/TEST/exec",
    apiKey: "KEY",
  });
  const view = render(<App services={services} />);
  if (waitFor) await screen.findByRole("button", { name: waitFor });
  return { user: userEvent.setup(), ...view };
}

const names = () =>
  [...document.querySelectorAll("[data-row-key] .font-medium.truncate")].map(
    (e) => e.textContent,
  );
const details = () => screen.getByRole("combobox", { name: "Details" });
const tab = (name: RegExp) => screen.getByRole("tab", { name });
const stored = () =>
  JSON.parse(localStorage.getItem("budget.expensesFilter") ?? "{}") as Record<
    string,
    unknown
  >;

describe("the Details filter", () => {
  it("offers Any, the missing fields, and each envelope in sheet order", async () => {
    await setup();
    expect(details()).toHaveValue("any");
    expect(
      within(details())
        .getAllByRole("option")
        .map((o) => o.textContent),
    ).toEqual([
      "Any",
      "Missing envelope",
      "Missing cost",
      "Missing name",
      "Missing date",
      "Missing paid with",
      "Groceries",
      "Gas",
    ]);
    expect(
      screen.queryByRole("button", { name: "Clear details filter" }),
    ).toBeNull();
  });

  it("narrows the list together with the tab and search, and can be cleared", async () => {
    const { user } = await setup();
    await user.click(tab(/^All/));
    await user.selectOptions(details(), "envelope:Groceries");
    expect(names()).toEqual(["(no name)", "Lidl"]);
    await user.type(screen.getByLabelText("Search"), "lid");
    expect(names()).toEqual(["Lidl"]);
    await user.click(tab(/^Incomplete/));
    expect(names()).toEqual(["Lidl"]);
    expect(stored().details).toBe("envelope:Groceries");
    await user.click(
      screen.getByRole("button", { name: "Clear details filter" }),
    );
    expect(details()).toHaveValue("any");
    expect(stored().details).toBe("any");
  });

  it("is named in the empty-list message", async () => {
    const { user } = await setup();
    await user.selectOptions(details(), "missing:date");
    expect(
      screen.getByText("Nothing matches. Details filter: Missing date."),
    ).toBeInTheDocument();
  });

  it("still lists a stored envelope that the loaded data lacks", async () => {
    localStorage.setItem(
      "budget.expensesFilter",
      JSON.stringify({ details: "envelope:Vacation" }),
    );
    // Aldi is filtered out, so there is no row to wait for
    await setup([makeRow(0, { name: "Aldi" })], null);
    expect(
      await screen.findByText(
        "Nothing matches. Details filter: Envelope Vacation.",
      ),
    ).toBeInTheDocument();
    expect(details()).toHaveValue("envelope:Vacation");
    expect(
      within(details()).getByRole("option", { name: "Vacation" }),
    ).toBeInTheDocument();
  });

  it("is cleared by Show in All", async () => {
    const { user } = await setup();
    await user.selectOptions(details(), "missing:paidWith");
    await user.click(screen.getByRole("button", { name: "Show in All" }));
    expect(details()).toHaveValue("any");
    expect(tab(/^All/)).toHaveAttribute("aria-selected", "true");
  });
});

describe("tapping an envelope", () => {
  const openEnvelopes = async () => {
    const context = await setup();
    await context.user.type(screen.getByLabelText("Search"), "aldi");
    await context.user.click(screen.getByRole("button", { name: "Envelopes" }));
    return context;
  };
  const expectFiltered = async () => {
    expect(
      await screen.findByRole("combobox", { name: "Details" }),
    ).toHaveValue("envelope:Groceries");
    expect(tab(/^All/)).toHaveAttribute("aria-selected", "true");
    expect(screen.getByLabelText("Search")).toHaveValue("");
    expect(names()).toEqual(["(no name)", "Lidl"]);
  };

  it("shows that envelope's expenses in All with the search cleared", async () => {
    const { user } = await openEnvelopes();
    expect(
      screen.getByText("Tap an envelope to see its transactions."),
    ).toBeInTheDocument();
    await user.click(
      screen.getByRole("button", { name: "Show Groceries transactions" }),
    );
    await expectFiltered();
  });

  it("works from the all-columns table too", async () => {
    const { user } = await openEnvelopes();
    await user.click(
      screen.getByRole("checkbox", { name: "Show all columns" }),
    );
    await user.click(
      screen.getByRole("button", { name: "Show Groceries transactions" }),
    );
    await expectFiltered();
  });

  it("uses the selected pay period even after a range was chosen", async () => {
    const { user } = await setup();
    await user.selectOptions(screen.getByLabelText("Pay period"), "All");
    await user.click(screen.getByRole("button", { name: "Envelopes" }));
    await user.click(
      screen.getByRole("button", { name: "Show Groceries transactions" }),
    );
    expect(screen.getByLabelText("Pay period")).toHaveValue("3/3/26 - 3/16/26");
  });
});
