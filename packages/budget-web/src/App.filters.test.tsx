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
const tab = (name: RegExp) => screen.getByRole("tab", { name });
const stored = () =>
  JSON.parse(localStorage.getItem("budget.expensesFilter") ?? "{}") as Record<
    string,
    unknown
  >;
const trigger = () => screen.getByRole("button", { name: /^Filter & sort/ });
const panel = () => screen.getByRole("dialog", { name: "Filter & sort" });
const group = (name: string) => within(panel()).getByRole("group", { name });
const box = (groupName: string, name: string) =>
  within(group(groupName)).getByRole("checkbox", { name });
const sortSelect = () =>
  within(panel()).getByRole("combobox", { name: "Sort" });
const closePanel = (user: ReturnType<typeof userEvent.setup>) =>
  user.click(within(panel()).getByRole("button", { name: "Done" }));
/** The labels of the ticked boxes, read by opening the panel. */
async function ticked(user: ReturnType<typeof userEvent.setup>) {
  await user.click(trigger());
  const labels = within(panel())
    .queryAllByRole("checkbox", { checked: true })
    .map((c) => c.closest("label")!.textContent);
  await closePanel(user);
  return labels;
}
const DEFAULT_NAME = "Filter & sort";
const SHEET_NAME = "Filter & sort, sorted by Sheet order";

describe("the Filter & sort panel", () => {
  it("replaces the two selects with one button that opens the panel", async () => {
    const { user } = await setup();
    expect(screen.queryByRole("combobox", { name: "Sort" })).toBeNull();
    expect(screen.queryByRole("combobox", { name: "Details" })).toBeNull();
    expect(trigger()).toHaveAttribute("aria-expanded", "false");
    await user.click(trigger());
    expect(trigger()).toHaveAttribute("aria-expanded", "true");
    expect(trigger().getAttribute("aria-controls")).toBe(panel().id);
    expect(panel()).toHaveFocus();
    expect(
      within(group("Envelope"))
        .getAllByRole("checkbox")
        .map((c) => c.closest("label")!.textContent),
    ).toEqual(["No selection", "Groceries", "Gas"]);
    expect(
      within(group("Missing"))
        .getAllByRole("checkbox")
        .map((c) => c.closest("label")!.textContent),
    ).toEqual(["Envelope", "Cost", "Name", "Date", "Paid with"]);
    expect(sortSelect()).toHaveValue("date-desc");
    expect(within(sortSelect()).getAllByRole("option")).toHaveLength(9);
    expect(within(panel()).queryByRole("radio")).toBeNull();
  });

  it("closes on Escape, Done and outside click, returning focus to the button", async () => {
    const { user } = await setup();
    const closes = [
      () => user.keyboard("{Escape}"),
      () => user.click(within(panel()).getByRole("button", { name: "Done" })),
      () => user.click(panel().parentElement!),
    ];
    for (const close of closes) {
      await user.click(trigger());
      await close();
      expect(screen.queryByRole("dialog")).toBeNull();
      expect(trigger()).toHaveFocus();
      expect(trigger()).toHaveAttribute("aria-expanded", "false");
    }
  });

  it("applies choices at once, matching any within a group and both groups", async () => {
    const { user } = await setup();
    await user.click(tab(/^All/));
    await user.click(trigger());
    expect(panel()).toHaveTextContent("4 matching transactions");
    await user.click(box("Envelope", "Groceries"));
    expect(names()).toEqual(["(no name)", "Lidl"]);
    await user.click(box("Envelope", "No selection"));
    expect(names()).toEqual(["Aldi", "(no name)", "Lidl"]);
    await user.click(box("Missing", "Name"));
    expect(names()).toEqual(["(no name)"]);
    expect(panel()).toHaveTextContent("1 matching transaction");
    await user.click(box("Missing", "Paid with"));
    expect(names()).toEqual(["(no name)", "Lidl"]);
    await user.type(screen.getByLabelText("Search"), "lid");
    expect(names()).toEqual(["Lidl"]);
    expect(stored()).toMatchObject({
      envelopes: ["Groceries", ""],
      missing: ["name", "paidWith"],
    });
  });

  it("Missing: Envelope combines with the other missing fields as alternatives", async () => {
    const { user } = await setup();
    await user.click(tab(/^All/));
    await user.click(trigger());
    await user.click(box("Missing", "Envelope"));
    expect(names()).toEqual(["Aldi"]);
    await user.click(box("Missing", "Paid with"));
    expect(names()).toEqual(["Aldi", "Lidl"]);
    // Unlike the Envelope group, which must match as well
    await user.click(box("Envelope", "Groceries"));
    expect(names()).toEqual(["Lidl"]);
    expect(stored()).toMatchObject({ missing: ["envelope", "paidWith"] });
  });

  it("shows on every tab how many of its transactions the search and filters match", async () => {
    const { user } = await setup([
      ...ROWS,
      makeRow(4, { name: "Noted", envelope: "Gas", note: "check" }),
    ]);
    const tabs = () =>
      screen.getAllByRole("tab").map((t) => t.textContent!.trim());
    expect(tabs()).toEqual(["Incomplete 3", "All 5", "Errors/Notes 1"]);
    await user.click(trigger());
    await user.click(box("Envelope", "Gas"));
    expect(tabs()).toEqual([
      "Incomplete 0 / 3",
      "All 2 / 5",
      // Nothing filtered out of this tab
      "Errors/Notes 1",
    ]);
    await user.type(screen.getByLabelText("Search"), "shell");
    expect(tabs()).toEqual([
      "Incomplete 0 / 3",
      "All 1 / 5",
      "Errors/Notes 0 / 1",
    ]);
    await user.click(
      within(panel()).getByRole("button", { name: "Clear filters" }),
    );
    expect(tabs()).toEqual([
      "Incomplete 0 / 3",
      "All 1 / 5",
      "Errors/Notes 0 / 1",
    ]);
    await user.clear(screen.getByLabelText("Search"));
    expect(tabs()).toEqual(["Incomplete 3", "All 5", "Errors/Notes 1"]);
  });

  it("clears the filters but not the sort", async () => {
    const { user } = await setup();
    await user.click(trigger());
    await user.selectOptions(sortSelect(), "name-asc");
    await user.click(box("Envelope", "Gas"));
    await user.click(box("Missing", "Cost"));
    await user.click(
      within(panel()).getByRole("button", { name: "Clear filters" }),
    );
    expect(box("Envelope", "Gas")).not.toBeChecked();
    expect(box("Missing", "Cost")).not.toBeChecked();
    expect(stored()).toMatchObject({
      sort: "name-asc",
      envelopes: [],
      missing: [],
    });
  });

  it("is an icon-only button named for the sort and the filters", async () => {
    const { user } = await setup();
    // A fresh install: the default sort does not count
    expect(trigger()).toHaveAccessibleName(DEFAULT_NAME);
    expect(trigger()).toHaveAttribute("title", DEFAULT_NAME);
    expect(trigger()).toHaveTextContent(/^$/);
    expect(trigger()).not.toHaveClass("ring-teal-600!");
    await user.click(trigger());
    await user.click(box("Envelope", "Groceries"));
    expect(trigger()).toHaveAccessibleName(`${DEFAULT_NAME}, 1 filter active`);
    await user.click(box("Missing", "Cost"));
    expect(trigger()).toHaveAccessibleName(`${DEFAULT_NAME}, 2 filters active`);
    expect(trigger()).toHaveTextContent(/^2$/);
    expect(trigger()).toHaveClass("ring-teal-600!");
    await user.selectOptions(sortSelect(), "sheet");
    expect(trigger()).toHaveAccessibleName(`${SHEET_NAME}, 2 filters active`);
    expect(trigger()).toHaveTextContent(/^3$/);
    await user.click(
      within(panel()).getByRole("button", { name: "Clear filters" }),
    );
    expect(trigger()).toHaveAccessibleName(SHEET_NAME);
    expect(trigger()).toHaveTextContent(/^1$/);
    expect(trigger()).not.toHaveClass("ring-teal-600!");
  });

  it("lists nothing about the filters outside the panel", async () => {
    localStorage.setItem(
      "budget.expensesFilter",
      JSON.stringify({ filter: "all", sort: "name-asc", envelopes: ["Gas"] }),
    );
    await setup(ROWS, /Shell/);
    expect(screen.queryByRole("button", { name: /^Remove filter/ })).toBeNull();
    expect(screen.queryByRole("button", { name: /^Sorted by/ })).toBeNull();
  });

  it("widens the list again when a box is unticked", async () => {
    const { user } = await setup();
    await user.click(tab(/^All/));
    await user.click(trigger());
    await user.click(box("Envelope", "Groceries"));
    await user.click(box("Missing", "Name"));
    expect(names()).toEqual(["(no name)"]);
    await user.click(box("Missing", "Name"));
    expect(names()).toEqual(["(no name)", "Lidl"]);
    expect(stored()).toMatchObject({ envelopes: ["Groceries"], missing: [] });
  });

  it("is named in the empty-list message", async () => {
    const { user } = await setup();
    await user.click(trigger());
    await user.click(box("Missing", "Date"));
    await user.click(box("Missing", "Cost"));
    expect(
      screen.getByText("Nothing matches. Filters: No date or No cost."),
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
      await screen.findByText("Nothing matches. Filters: Vacation."),
    ).toBeInTheDocument();
    expect(trigger()).toHaveAccessibleName(`${DEFAULT_NAME}, 1 filter active`);
    await userEvent.click(trigger());
    expect(box("Envelope", "Vacation")).toBeChecked();
  });

  it("is cleared by Show in All", async () => {
    const { user } = await setup();
    await user.click(trigger());
    await user.click(box("Missing", "Paid with"));
    await user.keyboard("{Escape}");
    await user.click(screen.getByRole("button", { name: "Show in All" }));
    expect(await ticked(user)).toEqual([]);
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
  const expectFiltered = async (user: ReturnType<typeof userEvent.setup>) => {
    await screen.findByRole("button", { name: /1 filter active$/ });
    expect(await ticked(user)).toEqual(["Groceries"]);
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
    await expectFiltered(user);
  });

  it("replaces any other filters with just that envelope", async () => {
    localStorage.setItem(
      "budget.expensesFilter",
      JSON.stringify({ envelopes: ["Gas", ""], missing: ["cost"] }),
    );
    const { user } = await setup(ROWS, null);
    await user.click(screen.getByRole("button", { name: "Envelopes" }));
    await user.click(
      await screen.findByRole("button", {
        name: "Show Groceries transactions",
      }),
    );
    await expectFiltered(user);
    expect(stored()).toMatchObject({ envelopes: ["Groceries"], missing: [] });
  });

  it("works from the all-columns table too", async () => {
    const { user } = await openEnvelopes();
    await user.click(
      screen.getByRole("checkbox", { name: "Show all columns" }),
    );
    await user.click(
      screen.getByRole("button", { name: "Show Groceries transactions" }),
    );
    await expectFiltered(user);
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
