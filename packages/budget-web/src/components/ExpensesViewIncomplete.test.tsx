import { beforeEach, describe, expect, it, vi } from "vitest";
import { render, screen, within } from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import type { PayPeriodStateDto } from "@budget/shared";
import { ExpensesView } from "./ExpensesView.tsx";
import type { SyncEngine } from "../sync/engine.ts";
import { buildViewRows } from "../sync/optimistic.ts";
import { makeRow, makeState } from "../test/fixtures.ts";
import { setInlineEnvelopeChips } from "../lib/preferences.ts";

const snapshot = {
  all: null,
  loadingAll: false,
  loadAllFailed: false,
  queue: [],
  conflicts: [],
  offline: false,
  recentlySaved: [] as { sheetName: string; rowIndex: number }[],
};
const sheetName = "3/3/26 - 3/16/26";

function setup(state: PayPeriodStateDto) {
  const engine = { loadAll: vi.fn(), enqueueUpdate: vi.fn() };
  const view = (
    <ExpensesView
      engine={engine as unknown as SyncEngine}
      sheetName={sheetName}
      state={state}
      rows={buildViewRows(state, [])}
      showAll={false}
      snapshot={snapshot}
    />
  );
  return { engine, user: userEvent.setup(), ...render(view) };
}
const rowOf = (name: string) =>
  screen.getByText(name).closest<HTMLElement>("[data-row-key]")!;

describe("incomplete rows", () => {
  beforeEach(() => localStorage.clear());

  const state = () =>
    makeState([
      makeRow(0, { name: "Hardware", paidWith: "" }),
      makeRow(1, { name: "Paid up", envelope: "Gas", paidWith: "" }),
      makeRow(2, { name: "Done", envelope: "Gas" }),
    ]);

  it("names the filter Incomplete and counts every row missing a required field", () => {
    setup(state());
    expect(screen.queryByRole("tab", { name: /Uncategorized/ })).toBeNull();
    expect(screen.getByRole("tab", { name: /^Incomplete/ })).toHaveTextContent(
      "2",
    );
  });

  it("marks each missing field in orange and colors the row", () => {
    setup(state());
    const marker = within(rowOf("Hardware")).getByTestId("missing-fields");
    expect(marker).toHaveTextContent("No envelope · No paid with");
    expect(marker).toHaveClass("text-orange-600");
    expect(rowOf("Hardware")).toHaveClass("border-l-orange-400");
    expect(
      within(rowOf("Paid up")).getByTestId("missing-fields"),
    ).toHaveTextContent(/^No paid with$/);
    expect(within(rowOf("Paid up")).queryByText(/No envelope/)).toBeNull();
  });

  it("lists a row missing only another field, without envelope controls", () => {
    setInlineEnvelopeChips(false);
    setup(state());
    expect(screen.getByText("Paid up")).toBeVisible();
    expect(screen.queryByText("Done")).toBeNull();
    expect(screen.queryByLabelText("Envelope for Paid up")).toBeNull();
    expect(screen.getByLabelText("Envelope for Hardware")).toBeInTheDocument();
  });

  it("says when nothing is incomplete", () => {
    setup(makeState([makeRow(0, { name: "Done", envelope: "Gas" })]));
    expect(screen.getByText("Nothing is incomplete.")).toBeVisible();
  });

  it("does not list or count a fully blank row", () => {
    setup(
      makeState([
        makeRow(0, {
          name: "",
          date: "",
          paidWith: "",
          cost: null,
          costDisplay: "",
        }),
      ]),
    );
    expect(screen.getByRole("tab", { name: /^Incomplete/ })).toHaveTextContent(
      "0",
    );
  });
});

describe("expenses filter persistence", () => {
  beforeEach(() => localStorage.clear());

  it("restores the saved filter and search, and saves changes", async () => {
    localStorage.setItem(
      "budget.expensesFilter",
      JSON.stringify({ v: 1, filter: "all", search: "done" }),
    );
    const { user } = setup(
      makeState([
        makeRow(0, { name: "Hardware" }),
        makeRow(1, { name: "Done", envelope: "Gas" }),
      ]),
    );
    expect(screen.getByRole("tab", { name: /^All/ })).toHaveAttribute(
      "aria-selected",
      "true",
    );
    expect(screen.getByLabelText("Search")).toHaveValue("done");
    expect(screen.queryByText("Hardware")).toBeNull();

    await user.click(screen.getByRole("tab", { name: /^Errors/ }));
    await user.clear(screen.getByLabelText("Search"));
    await user.type(screen.getByLabelText("Search"), "abc");
    expect(
      JSON.parse(localStorage.getItem("budget.expensesFilter")!),
    ).toMatchObject({ filter: "issues", search: "abc" });
  });
});

describe("sorting", () => {
  beforeEach(() => localStorage.clear());

  const state = () =>
    makeState([
      makeRow(0, { name: "banana", cost: 5, envelope: "Gas" }),
      makeRow(1, { name: "Apple", cost: 20, envelope: "Gas" }),
      makeRow(2, {
        name: "Target | a",
        cost: 3,
        splitGroupId: "g",
        envelope: "Gas",
      }),
      makeRow(3, {
        name: "Target | b",
        cost: 1,
        splitGroupId: "g",
        envelope: "Gas",
      }),
    ]);
  const names = () =>
    [...document.querySelectorAll("[data-row-key]")].map(
      (el) => el.querySelector(".font-medium")?.textContent,
    );

  /** Opens the panel, runs the check on a sort choice, and closes it */
  async function sortRadio(
    user: ReturnType<typeof userEvent.setup>,
    name: string,
    act: (radio: HTMLElement) => unknown,
  ) {
    await user.click(screen.getByRole("button", { name: /^Filter & sort/ }));
    await act(screen.getByRole("radio", { name }));
    await user.click(screen.getByRole("button", { name: "Done" }));
  }

  it("lists rows newest first by default, with that sort checked", async () => {
    localStorage.setItem(
      "budget.expensesFilter",
      JSON.stringify({ filter: "all" }),
    );
    const { user } = setup(
      makeState([
        makeRow(0, { name: "Old", date: "2026-03-01", envelope: "Gas" }),
        makeRow(1, { name: "New", date: "2026-03-09", envelope: "Gas" }),
        makeRow(2, { name: "No date", date: "", envelope: "Gas" }),
        makeRow(3, { name: "Mid", date: "2026-03-05", envelope: "Gas" }),
      ]),
    );
    expect(names()).toEqual(["No date", "New", "Mid", "Old"]);
    await sortRadio(user, "Date (newest first)", (r) =>
      expect(r).toBeChecked(),
    );
  });

  it("keeps sheet order when the user chose it", async () => {
    localStorage.setItem(
      "budget.expensesFilter",
      JSON.stringify({ filter: "all", sort: "sheet" }),
    );
    const { user } = setup(
      makeState([
        makeRow(0, { name: "Old", date: "2026-03-01", envelope: "Gas" }),
        makeRow(1, { name: "New", date: "2026-03-09", envelope: "Gas" }),
      ]),
    );
    expect(names()).toEqual(["Old", "New"]);
    await sortRadio(user, "Sheet order", (r) => expect(r).toBeChecked());
  });

  it("sorts by the chosen option, keeping split children together, and remembers it", async () => {
    localStorage.setItem(
      "budget.expensesFilter",
      JSON.stringify({ filter: "all" }),
    );
    const { user } = setup(state());
    await sortRadio(user, "Name (A-Z)", (r) => user.click(r));
    expect(names()).toEqual(["Apple", "banana", "Target | a", "Target | b"]);
    await sortRadio(user, "Name (Z-A)", (r) => user.click(r));
    expect(names()).toEqual(["Target | a", "Target | b", "banana", "Apple"]);
    expect(
      JSON.parse(localStorage.getItem("budget.expensesFilter")!).sort,
    ).toBe("name-desc");
  });

  it("Show in All still highlights the row while sorted", async () => {
    localStorage.setItem(
      "budget.expensesFilter",
      JSON.stringify({ filter: "incomplete", sort: "name-desc" }),
    );
    const { user } = setup(
      makeState([
        makeRow(0, { name: "banana", envelope: "" }),
        makeRow(1, { name: "Apple", envelope: "Gas" }),
      ]),
    );
    await user.click(screen.getByRole("button", { name: "Show in All" }));
    expect(screen.getByRole("tab", { name: /^All/ })).toHaveAttribute(
      "aria-selected",
      "true",
    );
    expect(rowOf("banana")).toHaveClass("ring-teal-500");
    expect(names()).toEqual(["banana", "Apple"]);
  });
});
