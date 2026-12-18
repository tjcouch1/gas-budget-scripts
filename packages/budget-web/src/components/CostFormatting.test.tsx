import { describe, expect, it, vi } from "vitest";
import { render, screen } from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import { ExpensesView } from "./ExpensesView.tsx";
import { TransactionSheet } from "./TransactionSheet.tsx";
import type { SyncEngine } from "../sync/engine.ts";
import { buildViewRows } from "../sync/optimistic.ts";
import { makeRow, makeState } from "../test/fixtures.ts";

const snapshot = {
  all: null,
  loadingAll: false,
  loadAllFailed: false,
  queue: [],
  conflicts: [],
  offline: false,
  recentlySaved: [] as { sheetName: string; rowIndex: number }[],
};

describe("cost display", () => {
  it("shows the row's cost as currency even when the sheet's display text is a bare number", async () => {
    // After a sync the sheet may return "23" as the display text of a plain number
    const state = makeState([
      makeRow(0, { name: "Plain", cost: 23, costDisplay: "23" }),
    ]);
    render(
      <ExpensesView
        engine={{ loadAll: vi.fn() } as unknown as SyncEngine}
        sheetName={state.sheetName}
        state={state}
        rows={buildViewRows(state, [])}
        showAll={false}
        snapshot={snapshot}
      />,
    );
    await userEvent.setup().click(screen.getByRole("tab", { name: /^All/ }));
    const row = screen.getByText("Plain").closest("[data-row-key]")!;
    expect(row).toHaveTextContent("$23.00");
    expect(row).not.toHaveTextContent(/(^|[^$\d.])23(?!\.)/);
  });

  it("shows the transaction sheet's cost line as currency", () => {
    const row = {
      ...makeRow(0, { name: "Plain", cost: 23, costDisplay: "23" }),
      key: "row:0",
    };
    render(
      <TransactionSheet
        rows={[row]}
        taxMultiplier={1.0825}
        envelopeOptions={null}
        envelopes={null}
        paidWithOptions={null}
        onUpdate={vi.fn()}
        onSplit={vi.fn()}
        onClose={vi.fn()}
      />,
    );
    // The date is its own button now (press for the full date and time); the cost stays beside it
    expect(
      screen.getByRole("button", { name: "2026-03-05" }).parentElement,
    ).toHaveTextContent(/2026-03-05 · \$23\.00/);
  });
});
