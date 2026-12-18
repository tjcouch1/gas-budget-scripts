import { beforeEach, describe, expect, it, vi } from "vitest";
import { render, screen, within } from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import { ExpensesView } from "./ExpensesView.tsx";
import { EnvelopesView } from "./EnvelopesView.tsx";
import type { SyncEngine } from "../sync/engine.ts";
import { buildViewRows } from "../sync/optimistic.ts";
import type { UpdateMutation } from "../sync/types.ts";
import { makeRow, makeState } from "../test/fixtures.ts";
import { setEnvelopeChipValues } from "../lib/preferences.ts";

const state = makeState([
  makeRow(0, { name: "Shell", cost: 30, envelope: "Groceries" }),
]);
const row = state.transactions[0]!;
/** Shell moves from Groceries to Gas; the server has not answered yet. */
const queued: UpdateMutation = {
  id: "m1",
  sheetName: state.sheetName,
  rowIndex: 0,
  baseFingerprint: row.fingerprint,
  baseRow: row,
  createdAt: 0,
  action: "updateTransaction",
  payload: { changes: { envelope: "Gas" } },
};
const snapshot = {
  all: null,
  loadingAll: false,
  loadAllFailed: false,
  queue: [queued],
  conflicts: [],
  offline: false,
  recentlySaved: [] as { sheetName: string; rowIndex: number }[],
};

describe("envelope balances follow local changes", () => {
  beforeEach(() => {
    localStorage.clear();
    setEnvelopeChipValues("both");
  });

  it("the Envelopes tab shows the balances with queued changes applied", () => {
    render(<EnvelopesView state={state} queue={[queued]} warnings={[]} />);
    expect(screen.getByTestId("remain-Gas")).toHaveTextContent("-$60.00");
    expect(screen.getByTestId("remain-Groceries")).toHaveTextContent("$310.00");
  });

  it("the transaction sheet's chips show the balances with queued changes applied", async () => {
    render(
      <ExpensesView
        engine={{ loadAll: vi.fn() } as unknown as SyncEngine}
        sheetName={state.sheetName}
        state={state}
        rows={buildViewRows(state, [queued])}
        showAll={false}
        snapshot={snapshot}
      />,
    );
    const user = userEvent.setup();
    await user.click(screen.getByRole("tab", { name: /^All/ }));
    await user.click(screen.getByText("Shell"));
    const chips = screen.getByRole("group", { name: "Envelope" });
    const gas = within(chips).getByRole("button", { name: /^Gas/ });
    expect(gas).toHaveTextContent("-$60.00");
    expect(gas).not.toHaveTextContent("-$30.00");
  });
});
