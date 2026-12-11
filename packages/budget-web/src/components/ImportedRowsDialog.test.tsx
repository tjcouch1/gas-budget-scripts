import { beforeEach, describe, expect, it, vi } from "vitest";
import { render, screen, within } from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import type { ImportedRowDto, TransactionRowDto } from "@budget/shared";
import { ImportedRowsDialog } from "./ImportedRowsDialog.tsx";
import type { SyncEngine } from "../sync/engine.ts";
import type { EngineSnapshot, ImportNotice } from "../sync/types.ts";
import { makeRow, makeState } from "../test/fixtures.ts";
import {
  getRecentEnvelopesForName,
  setInlineEnvelopeChips,
} from "../lib/preferences.ts";

const SHEET = "3/3/26 - 3/16/26";
const OLDER = "2/17/26 - 3/2/26";

const refOf = (row: TransactionRowDto, sheetName = SHEET): ImportedRowDto => ({
  sheetName,
  rowIndex: row.rowIndex,
  fingerprint: row.fingerprint,
  date: row.date,
  name: row.name,
});

const shop = makeRow(1, { name: "Shop", cost: 23, costDisplay: "23" });
const gone = makeRow(2, { name: "Gone shop" });

function snapshotWith(
  transactions: (TransactionRowDto | null)[],
  over: Partial<EngineSnapshot> = {},
): EngineSnapshot {
  return {
    ready: true,
    currentSheet: SHEET,
    states: { [SHEET]: makeState(transactions) },
    all: null,
    loadingAll: false,
    loadAllFailed: false,
    queue: [],
    conflicts: [],
    recentlySaved: [],
    refreshing: false,
    flushing: false,
    syncingReceipts: false,
    offline: false,
    notice: null,
    importNotice: null,
    warnings: [],
    ...over,
  };
}

function setup(
  notice: ImportNotice,
  snapshot: EngineSnapshot,
  onShowInAll = vi.fn(),
) {
  const engine = {
    loadAll: vi.fn(() => Promise.resolve()),
    enqueueUpdate: vi.fn(),
    enqueueSplit: vi.fn(),
    enqueueGroupUpdate: vi.fn(),
    enqueueDelete: vi.fn(),
  };
  render(
    <ImportedRowsDialog
      engine={engine as unknown as SyncEngine}
      snapshot={snapshot}
      notice={notice}
      onClose={vi.fn()}
      onShowInAll={onShowInAll}
    />,
  );
  return { engine, onShowInAll, user: userEvent.setup() };
}

const notice = (rows: ImportedRowDto[]): ImportNotice => ({
  kind: "info",
  message: `Imported ${rows.length} receipts.`,
  rows,
});

const rowOf = (name: string) =>
  screen.getByText(name).closest<HTMLElement>("[data-row-key]")!;

describe("ImportedRowsDialog", () => {
  beforeEach(() => localStorage.clear());

  it("lists the imported rows; tapping one opens it for editing", async () => {
    const { engine, user } = setup(
      notice([refOf(shop)]),
      snapshotWith([makeRow(0), shop]),
    );
    const dialog = screen.getByRole("dialog", { name: "Imported receipts" });
    expect(within(dialog).getByText("Shop")).toBeInTheDocument();
    expect(rowOf("Shop")).toHaveTextContent("$23.00");
    // Rows that were not imported are not listed
    expect(within(dialog).queryByText("Store 0")).toBeNull();

    await user.click(screen.getByText("Shop"));
    await user.click(screen.getByRole("button", { name: /^Gas/ }));
    await user.click(screen.getByRole("button", { name: "Save & close" }));
    expect(engine.enqueueUpdate).toHaveBeenCalledWith(SHEET, shop, {
      envelope: "Gas",
    });
    // Back to the list
    expect(
      screen.getByRole("dialog", { name: "Imported receipts" }),
    ).toBeInTheDocument();
  });

  it("categorizes with the inline envelope chips", async () => {
    setInlineEnvelopeChips(true);
    const { engine, user } = setup(
      notice([refOf(shop)]),
      snapshotWith([makeRow(0), shop]),
    );
    const chips = within(rowOf("Shop")).getByRole("group", {
      name: "Envelope",
    });
    await user.click(within(chips).getByRole("button", { name: /^Groceries/ }));
    expect(engine.enqueueUpdate).toHaveBeenCalledWith(SHEET, shop, {
      envelope: "Groceries",
    });
  });

  it("gives every row Show in All, with the row's current place on its sheet", async () => {
    // A split above moved Shop down one row since the import
    const moved = { ...shop, rowIndex: 2 };
    const other = makeRow(0, { name: "Older shop" });
    const { onShowInAll, user } = setup(
      notice([refOf(shop), refOf(other, OLDER)]),
      snapshotWith([makeRow(0), makeRow(1, { name: "Split child" }), moved], {
        all: {
          taxMultiplier: 1.0825,
          sheets: [
            {
              name: OLDER,
              startDate: "2026-02-17",
              endDate: "2026-03-02",
              isGap: false,
              transactions: [other],
              envelopeOptions: ["Groceries", "Gas"],
              paidWithOptions: ["Credit"],
            },
          ],
        },
      }),
    );
    expect(screen.getAllByRole("button", { name: "Show in All" })).toHaveLength(
      2,
    );
    await user.click(
      within(rowOf("Shop")).getByRole("button", { name: "Show in All" }),
    );
    expect(onShowInAll).toHaveBeenCalledWith(SHEET, 2);
    await user.click(
      within(rowOf("Older shop")).getByRole("button", { name: "Show in All" }),
    );
    expect(onShowInAll).toHaveBeenCalledWith(OLDER, 0);
  });

  it("shows a row that can no longer be found as unavailable", () => {
    setup(notice([refOf(shop), refOf(gone)]), snapshotWith([makeRow(0), shop]));
    const item = screen.getByText("Gone shop").closest("li")!;
    expect(item).toHaveTextContent(/no longer on the sheet/i);
    expect(
      within(item).queryByRole("button", { name: "Show in All" }),
    ).toBeNull();
  });

  it("loads the sheets it has no rows for", () => {
    const other = makeRow(0, { name: "Older shop" });
    const { engine } = setup(
      notice([refOf(other, OLDER)]),
      snapshotWith([makeRow(0)]),
    );
    expect(engine.loadAll).toHaveBeenCalledWith([OLDER]);
    expect(screen.getByText("Older shop").closest("li")).toHaveTextContent(
      /Loading/,
    );
  });
});

describe("ImportedRowsDialog recents per name", () => {
  beforeEach(() => localStorage.clear());

  it("records a dropdown choice under the row's name, and orders chips by it", async () => {
    setInlineEnvelopeChips(false);
    const { user } = setup(
      notice([refOf(shop)]),
      snapshotWith([makeRow(0), shop]),
    );
    await user.selectOptions(screen.getByLabelText("Envelope for Shop"), "Gas");
    expect(getRecentEnvelopesForName("Shop | thing")).toEqual(["Gas"]);
  });

  it("records an inline chip choice under the row's name", async () => {
    setInlineEnvelopeChips(true);
    const { user } = setup(
      notice([refOf(shop)]),
      snapshotWith([makeRow(0), shop]),
    );
    const chips = within(rowOf("Shop")).getByRole("group", {
      name: "Envelope",
    });
    await user.click(within(chips).getByRole("button", { name: /^Gas/ }));
    expect(getRecentEnvelopesForName("shop")).toEqual(["Gas"]);
  });
});
