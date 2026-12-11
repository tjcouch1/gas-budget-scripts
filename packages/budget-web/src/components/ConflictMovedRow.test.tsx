import { describe, expect, it, vi } from "vitest";
import { render, screen } from "@testing-library/react";
import type { TransactionRowDto } from "@budget/shared";
import { ConflictDialog } from "./ConflictDialog.tsx";
import { ApiError, type ApiRequestBody, type CallApi } from "../api/client.ts";
import { MemoryKeyValueStore } from "../crypto/kv-store.ts";
import { SyncEngine } from "../sync/engine.ts";
import type {
  Conflict,
  DeleteMutation,
  UpdateMutation,
} from "../sync/types.ts";
import { makeRow, makeState } from "../test/fixtures.ts";

const SHEET = "3/3/26 - 3/16/26";
/** Billy's row R as he last pulled it. */
const billy = makeRow(3, { name: "Shell", cost: 30, date: "2026-03-06" });
/** Row R now: a split above moved Billy's row down; R holds Sally's new split child. */
const sallyChild = makeRow(3, {
  name: "Target | gift",
  cost: 5,
  date: "2026-03-04",
  splitGroupId: "2",
});

const update: UpdateMutation = {
  id: "m1",
  sheetName: SHEET,
  rowIndex: 3,
  baseFingerprint: billy.fingerprint,
  baseRow: billy,
  createdAt: 0,
  action: "updateTransaction",
  payload: { changes: { costExpression: "31" } },
};

const conflictOf = (
  current: TransactionRowDto,
  mutation: UpdateMutation | DeleteMutation = update,
) => ({ id: "c1", mutation, current }) as Conflict;

describe("a conflict whose current row is another transaction (rows moved)", () => {
  it("does not offer Overwrite with Mine and explains why", () => {
    render(
      <ConflictDialog
        conflict={conflictOf(sallyChild)}
        taxMultiplier={1.0825}
        onResolve={vi.fn()}
      />,
    );
    expect(
      screen.getByRole("button", { name: "Overwrite with Mine" }),
    ).toBeDisabled();
    expect(
      screen.getByText(/looks like a different transaction/i),
    ).toBeInTheDocument();
    expect(screen.getByRole("button", { name: "Accept Remote" })).toBeEnabled();
  });

  it("still offers Overwrite when the same transaction was edited (same date and name)", () => {
    render(
      <ConflictDialog
        conflict={conflictOf({ ...billy, envelope: "Gas", fingerprint: "x" })}
        taxMultiplier={1.0825}
        onResolve={vi.fn()}
      />,
    );
    expect(
      screen.getByRole("button", { name: "Overwrite with Mine" }),
    ).toBeEnabled();
    expect(
      screen.queryByText(/looks like a different transaction/i),
    ).toBeNull();
  });

  it("still offers Overwrite when the same transaction was renamed (like the sheet's grouping: same date, name starts alike)", () => {
    render(
      <ConflictDialog
        conflict={conflictOf({
          ...billy,
          name: "Shell Station",
          fingerprint: "y",
        })}
        taxMultiplier={1.0825}
        onResolve={vi.fn()}
      />,
    );
    expect(
      screen.getByRole("button", { name: "Overwrite with Mine" }),
    ).toBeEnabled();
  });

  it("does not offer Overwrite for a delete whose row is now another transaction", () => {
    const del: DeleteMutation = {
      ...update,
      action: "deleteTransaction",
      payload: {
        rows: [
          { rowIndex: 3, baseFingerprint: billy.fingerprint, baseRow: billy },
        ],
      },
    };
    render(
      <ConflictDialog
        conflict={conflictOf(sallyChild, del)}
        taxMultiplier={1.0825}
        onResolve={vi.fn()}
      />,
    );
    expect(
      screen.getByRole("button", { name: "Overwrite with Mine" }),
    ).toBeDisabled();
  });

  it("the engine never resends onto another transaction, even if asked to overwrite", async () => {
    const calls: ApiRequestBody[] = [];
    const callApi = (async (req: ApiRequestBody) => {
      calls.push(req);
      if (req.action === "getState")
        return {
          data: makeState([makeRow(0), makeRow(1), makeRow(2), billy]),
          warnings: [],
        };
      throw new ApiError("conflict", "row changed", sallyChild);
    }) as CallApi;
    const engine = new SyncEngine({
      callApi,
      store: new MemoryKeyValueStore(),
      retryDelaysMs: [],
      now: () => 1000,
    });
    await engine.init();
    engine.enqueueUpdate(SHEET, billy, { costExpression: "31" });
    await engine.flush();
    const [conflict] = engine.getSnapshot().conflicts;
    expect(conflict.current).toEqual(sallyChild);
    engine.resolveConflict(conflict.id, "overwrite");
    await engine.flush();
    expect(engine.getSnapshot().conflicts).toHaveLength(0);
    expect(engine.getSnapshot().queue).toHaveLength(0);
    expect(calls.filter((c) => c.action === "updateTransaction")).toHaveLength(
      1,
    );
  });
});
