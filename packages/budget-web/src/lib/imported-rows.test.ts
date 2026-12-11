import { describe, expect, it } from "vitest";
import type { ImportedRowDto, TransactionRowDto } from "@budget/shared";
import { makeRow } from "../test/fixtures.ts";
import { findImportedRow } from "./imported-rows.ts";

const SHEET = "3/3/26 - 3/16/26";

function refOf(row: TransactionRowDto): ImportedRowDto {
  return {
    sheetName: SHEET,
    rowIndex: row.rowIndex,
    fingerprint: row.fingerprint,
    date: row.date,
    name: row.name,
  };
}

/** `row` moved to `rowIndex` (rows were inserted above it). */
const moved = (row: TransactionRowDto, rowIndex: number) => ({
  ...row,
  rowIndex,
});

describe("findImportedRow", () => {
  const shop = makeRow(2, { name: "Shop", cost: 12 });

  it("finds the row where it was imported", () => {
    const rows = [makeRow(0), makeRow(1), shop];
    expect(findImportedRow(refOf(shop), rows)).toBe(shop);
  });

  it("finds the row by fingerprint after a split above moved it down", () => {
    const splitChild = makeRow(2, { name: "Store 1 | gift", cost: 5 });
    const rows = [makeRow(0), makeRow(1), splitChild, moved(shop, 3)];
    expect(findImportedRow(refOf(shop), rows)?.rowIndex).toBe(3);
  });

  it("finds an edited row (new fingerprint) by its date and name", () => {
    const edited = { ...shop, envelope: "Gas", fingerprint: "edited01" };
    expect(findImportedRow(refOf(shop), [makeRow(0), makeRow(1), edited])).toBe(
      edited,
    );
    // ... also after it moved, when its date and name are unique on the sheet
    const movedEdited = moved(edited, 4);
    expect(
      findImportedRow(refOf(shop), [makeRow(0), null, null, null, movedEdited]),
    ).toBe(movedEdited);
  });

  it("finds a row that was split later (its name got an item note)", () => {
    const parent = { ...shop, name: "Shop | ", fingerprint: "parent01" };
    expect(findImportedRow(refOf(shop), [makeRow(0), makeRow(1), parent])).toBe(
      parent,
    );
  });

  it("is null when the row is gone or cannot be told apart", () => {
    expect(findImportedRow(refOf(shop), [makeRow(0), makeRow(1), null])).toBe(
      null,
    );
    // Two edited rows with the same date and name, neither where the import put it
    const a = { ...moved(shop, 3), fingerprint: "a" };
    const b = { ...moved(shop, 5), fingerprint: "b" };
    expect(
      findImportedRow(refOf(shop), [makeRow(0), null, makeRow(2), a, null, b]),
    ).toBe(null);
    // Two rows still holding the imported values (duplicates) away from the row index
    const c = moved(shop, 3);
    const d = moved(shop, 4);
    expect(
      findImportedRow(refOf(shop), [makeRow(0), null, makeRow(2), c, d]),
    ).toBe(null);
  });
});
