/* eslint-disable @typescript-eslint/no-explicit-any */
/**
 * Minimal in-memory mock of the parts of SpreadsheetApp used by src/.
 *
 * Only what the code calls is implemented. Handles that get passed to src/ (sheets, ranges) are typed
 * `any` at the API boundary because the mocks only implement a small subset of the GAS interfaces. Notable simplifications:
 * - Cells are stored sparsely; the grid is unbounded.
 * - A string written via setValues/setValue that starts with "=" is stored as a formula and its
 *   value is the formula text itself (there is no formula evaluation).
 * - copyTo copies value/formula/note/background verbatim (no relative reference adjustment).
 * - Formulas are not evaluated unless `MockSpreadsheet.evaluateFormulas` is set (used by the local
 *   demo server). Then reads evaluate arithmetic formulas, including R1C1 relative references such
 *   as `R[1]C[0]` and `RC[-1]`, on every read. Anything else keeps the formula text as its value.
 */
import { evaluateMathExpression } from "@budget/shared";
import { gasCalls } from "./calls";

export interface Cell {
  value: unknown;
  formula: string;
  note: string;
  background: string | null;
}

const emptyCell = (): Cell => ({
  value: "",
  formula: "",
  note: "",
  background: null,
});

/** Convert an A1 column label (e.g. "AB") to a 1-based number */
export function colToNumber(label: string): number {
  return [...label].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);
}

/** Parse A1 notation like "A1" or "B2:D5" (without sheet prefix) */
export function parseA1(a1: string) {
  const m = /^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/.exec(a1);
  if (!m) throw new Error(`Bad A1 notation: ${a1}`);
  const col = colToNumber(m[1]);
  const row = Number(m[2]);
  const lastCol = m[3] ? colToNumber(m[3]) : col;
  const lastRow = m[4] ? Number(m[4]) : row;
  return { row, col, numRows: lastRow - row + 1, numCols: lastCol - col + 1 };
}

export class MockRange {
  constructor(
    private readonly sheet: MockSheet,
    private readonly row: number,
    private readonly col: number,
    private readonly numRows: number,
    private readonly numCols: number,
  ) {}

  getSheet(): any {
    return this.sheet;
  }
  getRow() {
    return this.row;
  }
  getColumn() {
    return this.col;
  }
  getLastRow() {
    return this.row + this.numRows - 1;
  }
  getLastColumn() {
    return this.col + this.numCols - 1;
  }
  getNumRows() {
    return this.numRows;
  }
  getNumColumns() {
    return this.numCols;
  }

  /** Relative offset like the real API; size defaults to this range's size */
  offset(
    rowOffset: number,
    colOffset: number,
    numRows?: number,
    numCols?: number,
  ): any {
    return new MockRange(
      this.sheet,
      this.row + rowOffset,
      this.col + colOffset,
      numRows ?? this.numRows,
      numCols ?? this.numCols,
    );
  }

  /** 1-based cell relative to this range's top-left */
  getCell(r: number, c: number): any {
    return new MockRange(this.sheet, this.row + r - 1, this.col + c - 1, 1, 1);
  }

  private map<T>(fn: (cell: Cell, r: number, c: number) => T): T[][] {
    return Array.from({ length: this.numRows }, (_, r) =>
      Array.from({ length: this.numCols }, (_, c) =>
        fn(this.sheet.cell(this.row + r, this.col + c), r, c),
      ),
    );
  }

  getValues() {
    gasCalls.record("Range.getValues");
    return this.readValues();
  }
  private readValues() {
    return this.map((_cell, r, c) =>
      this.sheet.valueAt(this.row + r, this.col + c),
    );
  }
  getDisplayValues() {
    gasCalls.record("Range.getDisplayValues");
    return this.map((_cell, r, c) => {
      const value = this.sheet.valueAt(this.row + r, this.col + c);
      // Like a number format: with formula evaluation on (demo server), numbers show two decimals
      return this.sheet.spreadsheet.evaluateFormulas &&
        typeof value === "number"
        ? value.toFixed(2)
        : String(value ?? "");
    });
  }
  getFormulas() {
    gasCalls.record("Range.getFormulas");
    return this.map((cell) => cell.formula);
  }
  /** Formula text is stored verbatim (tests write R1C1-style text), so this matches getFormulas */
  getFormulasR1C1() {
    gasCalls.record("Range.getFormulasR1C1");
    return this.map((cell) => cell.formula);
  }
  getValue() {
    gasCalls.record("Range.getValue");
    return this.readValues()[0][0];
  }
  getNotes() {
    gasCalls.record("Range.getNotes");
    return this.map((cell) => cell.note);
  }
  getBackgrounds() {
    gasCalls.record("Range.getBackgrounds");
    return this.map((cell) => cell.background);
  }

  setValues(values: unknown[][]) {
    gasCalls.record("Range.setValues");
    return this.writeValues(values);
  }
  /** setValues without counting a call (also used by the seed test helper) */
  writeValues(values: unknown[][]) {
    if (
      values.length !== this.numRows ||
      values.some((r) => r.length !== this.numCols)
    )
      throw new Error(
        `Dimension mismatch: range is ${this.numRows}x${this.numCols} but data is ${values.length}x${values[0]?.length}`,
      );
    this.map((cell, r, c) => {
      const v = values[r][c];
      if (typeof v === "string" && v.startsWith("=")) {
        cell.formula = v;
        cell.value = v;
      } else {
        cell.formula = "";
        cell.value = v ?? "";
      }
    });
    return this;
  }
  setValue(value: unknown) {
    gasCalls.record("Range.setValue");
    return this.writeValues(
      Array.from({ length: this.numRows }, () =>
        Array(this.numCols).fill(value),
      ),
    );
  }
  setNote(note: string) {
    gasCalls.record("Range.setNote");
    this.map((cell) => (cell.note = note));
    return this;
  }
  setNotes(notes: (string | null)[][]) {
    gasCalls.record("Range.setNotes");
    this.assertSize("setNotes", notes);
    this.map((cell, r, c) => (cell.note = notes[r][c] ?? ""));
    return this;
  }
  setBackground(color: string | null) {
    gasCalls.record("Range.setBackground");
    this.paint(color);
    return this;
  }
  /** Sets the background of every cell without counting a call (used by RangeList) */
  paint(color: string | null) {
    this.map((cell) => (cell.background = color));
    return this;
  }
  setBackgrounds(colors: (string | null)[][]) {
    gasCalls.record("Range.setBackgrounds");
    this.assertSize("setBackgrounds", colors);
    this.map((cell, r, c) => (cell.background = colors[r][c]));
    return this;
  }
  private assertSize(method: string, data: unknown[][]) {
    if (
      data.length !== this.numRows ||
      data.some((r) => r.length !== this.numCols)
    )
      throw new Error(
        `${method}: range is ${this.numRows}x${this.numCols} but data is ${data.length}x${data[0]?.length}`,
      );
  }
  setTextStyle(style: unknown) {
    this.sheet.textStyles.push({ range: this, style });
    return this;
  }
  /** Like the real API: also clears cells holding a checkbox value */
  removeCheckboxes() {
    this.map((cell) => {
      if (typeof cell.value === "boolean") cell.value = "";
    });
    return this;
  }
  insertCheckboxes() {
    this.map((cell) => {
      // Checkboxes start unchecked (FALSE)
      if (cell.value === "") cell.value = false;
    });
    this.sheet.checkboxRanges.push(this);
    return this;
  }
  isChecked() {
    return this.getValue() === true;
  }
  clearContent() {
    this.map((cell) => {
      cell.value = "";
      cell.formula = "";
    });
    return this;
  }
  copyTo(dest: any) {
    // Snapshot first so overlapping source/destination behaves like a real copy
    const snapshot = this.map((cell) => ({ ...cell }));
    dest.map((cell, r, c) => {
      if (r < this.numRows && c < this.numCols)
        Object.assign(cell, snapshot[r][c]);
    });
    return this;
  }
}

/** A list of (possibly non-contiguous) ranges on one sheet */
export class MockRangeList {
  constructor(private readonly ranges: MockRange[]) {}
  getRanges(): any[] {
    return [...this.ranges];
  }
  setBackground(color: string | null) {
    gasCalls.record("RangeList.setBackground");
    this.ranges.forEach((range) => range.paint(color));
    return this;
  }
}

export class MockSheet {
  private cells = new Map<string, Cell>();
  tabColor: string | null = null;
  textStyles: { range: MockRange; style: unknown }[] = [];
  checkboxRanges: MockRange[] = [];
  /** Rows the sheet has; when set, ranges past it throw like the real API (unset: unbounded) */
  maxRows: number | undefined;

  constructor(
    private name: string,
    readonly spreadsheet: MockSpreadsheet,
  ) {}

  /** Get (creating if needed) the cell at a 1-based position */
  cell(row: number, col: number): Cell {
    const key = `${row},${col}`;
    let c = this.cells.get(key);
    if (!c) {
      c = emptyCell();
      this.cells.set(key, c);
    }
    return c;
  }

  /** Cell value; evaluates the cell's formula first if the spreadsheet evaluates formulas */
  valueAt(row: number, col: number, depth = 0): unknown {
    const cell = this.cell(row, col);
    if (!cell.formula || !this.spreadsheet.evaluateFormulas) return cell.value;
    return this.evaluateFormula(cell.formula, row, col, depth) ?? cell.value;
  }

  private evaluateFormula(
    formula: string,
    row: number,
    col: number,
    depth: number,
  ): number | null {
    if (depth > 200) return null;
    let unresolved = false;
    const expression = formula
      .slice(1)
      .replace(
        /R(?:\[(-?\d+)\])?C(?:\[(-?\d+)\])?/g,
        (_match, dr = "0", dc = "0") => {
          const value = this.valueAt(
            row + Number(dr),
            col + Number(dc),
            depth + 1,
          );
          if (value === "" || value === null || value === undefined)
            return "(0)";
          if (typeof value !== "number") {
            unresolved = true;
            return "(0)";
          }
          return `(${value})`;
        },
      );
    return unresolved ? null : evaluateMathExpression(expression);
  }

  getName() {
    gasCalls.record("Sheet.getName");
    return this.name;
  }
  /** Ranges for a list of A1 notations (one call, like the real API) */
  getRangeList(a1Notations: string[]): any {
    gasCalls.record("Sheet.getRangeList");
    if (a1Notations.length === 0)
      throw new Error("getRangeList: at least one range is required");
    return new MockRangeList(a1Notations.map((a1) => this.getRange(a1)));
  }
  /**
   * Test helper: every cell that differs from an empty cell, keyed by "row,col" in row/column
   * order, with only the non-default fields. Reading through the mock creates empty cells, so
   * those are left out
   */
  dumpCells(): Record<string, Partial<Cell>> {
    const out: Record<string, Partial<Cell>> = {};
    [...this.cells.entries()]
      .map(([key, cell]) => ({ key, pos: key.split(",").map(Number), cell }))
      .sort((a, b) => a.pos[0] - b.pos[0] || a.pos[1] - b.pos[1])
      .forEach(({ key, cell }) => {
        const entry: Partial<Cell> = {};
        if (cell.value !== "") entry.value = cell.value;
        if (cell.formula !== "") entry.formula = cell.formula;
        if (cell.note !== "") entry.note = cell.note;
        if (cell.background !== null) entry.background = cell.background;
        if (Object.keys(entry).length > 0) out[key] = entry;
      });
    return out;
  }
  /** Test helper: rename the sheet */
  rename(name: string) {
    this.name = name;
  }
  /** 1-based position among the spreadsheet's sheets */
  getIndex() {
    return this.spreadsheet.sheets.indexOf(this) + 1;
  }
  setTabColor(color: string) {
    this.tabColor = color;
    return this;
  }

  getMaxRows() {
    return this.maxRows ?? 1000;
  }

  getRange(a: string | number, col?: number, numRows = 1, numCols = 1): any {
    if (typeof a === "string") {
      const p = parseA1(a);
      return this.getRange(p.row, p.col, p.numRows, p.numCols);
    }
    if (this.maxRows !== undefined && a + numRows - 1 > this.maxRows)
      throw new Error(
        "The coordinates of the range are outside the dimensions of the sheet.",
      );
    return new MockRange(this, a, col!, numRows, numCols);
  }

  /** Test helper: write a 2D block of raw values starting at an A1 cell */
  seed(a1: string, rows: unknown[][]) {
    const p = parseA1(a1);
    this.getRange(p.row, p.col, rows.length, rows[0].length).writeValues(rows);
    return this;
  }

  /** Copy all cells from another sheet (used for template duplication) */
  copyFrom(other: MockSheet) {
    other.cells.forEach((cell, key) => this.cells.set(key, { ...cell }));
  }
}

/** A GAS `User` with only `getEmail` */
const mockUser = (email: string) => ({ getEmail: () => email });

export class MockSpreadsheet {
  sheets: MockSheet[] = [];
  /** Sharing, for `getOwner`/`getEditors`/`getViewers` (null owner: a shared drive) */
  owner: string | null = "owner@example.com";
  editors: string[] = ["owner@example.com"];
  /** Viewers and commenters */
  viewers: string[] = [];
  /** Evaluate arithmetic formulas on read (off by default: tests pin the stored formula text) */
  evaluateFormulas = false;
  activeSheet: MockSheet | undefined;

  addSheet(name: string): any {
    const sheet = new MockSheet(name, this);
    this.sheets.push(sheet);
    this.activeSheet ??= sheet;
    return sheet;
  }
  getSheets() {
    gasCalls.record("Spreadsheet.getSheets");
    return [...this.sheets];
  }
  getSpreadsheetTimeZone() {
    gasCalls.record("Spreadsheet.getSpreadsheetTimeZone");
    return "America/Chicago";
  }
  getSheetByName(name: string): any {
    return this.sheets.find((s) => s.getName() === name) ?? null;
  }
  getActiveSheet(): any {
    return this.activeSheet!;
  }
  getOwner() {
    gasCalls.record("Spreadsheet.getOwner");
    return this.owner === null ? null : mockUser(this.owner);
  }
  getEditors() {
    gasCalls.record("Spreadsheet.getEditors");
    return this.editors.map(mockUser);
  }
  getViewers() {
    gasCalls.record("Spreadsheet.getViewers");
    return this.viewers.map(mockUser);
  }
  /** Test helper: `dumpCells()` of every sheet, keyed by sheet name */
  dumpSheets(): Record<string, Record<string, Partial<Cell>>> {
    return Object.fromEntries(
      this.sheets.map((sheet) => [sheet.getName(), sheet.dumpCells()]),
    );
  }
  /** Supports "SheetName!A1:B2" like the real API */
  getRange(a1: string): any {
    const [sheetName, range] = a1.split("!");
    const sheet = this.getSheetByName(sheetName);
    if (!sheet) throw new Error(`Range not found: ${a1}`);
    return sheet.getRange(range);
  }
  insertSheet(
    name: string,
    index: number,
    options?: { template?: MockSheet },
  ): any {
    gasCalls.record("Spreadsheet.insertSheet");
    const sheet = new MockSheet(name, this);
    if (options?.template) sheet.copyFrom(options.template);
    this.sheets.splice(index, 0, sheet);
    return sheet;
  }
}

export class MockMenu {
  items: ({ name: string; functionName: string } | "separator")[] = [];
  added = false;
  constructor(readonly name: string) {}
  addItem(name: string, functionName: string) {
    this.items.push({ name, functionName });
    return this;
  }
  addSeparator() {
    this.items.push("separator");
    return this;
  }
  addToUi() {
    this.added = true;
  }
}

export class MockUi {
  menus: MockMenu[] = [];
  alerts: string[] = [];
  createMenu(name: string) {
    const menu = new MockMenu(name);
    this.menus.push(menu);
    return menu;
  }
  alert(message: string) {
    this.alerts.push(message);
  }
  dialogs: { html: string; title: string }[] = [];
  showModalDialog(output: { getContent(): string }, title: string) {
    this.dialogs.push({ html: output.getContent(), title });
  }
}

export class MockSpreadsheetApp {
  ui = new MockUi();
  /** Set false to make getUi() throw (simulates mobile / trigger context) */
  uiAvailable = true;
  activeRange: any;
  constructor(readonly spreadsheet: MockSpreadsheet) {}

  getActiveSpreadsheet() {
    return this.spreadsheet;
  }
  getActiveSheet(): any {
    return this.spreadsheet.getActiveSheet();
  }
  getUi() {
    if (!this.uiAvailable)
      throw new Error("Cannot call SpreadsheetApp.getUi() from this context.");
    return this.ui;
  }
  newTextStyle() {
    const style = { bold: false };
    const builder = {
      setBold(b: boolean) {
        style.bold = b;
        return builder;
      },
      build: () => ({ ...style }),
    };
    return builder;
  }
  setActiveRange(range: any) {
    this.activeRange = range;
    return range;
  }
}
