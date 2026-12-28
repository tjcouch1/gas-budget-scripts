/* eslint-disable @typescript-eslint/no-explicit-any */
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import {
  addTransactionSheet,
  addVariablesSheet,
  getEnv,
  AnySheet,
  MockRange,
} from "./gas-mocks";

const load = () => import("../src/index");

let main: AnySheet;

beforeEach(() => {
  const env = getEnv();
  // First sheet is the active sheet and hosts the in-sheet menu at A1
  main = env.spreadsheet.addSheet("Main");
  addVariablesSheet(env);
});

describe("onOpen", () => {
  it("builds the menu bar menu", async () => {
    const { onOpen } = await load();
    onOpen();
    const [menu, ...rest] = getEnv().SpreadsheetApp.ui.menus;
    expect(rest).toEqual([]);
    expect(menu.name).toBe("Budgeting");
    expect(menu.added).toBe(true);
    expect(menu.items).toEqual([
      {
        name: "Import 50 receipts (no mark)",
        functionName: "getAndRecordSomeReceiptsNoMark",
      },
      {
        name: "Import all receipts (no mark)",
        functionName: "getAndRecordReceiptsNoMark",
      },
      "separator",
      {
        name: "Import 25 receipts and mark",
        functionName: "getAndRecordSomeReceiptsAndMark",
      },
      {
        name: "Import all receipts and mark",
        functionName: "getAndRecordReceiptsAndMark",
      },
      "separator",
      {
        name: "Add one transaction sheet if needed",
        functionName: "addTransactionSheet",
      },
      {
        name: "Add transaction sheets until up-to-date",
        functionName: "addTransactionSheets",
      },
      "separator",
      { name: "Get app link", functionName: "getAppLink" },
      { name: "Sign out all devices", functionName: "signOutAllDevices" },
      { name: "Check Google sign-in", functionName: "checkGoogleSignIn" },
      "separator",
      { name: "Rebuild in-sheet menu", functionName: "rebuildInSheetMenu" },
    ]);
  });

  it("fills in the in-sheet menu with a bold header, checkboxes and names", async () => {
    const { onOpen } = await load();
    onOpen();
    expect(main.getRange("A1").getValue()).toBe("Budgeting");
    expect(main.textStyles).toHaveLength(1);
    expect(main.textStyles[0].style).toEqual({ bold: true });
    expect(main.getRange("A2:A9").getValues()).toEqual(Array(8).fill([false]));
    expect(
      main
        .getRange("B2:B9")
        .getValues()
        .map(([v]) => v),
    ).toEqual([
      "Import 50 receipts (no mark)",
      "Import all receipts (no mark)",
      "-------",
      "Import 25 receipts and mark",
      "Import all receipts and mark",
      "-------",
      "Add one transaction sheet if needed",
      "Add transaction sheets until up-to-date",
    ]);
  });

  it("does not overwrite an already-filled menu", async () => {
    main.seed("A1", [["Existing"]]);
    const { onOpen } = await load();
    onOpen();
    expect(main.getRange("A1").getValue()).toBe("Existing");
    expect(main.getRange("B2").getValue()).toBe("");
  });

  it("still builds the in-sheet menu when the UI is unavailable (mobile)", async () => {
    const env = getEnv();
    env.SpreadsheetApp.uiAvailable = false;
    const { onOpen } = await load();
    onOpen();
    expect(main.getRange("A1").getValue()).toBe("Budgeting");
    expect(
      env.logs.some((l) => String(l).includes("User may be on mobile")),
    ).toBe(true);
  });
});

describe("onEditInstalled - menu checkboxes", () => {
  /** Build an edit event for the cell at A1 notation on a sheet */
  const edit = (sheet: AnySheet, a1: string, checked = true) => {
    const range = sheet.getRange(a1);
    range.setValue(checked);
    return { range } as unknown as GoogleAppsScript.Events.SheetsOnEdit;
  };

  it("runs the checked menu function, writes its result and unchecks the box", async () => {
    const env = getEnv();
    const { onOpen, onEditInstalled } = await load();
    onOpen();
    onEditInstalled(edit(main, "A2"));
    expect(env.GmailApp.searches).toEqual([
      expect.objectContaining({ start: 0, max: 50 }),
    ]);
    // Result ({}) is written 2 columns right as JSON; box is reset to "FALSE"
    expect(main.getRange("C2").getValue()).toBe("{}");
    expect(main.getRange("A2").getValue()).toBe("FALSE");
  });

  it.each([
    ["A2", 0, 50],
    ["A3", undefined, undefined],
    ["A5", 0, 25],
    ["A6", undefined, undefined],
  ])(
    "row %s dispatches to the right receipt import",
    async (cell, start, max) => {
      const env = getEnv();
      const { onOpen, onEditInstalled } = await load();
      onOpen();
      onEditInstalled(edit(main, cell));
      expect(env.GmailApp.searches).toHaveLength(1);
      expect(env.GmailApp.searches[0].start).toBe(start);
      expect(env.GmailApp.searches[0].max).toBe(max);
    },
  );

  it("does nothing for the separator rows", async () => {
    const env = getEnv();
    const { onOpen, onEditInstalled } = await load();
    onOpen();
    onEditInstalled(edit(main, "A4"));
    expect(env.GmailApp.searches).toEqual([]);
    expect(main.getRange("A4").getValue()).toBe(true);
  });

  it("does nothing when the box is unchecked or the edit is outside the menu", async () => {
    const env = getEnv();
    const { onOpen, onEditInstalled } = await load();
    onOpen();
    onEditInstalled(edit(main, "A2", false));
    onEditInstalled(edit(main, "B2")); // wrong column, value true but not in checkbox column
    onEditInstalled(edit(main, "A20")); // below the menu
    expect(env.GmailApp.searches).toEqual([]);
  });

  it("runs the add-transaction-sheet actions and writes their return value", async () => {
    const env = getEnv();
    env.spreadsheet.addSheet("Template");
    addTransactionSheet(env, "2/18/24 - 3/2/24");
    const { onOpen, onEditInstalled } = await load();
    onOpen();
    // Far in the future so a sheet is needed. Fake only Date.now/new Date via vi
    vi.useFakeTimers();
    vi.setSystemTime(new Date("2024-03-10T12:00:00Z"));
    try {
      onEditInstalled(edit(main, "A8"));
      expect(main.getRange("C8").getValue()).toBe(true);
      expect(env.spreadsheet.getSheetByName("3/3/24 - 3/16/24")).not.toBeNull();
      // Check the "until up-to-date" action: already caught up through 3/16
      onEditInstalled(edit(main, "A9"));
      expect(main.getRange("C9").getValue()).toBe(0);
    } finally {
      vi.useRealTimers();
    }
  });

  it("leaves the checkbox checked if the action throws", async () => {
    const { onOpen, onEditInstalled } = await load();
    onOpen();
    // No transaction sheets -> addTransactionSheet throws
    expect(() => onEditInstalled(edit(main, "A8"))).toThrow(
      "No transaction sheets found in order to add more",
    );
    expect(main.getRange("A8").getValue()).toBe(true);
  });
});

describe("onEditInstalled - split checkboxes", () => {
  const D = new Date("2024-02-20T12:00:00Z");

  it("splits the transaction in the checked row and selects the new cost cell", async () => {
    const env = getEnv();
    const sheet = addTransactionSheet(env, "2/18/24 - 3/2/24");
    sheet.seed("A5", [
      [D, "Store", 5],
      [D, "Other", 6],
    ]);
    sheet.getRange("G5").setValue(true);
    const { onEditInstalled } = await load();
    onEditInstalled({
      range: sheet.getRange("G5"),
    } as unknown as GoogleAppsScript.Events.SheetsOnEdit);

    expect(sheet.getRange("B5:C6").getValues()).toEqual([
      ["Store | ", "=5-R[1]C[0]"],
      ["Store | ", "=1.0825*(0)"],
    ]);
    const active = env.SpreadsheetApp.activeRange!;
    expect([active.getRow(), active.getColumn()]).toEqual([6, 3]);
    expect(sheet.getRange("G5").getValue()).toBe("FALSE");
  });

  it("ignores checked cells outside the split checkbox column or rows", async () => {
    const env = getEnv();
    const sheet = addTransactionSheet(env, "2/18/24 - 3/2/24", { max: 3 });
    sheet.seed("A5", [[D, "Store", 5]]);
    sheet.getRange("H5").setValue(true);
    sheet.getRange("G20").setValue(true);
    const { onEditInstalled } = await load();
    for (const a1 of ["H5", "G20"])
      onEditInstalled({
        range: sheet.getRange(a1),
      } as unknown as GoogleAppsScript.Events.SheetsOnEdit);
    expect(sheet.getRange("C5").getValue()).toBe(5);
    expect(env.SpreadsheetApp.activeRange).toBeUndefined();
  });
});

describe("addTransactionSheet / addTransactionSheets exports", () => {
  it("log how long they took and return the results", async () => {
    const env = getEnv();
    env.spreadsheet.addSheet("Template");
    addTransactionSheet(env, "2/18/24 - 3/2/24");
    vi.useFakeTimers();
    vi.setSystemTime(new Date("2024-03-01T12:00:00Z"));
    try {
      const { addTransactionSheet: add, addTransactionSheets: addAll } =
        await load();
      expect(add()).toBe(false);
      expect(addAll()).toBe(0);
      expect(
        env.logs.some((l) =>
          /^Adding no transaction sheet took \d+ ms$/.test(String(l)),
        ),
      ).toBe(true);
      expect(
        env.logs.some((l) =>
          /^Adding 0 transaction sheets took \d+ ms$/.test(String(l)),
        ),
      ).toBe(true);
    } finally {
      vi.useRealTimers();
    }
  });
});

describe("script lock for existing entry points", () => {
  it.each([
    "getAndRecordSomeReceiptsNoMark",
    "getAndRecordReceiptsNoMark",
    "getAndRecordSomeReceiptsAndMark",
    "getAndRecordReceiptsAndMark",
  ] as const)(
    "%s waits for the script lock (30 s) and releases it",
    async (name) => {
      const env = getEnv();
      const mod = await load();
      expect(mod[name]()).toEqual({});
      expect(env.GmailApp.searches).toHaveLength(1);
      expect(env.LockService.scriptLock.calls).toEqual([
        "waitLock:30000",
        "release",
      ]);
      expect(env.LockService.scriptLock.held).toBe(false);
    },
  );

  it("the scheduled import fails loudly without importing when the lock is held elsewhere", async () => {
    const env = getEnv();
    env.LockService.scriptLock.contended = true;
    const { getAndRecordSomeReceiptsAndMark } = await load();
    expect(() => getAndRecordSomeReceiptsAndMark()).toThrow(/Lock timeout/);
    expect(env.GmailApp.searches).toEqual([]);
  });

  it("releases the lock when the import throws", async () => {
    const env = getEnv();
    env.GmailApp.search = () => {
      throw new Error("Gmail down");
    };
    const { getAndRecordReceiptsAndMark } = await load();
    expect(() => getAndRecordReceiptsAndMark()).toThrow("Gmail down");
    expect(env.LockService.scriptLock.calls).toEqual([
      "waitLock:30000",
      "release",
    ]);
  });

  it("the split checkbox splits under the script lock and releases it, also on error", async () => {
    const env = getEnv();
    const sheet = addTransactionSheet(env, "2/18/24 - 3/2/24");
    sheet.seed("A5", [[new Date("2024-02-20T12:00:00Z"), "Store", 5]]);
    const { onEditInstalled } = await load();
    const check = (a1: string) => {
      sheet.getRange(a1).setValue(true);
      onEditInstalled({
        range: sheet.getRange(a1),
      } as unknown as GoogleAppsScript.Events.SheetsOnEdit);
    };
    check("G5");
    expect(sheet.getRange("C5").getValue()).toBe("=5-R[1]C[0]");
    expect(env.LockService.scriptLock.calls).toEqual([
      "waitLock:30000",
      "release",
    ]);
    // Empty row: the split throws, the box stays checked, the lock is still released
    expect(() => check("G9")).toThrow(/has no content/);
    expect(sheet.getRange("G9").getValue()).toBe(true);
    expect(env.LockService.scriptLock.calls.slice(2)).toEqual([
      "waitLock:30000",
      "release",
    ]);
    expect(env.LockService.scriptLock.held).toBe(false);
  });
});

/** The names of the in-sheet menu as onOpen wrote it before "Get app link" existed */
const OLD_MENU_NAMES = [
  "Import 50 receipts (no mark)",
  "Import all receipts (no mark)",
  "-------",
  "Import 25 receipts and mark",
  "Import all receipts and mark",
  "-------",
  "Add one transaction sheet if needed",
  "Add transaction sheets until up-to-date",
];
const NEW_MENU_NAMES = [
  ...OLD_MENU_NAMES,
  "-------",
  "Get app link",
  "Sign out all devices",
  "Check Google sign-in",
];

describe("in-sheet menu stays in sync with the menu definition", () => {
  /** Lays out a menu block like onOpen writes it, with an earlier result in C2 */
  function seedMenu(names: string[]) {
    main.seed("A1", [["Budgeting"]]);
    main.seed(
      "A2",
      names.map(() => [false]),
    );
    main.seed(
      "B2",
      names.map((name) => [name]),
    );
    main.seed("C2", [["{}"]]);
  }
  const names = () =>
    main
      .getRange("B2:B13")
      .getValues()
      .map(([v]: unknown[]) => v);

  /** Spies on every write method of the mock ranges */
  function spyWrites() {
    return [
      "setValues",
      "setValue",
      "insertCheckboxes",
      "removeCheckboxes",
      "setTextStyle",
      "clearContent",
    ].map((method) => vi.spyOn(MockRange.prototype as any, method));
  }

  afterEach(() => vi.restoreAllMocks());

  it("a new sheet gets every entry, a bold header and checkboxes", async () => {
    const { onOpen } = await load();
    onOpen();
    expect(names()).toEqual(NEW_MENU_NAMES);
    expect(main.getRange("A2:A13").getValues()).toEqual(
      Array(12).fill([false]),
    );
    expect(main.textStyles.map((t: any) => t.style)).toEqual([{ bold: true }]);
  });

  it("extends an old, shorter menu in place, keeping earlier results and everything outside it", async () => {
    seedMenu(OLD_MENU_NAMES);
    main.seed("D2", [["my note"]]);
    main.seed("A15", [["below"]]);
    const { onOpen } = await load();
    onOpen();
    expect(main.getRange("A1").getValue()).toBe("Budgeting");
    expect(names()).toEqual(NEW_MENU_NAMES);
    expect(main.getRange("A2:A13").getValues()).toEqual(
      Array(12).fill([false]),
    );
    expect(main.getRange("C2").getValue()).toBe("{}");
    expect(main.getRange("D2").getValue()).toBe("my note");
    expect(main.getRange("A14:C15").getValues()).toEqual([
      ["", "", ""],
      ["below", "", ""],
    ]);
  });

  it("clears the leftover rows of an old, longer menu, only inside its block", async () => {
    seedMenu([...NEW_MENU_NAMES, "Removed item", "Another removed item"]);
    main.seed("C14", [["old result"]]);
    main.seed("A16", [["below"]]);
    main.seed("D14", [["beside"]]);
    const { onOpen } = await load();
    onOpen();
    expect(names()).toEqual(NEW_MENU_NAMES);
    expect(main.getRange("A14:C15").getValues()).toEqual([
      ["", "", ""],
      ["", "", ""],
    ]);
    expect(main.getRange("A16").getValue()).toBe("below");
    expect(main.getRange("D14").getValue()).toBe("beside");
  });

  it("replaces renamed entries and clears their stale results", async () => {
    const renamed = [...NEW_MENU_NAMES];
    renamed[9] = "Web app link (old name)";
    seedMenu(renamed);
    main.seed("C11", [["stale"]]);
    const { onOpen } = await load();
    onOpen();
    expect(names()).toEqual(NEW_MENU_NAMES);
    expect(main.getRange("C11").getValue()).toBe("");
    expect(main.getRange("C2").getValue()).toBe("{}");
  });

  it("reads the menu block once and writes nothing when it is up to date", async () => {
    const { onOpen } = await load();
    onOpen();
    main.seed("C11", [["https://app.example.com/#gas=x"]]);
    const reads = vi.spyOn(MockRange.prototype as any, "getValues");
    const writes = spyWrites();
    onOpen();
    for (const spy of writes) expect(spy).not.toHaveBeenCalled();
    const menuReads = reads.mock.instances.filter(
      (range: any) => range.getSheet() === main,
    );
    expect(menuReads).toHaveLength(1);
    expect(main.getRange("C11").getValue()).toBe(
      "https://app.example.com/#gas=x",
    );
  });

  it("writes an out-of-date menu in one batch", async () => {
    seedMenu(OLD_MENU_NAMES);
    const { onOpen } = await load();
    const [setValues] = spyWrites();
    onOpen();
    expect(
      setValues.mock.instances.filter((r: any) => r.getSheet() === main),
    ).toHaveLength(1);
  });

  it("does not touch the block when a cell it would need holds something else", async () => {
    const env = getEnv();
    seedMenu(OLD_MENU_NAMES);
    main.seed("B11", [["Groceries list"]]);
    const before = main.getRange("A1:C14").getValues();
    const { onOpen } = await load();
    onOpen();
    expect(main.getRange("A1:C14").getValues()).toEqual(before);
    expect(
      env.logs.some((l) => String(l).includes("clear the menu cells")),
    ).toBe(true);
  });

  it("writes the menu on a sheet that ends right below it (never reads past the last row)", async () => {
    main.maxRows = NEW_MENU_NAMES.length + 1;
    const { onOpen } = await load();
    onOpen();
    expect(names()).toEqual(NEW_MENU_NAMES);
    expect(getEnv().logs.some((l) => String(l).includes("onOpen"))).toBe(false);
  });

  it("reports a sheet too short for the new menu without throwing or writing", async () => {
    seedMenu(OLD_MENU_NAMES);
    main.maxRows = OLD_MENU_NAMES.length + 1;
    const before = main.getRange(1, 1, main.maxRows, 3).getValues();
    const { rebuildInSheetMenu } = await load();
    expect(rebuildInSheetMenu()).toMatch(/clear the menu cells|add rows/i);
    expect(main.getRange(1, 1, main.maxRows, 3).getValues()).toEqual(before);
  });

  it("the desktop item Rebuild in-sheet menu updates the block and reports what it did", async () => {
    const env = getEnv();
    seedMenu(OLD_MENU_NAMES);
    const { rebuildInSheetMenu } = await load();
    expect(rebuildInSheetMenu()).toBe("In-sheet menu rebuilt.");
    expect(names()).toEqual(NEW_MENU_NAMES);
    expect(rebuildInSheetMenu()).toBe("In-sheet menu is already up to date.");
    // Back to the old, shorter menu with a note where the new rows go
    main.seed("A10", [
      ["", ""],
      ["", ""],
      ["", "x"],
    ]);
    expect(rebuildInSheetMenu()).toMatch(/clear the menu cells/);
    expect(env.SpreadsheetApp.ui.alerts).toHaveLength(3);
  });

  it("the new rows run Get app link and Sign out all devices and write their result next to the name", async () => {
    const env = getEnv();
    seedMenu(OLD_MENU_NAMES);
    // A UI is there (desktop), but the result belongs in the cell: a message box would pause the
    // script until someone closes it, before the cell is written
    env.PropertiesService.scriptProperties.setProperty(
      "APP_URL",
      "https://app.example.com/budget/",
    );
    env.PropertiesService.scriptProperties.setProperty(
      "WEB_APP_URL",
      "https://script.google.com/macros/s/abc/exec",
    );
    const { onOpen, onEditInstalled } = await load();
    onOpen();
    const edit = (a1: string) => {
      main.getRange(a1).setValue(true);
      onEditInstalled({
        range: main.getRange(a1),
      } as unknown as GoogleAppsScript.Events.SheetsOnEdit);
    };
    edit("A11");
    expect(main.getRange("C11").getValue()).toBe(
      `https://app.example.com/budget/#gas=${encodeURIComponent("https://script.google.com/macros/s/abc/exec")}
` +
        "Budget script ID …abc. Only use the sign-in link from your own budget sheet. A bad link could let someone act on your behalf.",
    );
    expect(main.getRange("A11").getValue()).toBe("FALSE");
    edit("A12");
    expect(main.getRange("C12").getValue()).toMatch(
      /^Signed out all devices at \d{4}-\d{2}-\d{2} \d{2}:\d{2}$/,
    );
    expect(
      env.PropertiesService.scriptProperties.getProperty("AUTH_EPOCH"),
    ).toBe("2");
    edit("A13");
    expect(main.getRange("C13").getValue()).toMatch(/^Google sign-in check/);
    expect(main.getRange("A13").getValue()).toBe("FALSE");
    expect(env.SpreadsheetApp.ui.alerts).toEqual([]);
    // The menu bar still shows message boxes afterwards
    (await load()).getAppLink();
    expect(env.SpreadsheetApp.ui.alerts).toHaveLength(1);
  });

  it("an in-sheet item that fails keeps its box checked, and message boxes work again after it", async () => {
    const env = getEnv();
    seedMenu(OLD_MENU_NAMES);
    env.ScriptApp.requireAllScopes = () => {
      throw new Error("Authorization is required");
    };
    const { onOpen, onEditInstalled, getAppLink } = await load();
    onOpen();
    main.getRange("A13").setValue(true);
    expect(() =>
      onEditInstalled({
        range: main.getRange("A13"),
      } as unknown as GoogleAppsScript.Events.SheetsOnEdit),
    ).toThrow("Authorization is required");
    expect(main.getRange("A13").getValue()).toBe(true);
    getAppLink();
    expect(env.SpreadsheetApp.ui.alerts).toHaveLength(1);
  });
});
