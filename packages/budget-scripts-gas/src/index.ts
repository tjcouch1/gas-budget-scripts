import { getAppLink, signOutAllDevices, withoutAlerts } from "./api/auth-menu";
import { checkGoogleSignIn } from "./api/sign-in-check";
import { Budgeting } from "./util/budgeting.util";
import { withScriptLock } from "./util/lock.util";
import { Variables } from "./util/variables.util";

// Web App JSON API (web-plan.md section 4.4) and its one-time setup helper
export { doGet, doPost } from "./api/router";
export { setupGenerateApiKey } from "./api/auth";
export { getAppLink, signOutAllDevices } from "./api/auth-menu";
export { checkGoogleSignIn } from "./api/sign-in-check";
export { setupAddOptionalSheetVariables } from "./util/sheet-variables-setup.util";
export { setupAddOptionalGlobalVariables } from "./util/global-variables-setup.util";

/**
 * Functions that can be run from the in-sheet checkbox menu. Looked up by name because the bundle has no
 * `this`-based global lookup and esbuild may rename the underlying functions.
 */
const menuActions = {
  getAndRecordSomeReceiptsNoMark,
  getAndRecordReceiptsNoMark,
  getAndRecordSomeReceiptsAndMark,
  getAndRecordReceiptsAndMark,
  addTransactionSheet,
  addTransactionSheets,
  getAppLink,
  signOutAllDevices,
  checkGoogleSignIn,
} satisfies Record<string, () => unknown>;

type MenuActionName = keyof typeof menuActions;

/** Menu to add to the spreadsheet and to show in the menu bar on desktop */
const menu: {
  [menuName: string]: (
    { name: string; functionName: MenuActionName } | undefined
  )[];
} = {
  Budgeting: [
    {
      name: "Import 50 receipts (no mark)",
      functionName: "getAndRecordSomeReceiptsNoMark",
    },
    {
      name: "Import all receipts (no mark)",
      functionName: "getAndRecordReceiptsNoMark",
    },
    undefined,
    {
      name: "Import 25 receipts and mark",
      functionName: "getAndRecordSomeReceiptsAndMark",
    },
    {
      name: "Import all receipts and mark",
      functionName: "getAndRecordReceiptsAndMark",
    },
    undefined,
    {
      name: "Add one transaction sheet if needed",
      functionName: "addTransactionSheet",
    },
    {
      name: "Add transaction sheets until up-to-date",
      functionName: "addTransactionSheets",
    },
    undefined,
    { name: "Get app link", functionName: "getAppLink" },
    { name: "Sign out all devices", functionName: "signOutAllDevices" },
    { name: "Check Google sign-in", functionName: "checkGoogleSignIn" },
  ],
};

// WARNING: This doesn't seem to run on mobile
export function onOpen() {
  // Set up menu bar items (desktop only)
  try {
    const ui = SpreadsheetApp.getUi();
    Object.entries(menu).forEach(([menuName, menuEntries]) => {
      const uiMenu = ui.createMenu(menuName);
      menuEntries.forEach((menuEntry) => {
        if (menuEntry) uiMenu.addItem(menuEntry.name, menuEntry.functionName);
        else uiMenu.addSeparator();
      });
      if (menuName === "Budgeting")
        uiMenu
          .addSeparator()
          .addItem("Rebuild in-sheet menu", "rebuildInSheetMenu");
      uiMenu.addToUi();
    });
  } catch (e) {
    Logger.log(
      `Error on setting up menu bar items! User may be on mobile. ${e}`,
    );
  }

  // Set up or update the in-sheet menu (desktop and mobile)
  const result = syncInSheetMenu();
  if (result.status === "blocked") Logger.log(result.message);
}

/** Name shown for a separator row of the in-sheet menu */
const MENU_SEPARATOR = "-------";
/** Rows below the menu read to find the leftover rows of an older, longer menu */
const MENU_LEFTOVER_SCAN_ROWS = 20;

/** Rows of the in-sheet menu: a header row per menu, then one row per entry */
function inSheetMenuRows(): { header?: string; name: string }[] {
  return Object.entries(menu).flatMap(([menuName, menuEntries]) => [
    { header: menuName, name: "" },
    ...menuEntries.map((menuEntry) => ({
      name: menuEntry ? menuEntry.name : MENU_SEPARATOR,
    })),
  ]);
}

const isCheckboxValue = (v: unknown) =>
  typeof v === "boolean" || v === "TRUE" || v === "FALSE";

/**
 * Writes the in-sheet menu (at the `Menu` variable) or brings it up to date with `menu`, so
 * existing sheets get new entries. One batched read of the menu block; writes (batched) only when
 * it differs. Touches only the menu block: the header and entry rows (checkbox, name and result
 * columns) plus the leftover entry rows of an older, longer menu, which are cleared. Results next
 * to entries that did not change are kept. If a cell the menu needs holds anything else (e.g. a
 * note typed below the old menu) nothing is written. A first cell holding something other than the
 * menu header means the menu is not there: left alone, as before.
 */
function syncInSheetMenu(): {
  status: "unchanged" | "written" | "blocked" | "not-menu";
  message: string;
} {
  const menuRange = SpreadsheetApp.getActiveSheet().getRange(
    Variables.getVariables().Menu,
  );
  const sheet = menuRange.getSheet();
  const top = menuRange.getRow();
  const left = menuRange.getColumn();
  const rows = inSheetMenuRows();
  // Never read past the sheet's last row (the real API throws for that)
  const readRows = Math.min(
    rows.length + MENU_LEFTOVER_SCAN_ROWS,
    sheet.getMaxRows() - top + 1,
  );
  if (readRows < rows.length)
    return {
      status: "blocked",
      message: `The in-sheet menu needs ${rows.length} rows from the Menu cell down, but the sheet ends sooner. Add rows to the sheet (or move the Menu cell) and reopen the sheet.`,
    };
  const values = sheet.getRange(top, left, readRows, 3).getValues();

  if (values[0][0] !== "" && values[0][0] !== rows[0].header)
    return {
      status: "not-menu",
      message: `The Menu cell holds something other than "${rows[0].header}", so the in-sheet menu was left alone.`,
    };

  // The old block: header rows and checkbox rows with a name, from the top down
  const headers = new Set(rows.flatMap((row) => row.header ?? []));
  let oldLength = 0;
  while (oldLength < values.length) {
    const [a, b] = values[oldLength];
    const isHeader = typeof a === "string" && headers.has(a) && b === "";
    const isEntry = isCheckboxValue(a) && typeof b === "string" && b !== "";
    if (!isHeader && !isEntry) break;
    oldLength += 1;
  }

  const upToDate =
    oldLength === rows.length &&
    rows.every((row, i) =>
      row.header !== undefined
        ? values[i][0] === row.header
        : values[i][1] === row.name,
    );
  if (upToDate)
    return {
      status: "unchanged",
      message: "In-sheet menu is already up to date.",
    };

  // Rows the new menu needs beyond the old block must be empty
  for (let i = oldLength; i < rows.length; i++)
    if (values[i].some((v) => v !== ""))
      return {
        status: "blocked",
        message:
          "The in-sheet menu is out of date, but cells below it are in use. To get the new menu entries, clear the menu cells (from the Menu cell down, three columns wide) and reopen the sheet, or move what is below the menu.",
      };

  const height = Math.max(oldLength, rows.length);
  const block = values.slice(0, height).map((oldRow, i) => {
    const row = rows[i];
    // Leftover row of an old, longer menu
    if (!row) return ["", "", ""];
    const same =
      i < oldLength &&
      (row.header !== undefined
        ? oldRow[0] === row.header
        : isCheckboxValue(oldRow[0]) && oldRow[1] === row.name);
    const result = same ? oldRow[2] : "";
    return row.header !== undefined
      ? [row.header, "", result]
      : [false, row.name, result];
  });

  sheet.getRange(top, left, height, 1).removeCheckboxes();
  sheet.getRange(top, left, height, 3).setValues(block);
  const headerStyle = SpreadsheetApp.newTextStyle().setBold(true).build();
  let r = 0;
  Object.values(menu).forEach((menuEntries) => {
    sheet.getRange(top + r, left).setTextStyle(headerStyle);
    sheet.getRange(top + r + 1, left, menuEntries.length, 1).insertCheckboxes();
    r += 1 + menuEntries.length;
  });
  return { status: "written", message: "In-sheet menu rebuilt." };
}

/**
 * Menu bar "Rebuild in-sheet menu": the manual fallback for `onOpen`'s automatic update. Shows and
 * returns what it did
 */
export function rebuildInSheetMenu(): string {
  const { message } = syncInSheetMenu();
  try {
    SpreadsheetApp.getUi().alert(message);
  } catch (e) {
    Logger.log(`${message} (no UI: ${e})`);
  }
  return message;
}

/** onEdit trigger to be installed to run with user's permissions */
export function onEditInstalled(e: GoogleAppsScript.Events.SheetsOnEdit) {
  // The whole script is loaded and run every edit, so cache busting is useless

  if (e.range.isChecked()) {
    // #region Handle menu checkboxes
    const menuTopLeftRange = SpreadsheetApp.getActiveSheet().getRange(
      Variables.getVariables().Menu,
    );
    const editSheet = e.range.getSheet();
    if (editSheet.getName() === menuTopLeftRange.getSheet().getName()) {
      const menuRowBase = menuTopLeftRange.getRow();
      const menuCheckboxesColumn = menuTopLeftRange.getColumn();
      if (e.range.getColumn() === menuCheckboxesColumn) {
        const menuObjectEntries = Object.entries(menu);
        const numMenuRowsTotal = menuObjectEntries.reduce(
          (currentRowsCount, [, menuEntries]) =>
            currentRowsCount + menuEntries.length,
          menuObjectEntries.length,
        );
        const editRow = e.range.getRow();
        if (
          editRow >= menuRowBase &&
          editRow < menuRowBase + numMenuRowsTotal
        ) {
          // Checked a checkbox in the menu, so run the function
          /** The row of the checked menu item relative to the start of the menu */
          const checkedMenuEntryIndex = editRow - menuRowBase;
          /** The current row to check against the checked row relative to the start of the menu */
          let currentMenuEntryIndex = 0;
          /** The name of the function to run */
          let checkedFunctionName: MenuActionName | "" | undefined;
          menuObjectEntries.some(([, menuEntries]) => {
            currentMenuEntryIndex += 1;
            menuEntries.some((menuEntry) => {
              if (currentMenuEntryIndex === checkedMenuEntryIndex) {
                checkedFunctionName = menuEntry ? menuEntry.functionName : "";
                return true;
              }
              currentMenuEntryIndex += 1;
            });
            // We found the function, so stop looking
            if (checkedFunctionName !== undefined) return true;
          });

          if (checkedFunctionName) {
            // Run the function
            const run: () => unknown = menuActions[checkedFunctionName];
            const result: unknown = withoutAlerts(run);

            // Write the return from the function next to the menu item
            e.range
              .offset(0, 2, 1, 1)
              .setValue(
                typeof result === "object" ? JSON.stringify(result) : result,
              );

            // Uncheck the checkbox. Note: this will not happen if an error occurs
            // to keep a record of the error
            e.range.setValue("FALSE");
          }
        }
      }
    }
    // #endregion

    // #region Not on menu sheet - handle transaction split checkboxes
    else {
      const splitCheckboxesRange =
        Budgeting.getTransactionSplitCheckboxesRange(editSheet);
      if (e.range.getColumn() === splitCheckboxesRange.getColumn()) {
        const editRow = e.range.getRow();
        const checkboxesRowBase = splitCheckboxesRange.getRow();
        if (
          editRow >= checkboxesRowBase &&
          editRow <= splitCheckboxesRange.getLastRow()
        ) {
          // Checked a checkbox in the split checkboxes column, so split the transaction
          /** The row of the checked transaction relative to the start of the transactions */
          const checkedTransactionIndex = editRow - checkboxesRowBase;

          // Hold the script lock so a web app edit or receipt import cannot interleave
          withScriptLock(() => {
            const result = Budgeting.splitTransaction(
              editSheet,
              checkedTransactionIndex,
            );

            // Set selected cell to the cost of the new bottom transaction
            SpreadsheetApp.setActiveRange(
              result.offset(
                result.getNumRows() - 1,
                result.getNumColumns() - 1,
                1,
                1,
              ),
            );

            // Uncheck the checkbox. Note: this will not happen if an error occurs
            // to keep a record of the error
            e.range.setValue("FALSE");
          });
        }
      }
    }
  }
}

// The receipt imports hold the script lock so the scheduled import and a web app sync cannot
// record the same threads twice. If the lock is not free within 30 s they throw (fail loudly).

export function getAndRecordSomeReceiptsNoMark() {
  return withScriptLock(() => Budgeting.getAndRecordReceipts(0, 50, false));
}

export function getAndRecordReceiptsNoMark() {
  return withScriptLock(() =>
    Budgeting.getAndRecordReceipts(null, null, false),
  );
}

export function getAndRecordSomeReceiptsAndMark() {
  return withScriptLock(() => Budgeting.getAndRecordReceipts(0, 25, true));
}

export function getAndRecordReceiptsAndMark() {
  return withScriptLock(() => Budgeting.getAndRecordReceipts(null, null, true));
}

export function addTransactionSheet() {
  const start = Date.now();
  const didAdd = Budgeting.addTransactionSheet();
  const end = Date.now();
  Logger.log(
    `Adding ${didAdd ? "one" : "no"} transaction sheet took ${end - start} ms`,
  );

  return didAdd;
}

export function addTransactionSheets() {
  const start = Date.now();
  const numSheetsAdded = Budgeting.addTransactionSheets();
  const end = Date.now();
  Logger.log(
    `Adding ${numSheetsAdded} transaction sheets took ${end - start} ms`,
  );

  return numSheetsAdded;
}

// Test scripts
export function logTheadById(id: string) {
  Logger.log(GmailApp.getThreadById(id));
}
export function logReceipts(
  start: number | null = 0,
  max: number | null = 10,
  _shouldMarkProcessed = false,
) {
  const threadList = Budgeting.getChaseReceipts(start, max);
  Logger.log(`ThreadList: ${JSON.stringify(threadList)}`);
  //Logger.log(`ThreadInfos: ${JSON.stringify(threadList.threadInfos)}`);
  /* Logger.log(
    `AllReceiptInfos: ${JSON.stringify(threadList.getAllReceiptInfos())}`
  ); */
}
export function logVariables() {
  const start = Date.now();
  Logger.log(Variables.getVariables());
  Logger.log(
    Variables.getSheetVariables(
      SpreadsheetApp.getActiveSpreadsheet().getSheets()[0],
    ),
  );
  const end = Date.now();
  Logger.log(end - start);
}
export function testLogTransactionSheetInfos() {
  Logger.log(JSON.stringify(Budgeting.getTransactionSheetInfos()));
}
export function testRangeCachePerformance() {
  // 150-200ms
  const range = SpreadsheetApp.getActiveSheet().getRange(1, 1, 100, 100);
  // 75-100ms
  range.getValues();
  // 6-8ms
  range.getValues();
  // 4ms
  const rangeDup = SpreadsheetApp.getActiveSheet().getRange(1, 1, 100, 100);
  const start = Date.now();
  // 7ms
  rangeDup.getValues();
  const end = Date.now();
  // 2ms
  const range2 = SpreadsheetApp.getActiveSheet().getRange(101, 101, 100, 101);
  // 45ms
  range2.getValues();
  Logger.log(end - start);
}
export function testSplit() {
  Logger.log(
    JSON.stringify(
      Budgeting.splitTransaction(SpreadsheetApp.getActiveSheet(), 10),
    ),
  );
}

// #region Budget sheet utility functions
const MONTHS = [
  "January",
  "February",
  "March",
  "April",
  "May",
  "June",
  "July",
  "August",
  "September",
  "October",
  "November",
  "December",
];

/**
 * Get the name of the sheet at an offset from the current one
 * @param off number of sheets offset
 * @param _seed functionless parameter that exists to bust Google Sheets' cache
 * for this function's return
 * @returns name of sheet offset from this sheet by `off`
 */
export function sheetNameOffset(off: number, _seed: number) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = ss.getSheets();
  const offInd = ss.getActiveSheet().getIndex() + off;
  for (let i = 0; i < sheets.length; i++) {
    if (sheets[i].getIndex() === offInd) {
      return sheets[i].getName();
    }
  }
  return "No sheet at offset " + off;
}

/**
 * Get the name of the month offset from the input month
 * @param month current month name
 * @param off number of months offset
 * @param _seed functionless parameter that exists to bust Google Sheets' cache
 * for this function's return
 * @returns name of month offset from `month` by `off`
 */
export function getMonthOffset(month: string, off: number, _seed: number) {
  const monthInd = MONTHS.indexOf(month);
  if (monthInd >= 0) {
    return MONTHS[(monthInd + off) % MONTHS.length];
  }
  return "No month named " + month;
}

// #endregion
