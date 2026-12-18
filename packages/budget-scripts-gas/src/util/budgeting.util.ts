import { assignRowsToSheets, buildSplitChildName } from "@budget/shared";
import { ReceiptInfoBase } from "../models/receipt-info.model";
import { ThreadList } from "../models/thread-list.model";
import { toA1 } from "./a1.util";
import { getReceiptSearchQuery } from "./receipt-rules.util";
import { Util } from "./util";
import { Variables } from "./variables.util";
/** Sheet that has transactions on it and info about it */
type TransactionSheetInfo = {
  sheet: GoogleAppsScript.Spreadsheet.Sheet;
  /** `sheet.getName()`, read once */
  name: string;
  startDate: Date;
  endDate: Date;
  /**
   * Transaction receipt infos that should be added to this sheet.
   *
   * Does NOT represent the present receipts
   */
  receiptInfosToAdd: ReceiptInfoBase[];
};

/**
 * TJ Gmail search query for receipt email threads, from the ReceiptRules senders (or the built-in
 * defaults). Throws when the ReceiptRules variable is invalid
 */
function getTJGmailSearchQuery() {
  return getReceiptSearchQuery();
}

/** RegExp pattern matching to transaction sheet name
 *
 * Named groups: `start`, `end` (dates)
 */
const transactionSheetNameRegex = /(?<start>\S+)\s*-\s*(?<end>\S+)/;

/** Cache for GmailLabels */
const labelCache = {};

/**
 * Get or create a label
 *
 * @param name name of the label to get. Defaults to "Receipts/Scripted"
 *
 * @returns Gmail label object
 *
 * Note: this function is memoized. Feel free to call it as many times as desired
 */
function getGmailLabel(
  name = "Receipts/Scripted",
): GoogleAppsScript.Gmail.GmailLabel {
  if (labelCache[name]) return labelCache[name];

  let label = GmailApp.getUserLabelByName(name);
  if (!label) label = GmailApp.createLabel(name);

  labelCache[name] = label;

  return label;
}

/** Max threads the Gmail batch APIs (`addToThreads`, `moveThreadsToArchive`) accept per call */
const GMAIL_BATCH_SIZE = 100;

/** Calls `fn` with consecutive chunks of at most `GMAIL_BATCH_SIZE` threads */
function forEachThreadChunk(
  threads: GoogleAppsScript.Gmail.GmailThread[],
  fn: (chunk: GoogleAppsScript.Gmail.GmailThread[]) => void,
) {
  for (let i = 0; i < threads.length; i += GMAIL_BATCH_SIZE)
    fn(threads.slice(i, i + GMAIL_BATCH_SIZE));
}

/** Adds the label (created on first use) to all the threads, in batches. Does nothing for no threads */
function addLabelToThreads(
  labelName: string,
  threads: GoogleAppsScript.Gmail.GmailThread[],
) {
  if (threads.length === 0) return;
  const label = getGmailLabel(labelName);
  forEachThreadChunk(threads, (chunk) => label.addToThreads(chunk));
}

/**
 * Marks threads as processed by these receipt-recording scripts using the Gmail batch APIs
 * (web-plan.md section 4.2):
 * - `Receipts/Scripted` on every thread, so later searches skip them
 * - `Receipts` + archive on valid receipt threads
 * - `Receipts/Error` on errored threads (left in the inbox so the user sees them)
 * - `Receipts/Ignored` on threads with no receipts and no errors (left in the inbox)
 */
function markThreadsProcessed(
  valid: GoogleAppsScript.Gmail.GmailThread[],
  errored: GoogleAppsScript.Gmail.GmailThread[],
  ignored: GoogleAppsScript.Gmail.GmailThread[],
) {
  Logger.log(
    `Marking threads processed! Valid: ${valid.length}, errored: ${errored.length}, ignored: ${ignored.length}`,
  );

  addLabelToThreads("Receipts/Scripted", [...valid, ...errored, ...ignored]);
  addLabelToThreads("Receipts", valid);
  forEachThreadChunk(valid, (chunk) => GmailApp.moveThreadsToArchive(chunk));
  addLabelToThreads("Receipts/Error", errored);
  addLabelToThreads("Receipts/Ignored", ignored);
}

/**
 * Get receipt info for all unprocessed Chase emails in the inbox
 *
 * @param start index of starting thread in the query to get email threads. Set this and max to null to get all. Defaults to 0
 * @param max max number of threads from which to get receipts. Set this and start to null to get all. Defaults to 10
 *
 * @returns receipt stuff - threads and receipt info for all unprocessed Chase emails
 */
export function getChaseReceipts(
  start: number | null = 0,
  max: number | null = 10,
): ThreadList {
  // Query Gmail for receipt emails
  const threads =
    start !== null && max !== null
      ? GmailApp.search(getTJGmailSearchQuery(), start, max)
      : GmailApp.search(getTJGmailSearchQuery());

  return new ThreadList(threads);
}

/**
 * Get range on sheet starting at top left with the provided number of columns and the
 * number of max transactions rows
 * @param sheet
 * @param a1NotationTopLeft top left in A1 notation
 * @param numColumns number of columns in the range
 * @returns range at top left with numColumns and max transaction rows
 */
function getTransactionSizeRange(
  sheet: GoogleAppsScript.Spreadsheet.Sheet,
  a1NotationTopLeft: string,
  numColumns: number,
) {
  // Get top left of range
  const topLeftRange = sheet.getRange(a1NotationTopLeft);
  // Expand to size of all transactions
  const transactionSizeRange = topLeftRange.offset(
    0,
    0,
    Variables.getSheetVariables(sheet).TransactionsMax,
    numColumns,
  );
  return transactionSizeRange;
}

/**
 * Get full range of all transaction rows in a sheet. Contains only date, name, and cost columns
 * @param sheet
 */
function getTransactionsRange(sheet: GoogleAppsScript.Spreadsheet.Sheet) {
  // Get transactions on sheet with date, name, cost columns
  return getTransactionSizeRange(
    sheet,
    Variables.getSheetVariables(sheet).TransactionsStart,
    3,
  );
}

/**
 * The transaction sheets found by the first `getTransactionSheetInfos` call of this execution (the
 * sheet list is read once per execution). Busted when this code inserts a sheet, and by
 * `bustSpreadsheetCaches`
 */
let transactionSheetsCache:
  Omit<TransactionSheetInfo, "receiptInfosToAdd">[] | undefined;

/**
 * Forgets the sheet list and time zone read earlier in this execution. Every real GAS execution
 * starts with empty module caches; the web API calls this first anyway so code that runs several
 * requests in one process (tests, the local demo backend) behaves the same
 */
export function bustSpreadsheetCaches() {
  transactionSheetsCache = undefined;
  timeZoneCache = undefined;
}

let timeZoneCache: string | undefined;

/** The spreadsheet's time zone, read once per execution */
export function getSpreadsheetTimeZone(): string {
  timeZoneCache ??=
    SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
  return timeZoneCache;
}

/**
 * Returns an array of all sheets that have transactions on them according to the sheet name
 * along with the start and end dates for each sheet
 *
 * NOTE: each transaction sheet comes with an empty array `receiptInfosToAdd` for adding stuff into later
 */
export function getTransactionSheetInfos(): TransactionSheetInfo[] {
  if (!transactionSheetsCache) {
    transactionSheetsCache = [];
    SpreadsheetApp.getActiveSpreadsheet()
      .getSheets()
      .forEach((sheet) => {
        const name = sheet.getName();
        const matches = transactionSheetNameRegex.exec(name);
        if (matches && matches.length === 3 && matches.groups) {
          const startDate = new Date(
            Date.parse(`${matches.groups.start} 00:00:00.000 GMT-06:00`),
          );
          const endDate = new Date(
            Date.parse(`${matches.groups.end} 23:59:59.999 GMT-06:00`),
          );
          transactionSheetsCache!.push({ sheet, name, startDate, endDate });
        }
      });
  }
  // Fresh objects every call: callers sort the array and fill receiptInfosToAdd
  return transactionSheetsCache.map(({ sheet, name, startDate, endDate }) => ({
    sheet,
    name,
    startDate: new Date(startDate.getTime()),
    endDate: new Date(endDate.getTime()),
    receiptInfosToAdd: [],
  }));
}

/**
 * Compares transactionSheetInfos by startDate in descending order
 *
 * Used in [`Array.prototype.sort`](https://developer.mozilla.org/en-US/docs/Web/JavaScript/Reference/Global_Objects/Array/sort)
 */
function compareTransactionSheetInfosByStartDateDescending(
  a: TransactionSheetInfo,
  b: TransactionSheetInfo,
) {
  if (a.startDate > b.startDate) return -1;
  if (Util.areDatesEqual(a.startDate, b.startDate)) return 0;
  return 1;
}

/**
 * Adds a new transaction sheet if needed to catch up to current date
 *
 * @returns true if added a new sheet, false otherwise
 */
export function addTransactionSheet() {
  /**
   * All transaction sheets for this spreadsheet in date-descending order
   * to make sure we don't duplicate date ranges
   */
  const transactionSheetInfos = getTransactionSheetInfos().sort(
    compareTransactionSheetInfosByStartDateDescending,
  );
  if (transactionSheetInfos.length < 1)
    throw new Error("No transaction sheets found in order to add more");

  const latestTransactionSheetInfo = transactionSheetInfos[0];

  const doesNeedNewTransactionSheet =
    new Date() > latestTransactionSheetInfo.endDate;

  // Stop if we don't need to make any new transaction sheets
  if (!doesNeedNewTransactionSheet) return false;

  // Add 12 hours to get to the next day mid-day to avoid problems with daylight saving time
  const newStartDate = new Date(latestTransactionSheetInfo.endDate);
  newStartDate.setHours(newStartDate.getHours() + 12);
  // Add pay period days minus one plus 12 hours to get to the mid-day of the last day to
  // avoid problems with daylight saving time
  const newEndDate = new Date(latestTransactionSheetInfo.endDate);
  newEndDate.setDate(
    newEndDate.getDate() + Variables.getVariables().PayPeriodDays - 1,
  );
  newEndDate.setHours(newEndDate.getHours() + 12);

  // Determine if this is a gap period (for now, strictly by 28 pay periods per year)
  // TODO: Improve gap period calculation?
  const isGapPeriod =
    transactionSheetInfos.length >= 14 &&
    transactionSheetInfos[13].sheet.getName().includes("(Gap)");

  /** New transaction sheet name MM/DD/YY - MM/DD/YY (Gap) */
  const newSheetName = `${
    newStartDate.getMonth() + 1
  }/${newStartDate.getDate()}/${newStartDate
    .getFullYear()
    .toString()
    .substring(2, 4)} - ${
    newEndDate.getMonth() + 1
  }/${newEndDate.getDate()}/${newEndDate
    .getFullYear()
    .toString()
    .substring(2, 4)}${isGapPeriod ? " (Gap)" : ""}`;

  // Duplicate the template and update its name
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const templateSheet = spreadsheet.getSheetByName(
    Variables.getVariables().TemplateName,
  );
  if (!templateSheet)
    throw new Error(
      `${
        Variables.getVariables().TemplateName
      } sheet not found! Cannot duplicate to create sheet ${newSheetName}.`,
    );

  const newSheet = spreadsheet.insertSheet(
    newSheetName,
    // Insert the sheet before the latest transaction sheet
    latestTransactionSheetInfo.sheet.getIndex() - 1,
    {
      template: templateSheet,
    },
  );
  // The sheet list changed
  transactionSheetsCache = undefined;

  // Color the tab if it's a gap period to indicate it needs review
  if (isGapPeriod) newSheet.setTabColor("#E8A9CA");
  return true;
}

/**
 * Adds new transaction sheets as needed until caught up to current date
 *
 * @returns number of sheets added
 */
export function addTransactionSheets() {
  let numSheetsAdded = 0;
  while (addTransactionSheet()) {
    numSheetsAdded += 1;
  }
  return numSheetsAdded;
}

/**
 * Get the next open transaction row range (with number of rows of `transactionCount`)
 * on the given sheet - date, name, cost
 *
 * First transaction row in the returned range is the first empty row after all currently
 * filled transaction rows. Skips empty rows between filled rows.
 *
 * @param sheet
 * @param transactionsCount number of transactions to get in the range (number of rows)
 */
function getNextOpenTransactionRange(
  sheet: GoogleAppsScript.Spreadsheet.Sheet,
  transactionsCount: number,
) {
  return getNextOpenTransactionSlot(sheet, transactionsCount).range;
}

/**
 * `getNextOpenTransactionRange` plus the 0-based index (from TransactionsStart) of its first row
 *
 * @param sheet
 * @param transactionsCount number of transactions to get in the range (number of rows)
 */
function getNextOpenTransactionSlot(
  sheet: GoogleAppsScript.Spreadsheet.Sheet,
  transactionsCount: number,
) {
  const transactionsRange = getTransactionsRange(sheet);
  const transactionsMax = Variables.getSheetVariables(sheet).TransactionsMax;
  const transactionsValues = transactionsRange.getValues();

  // Get first row after last non-empty transaction row index from first transaction row on this sheet
  let firstEmptyTransactionIndex = transactionsMax - 1;
  // Backtrack up the transaction rows until we find a row with something in it
  while (
    firstEmptyTransactionIndex >= 0 &&
    transactionsValues[firstEmptyTransactionIndex].every(
      (value) => value === "",
    )
  )
    // This row is filled, so try the previous row until there are no more available rows
    firstEmptyTransactionIndex -= 1;
  // Add one to go to the first empty row
  firstEmptyTransactionIndex += 1;

  if (
    firstEmptyTransactionIndex >= 0 &&
    firstEmptyTransactionIndex + transactionsCount > transactionsMax
  )
    // We didn't find enough empty rows. Throw
    throw new Error(
      `There are not enough empty transaction rows in sheet ${sheet.getName()} to get ${transactionsCount} transaction rows! First empty transaction row: ${
        transactionsRange.getRow() + firstEmptyTransactionIndex
      }. TransactionsMax: ${transactionsMax}. Last transaction row: ${transactionsRange.getLastRow()}`,
    );

  return {
    range: transactionsRange.offset(
      firstEmptyTransactionIndex,
      0,
      transactionsCount,
      3,
    ),
    firstIndex: firstEmptyTransactionIndex,
  };
}

/**
 * Record receipt info in the given sheet
 *
 * Note: This does NOT check the receipt infos to make sure they should go on the given sheet
 *
 * @param sheet
 * @param receiptInfos
 * @param onRecorded called with the 0-based index (from TransactionsStart) of the first row written
 * @returns number of receipts added to the sheet
 */
function recordReceiptsOnSheet(
  sheet: GoogleAppsScript.Spreadsheet.Sheet,
  receiptInfos: ReceiptInfoBase[],
  onRecorded?: (firstRowIndex: number) => void,
) {
  // Get a range of enough empty transaction rows to put the receipts in
  const { range, firstIndex } = getNextOpenTransactionSlot(
    sheet,
    receiptInfos.length,
  );
  onRecorded?.(firstIndex);

  // Record the receipt info in the range
  range.setValues(
    receiptInfos.map((receiptInfo) => [
      receiptInfo.date,
      receiptInfo.name,
      receiptInfo.cost,
    ]),
  );

  // Get the metadata range for these receipts
  const metadataRange = getTransactionMetadataRange(range);

  // Record the receipt metadata info in the range
  metadataRange.setValues(
    receiptInfos.map((receiptInfo) => [receiptInfo.category, receiptInfo.type]),
  );

  // Mark receipt errors and notes. Only the cells listed here change: other cells in the rows keep
  // whatever note and background they had, so the writes go to exactly these cells in batches
  // (one setNotes per run of consecutive noted rows, one RangeList.setBackground per color)
  const firstRow = range.getRow();
  const nameColumn = range.getColumn() + 1;
  const costColumn = range.getColumn() + 2;
  /** A1 notations of the cells to color, by color */
  const cellsByBackground = new Map<string, string[]>();
  const addBackground = (color: string, row: number, column: number) => {
    const cells = cellsByBackground.get(color) ?? [];
    cells.push(toA1(row, column));
    cellsByBackground.set(color, cells);
  };
  /** Name cell note per receipt index; undefined when the receipt has no note */
  const notes: (string | undefined)[] = receiptInfos.map((receiptInfo, i) => {
    // Mark the cost cell that there was no cost
    if (!receiptInfo.cost) addBackground("#E8A9CA", firstRow + i, costColumn);

    if (!receiptInfo.errorMessage && !receiptInfo.note) return undefined;

    const receiptHasError = !!receiptInfo.errorMessage;
    // Mark the name cell with the information from the note
    addBackground(
      receiptHasError ? "#FF0000" : "#E8A9CA",
      firstRow + i,
      nameColumn,
    );
    return `${receiptInfo.errorMessage}${
      receiptInfo.errorMessage && receiptInfo.note
        ? "\n\n>>>>>>>>>> NOTES <<<<<<<<<<\n\n"
        : ""
    }${receiptInfo.note}`;
  });

  // One setNotes per run of consecutive rows that have a note
  for (let start = 0; start < notes.length; start++) {
    if (notes[start] === undefined) continue;
    let end = start;
    while (end + 1 < notes.length && notes[end + 1] !== undefined) end++;
    range
      .offset(start, 1, end - start + 1, 1)
      .setNotes(notes.slice(start, end + 1).map((note) => [note as string]));
    start = end;
  }

  cellsByBackground.forEach((cells, color) =>
    sheet.getRangeList(cells).setBackground(color),
  );

  return receiptInfos.length;
}

/** Result of recording receipts without any UI interaction */
export type RecordReceiptsResult = {
  /** Map from transaction sheet name to number of receipts added on that sheet */
  receiptInfosAdded: { [transactionSheetName: string]: number };
  /** Number of errors found while processing the threads */
  numErrors: number;
  /** The error messages (one per error) */
  errors: string[];
  /**
   * One message per receipt that was not recorded because its thread has a receipt that fits no
   * transaction sheet. Those threads are left untouched (not written, not marked, still in the
   * inbox) so a later import picks them up once the pay-period sheet exists
   */
  skippedReceipts: string[];
};

/**
 * Record receipt info in the spreadsheet and optionally mark the threads processed. Never calls
 * `SpreadsheetApp.getUi()`, so it is safe in web app and trigger executions. Errors found while
 * parsing threads are returned, not thrown. A thread with a receipt that fits no transaction sheet
 * is skipped whole (none of its receipts are written and it is not marked) and reported in
 * `skippedReceipts`; the other threads are recorded exactly as if it were not there. It still
 * throws if a sheet has too few empty rows.
 *
 * @param threadList threads and receipt info for emails to record
 * @param shouldMarkProcessed set to true to mark the threads as processed by these scripts. Defaults to false
 * @param onRowsRecorded called once per sheet that got rows, with the 0-based index (from
 *   TransactionsStart) of the first row written and the number of rows (contiguous). A callback
 *   rather than a result field, so the result stays exactly as before
 */
export function recordReceiptsCore(
  threadList: ThreadList,
  shouldMarkProcessed: boolean = false,
  onRowsRecorded?: (
    sheetName: string,
    firstRowIndex: number,
    count: number,
  ) => void,
): RecordReceiptsResult {
  const allReceiptInfos = threadList.getAllReceiptInfos();
  /** Map from transaction sheet name to number of receipts added on that sheet */
  const receiptInfosAdded: { [transactionSheetName: string]: number } = {};
  const skippedReceipts: string[] = [];
  /**
   * Threads with a receipt that fits no transaction sheet. Compared by identity: every receipt's
   * `thread` is the `ThreadInfo.thread` object it was parsed from
   */
  const threadsWithoutSheet = new Set<GoogleAppsScript.Gmail.GmailThread>();

  if (allReceiptInfos.length > 0) {
    const transactionSheetInfos = getTransactionSheetInfos();
    // Leave out whole threads, so a thread is never half recorded. Both lists keep the date order
    const { recorded, skipped } = assignRowsToSheets(
      allReceiptInfos,
      transactionSheetInfos,
      (receiptInfo) => receiptInfo.thread,
    );
    skipped.forEach(({ row: receiptInfo, sheet }) => {
      threadsWithoutSheet.add(receiptInfo.thread);
      const message = sheet
        ? `Not recorded because another receipt in its email thread fits no transaction sheet: receipt ${JSON.stringify(receiptInfo)}`
        : `Could not find transaction sheet for receipt ${JSON.stringify(receiptInfo)}`;
      skippedReceipts.push(message);
      Logger.log(message);
    });

    // Group receiptInfos by transaction sheet
    recorded.forEach(({ row: receiptInfo, sheet }) => {
      sheet.receiptInfosToAdd.push(receiptInfo);
    });

    transactionSheetInfos.forEach((transactionSheetInfo) => {
      if (transactionSheetInfo.receiptInfosToAdd.length > 0)
        receiptInfosAdded[transactionSheetInfo.name] = recordReceiptsOnSheet(
          transactionSheetInfo.sheet,
          transactionSheetInfo.receiptInfosToAdd,
          (firstRowIndex) =>
            onRowsRecorded?.(
              transactionSheetInfo.name,
              firstRowIndex,
              transactionSheetInfo.receiptInfosToAdd.length,
            ),
        );
    });
  }

  let numErrors = 0;
  const errors: string[] = [];
  const validThreads: GoogleAppsScript.Gmail.GmailThread[] = [];
  const erroredThreads: GoogleAppsScript.Gmail.GmailThread[] = [];
  // Sort the receipt threads by outcome and report errors
  threadList.threadInfos.forEach((threadInfo) => {
    // Not recorded, so not marked either: the next import retries it
    if (threadsWithoutSheet.has(threadInfo.thread)) return;
    // Report thread error
    if (threadInfo.errors.length > 0) {
      numErrors += threadInfo.errors.length;
      errors.push(...threadInfo.errors);
      Logger.log(threadInfo.errors);
      erroredThreads.push(threadInfo.thread);
      return;
    }

    validThreads.push(threadInfo.thread);
    if (!shouldMarkProcessed)
      Logger.log(`Would mark thread ${threadInfo.thread.getId()} processed`);
  });

  if (shouldMarkProcessed)
    markThreadsProcessed(
      validThreads,
      erroredThreads,
      threadList.ignoredThreads,
    );

  return { receiptInfosAdded, numErrors, errors, skippedReceipts };
}

/**
 * Record receipt info in the spreadsheet in the active sheet
 *
 * @param threadList threads and receipt info for emails to record
 * @param shouldMarkProcessed set to true to mark the threads as processed by these scripts. Defaults to false
 * @returns information about how many receipts were recorded into which sheet
 */
function recordReceipts(
  threadList: ThreadList,
  shouldMarkProcessed: boolean = false,
) {
  const { receiptInfosAdded, numErrors, skippedReceipts } = recordReceiptsCore(
    threadList,
    shouldMarkProcessed,
  );

  const numSkipped = skippedReceipts.length;
  if (numErrors > 0 || numSkipped > 0) {
    const alerts: string[] = [];
    const problems: string[] = [];
    if (numErrors > 0) {
      alerts.push(
        `There were ${numErrors} errors while processing. Please review.`,
      );
      problems.push(`${numErrors} errors while processing`);
    }
    if (numSkipped > 0) {
      alerts.push(
        `${numSkipped} receipt${numSkipped === 1 ? "" : "s"} could not be recorded because no transaction sheet fits ${numSkipped === 1 ? "its" : "their"} date (or the date of another receipt in the same email thread). They were left unmarked in Gmail. Add the pay-period sheet, then import again.`,
      );
      problems.push(
        `${numSkipped} receipts with no transaction sheet (left unmarked in Gmail)`,
      );
    }
    try {
      SpreadsheetApp.getUi().alert(alerts.join("\n\n"));
    } catch (e) {
      throw `Error while trying to notify user via UI of ${problems.join(" and ")}! This may be running in a trigger. Please review errors. ${e}`;
    }
  }

  return receiptInfosAdded;
}

/**
 * Get receipt info for all unprocessed emails in the inbox and record them in the spreadsheet in the active sheet
 *
 * @param start index of starting thread in the query to get email threads. Set this and max to null to get all. Defaults to 0
 * @param max max number of threads from which to get receipts. Set this and start to null to get all. Defaults to 10
 * @param shouldMarkProcessed set to true to mark the threads as processed by these scripts. Defaults to false
 * @returns information about how many receipts were recorded into which sheet
 */
export function getAndRecordReceipts(
  start: number | null = 0,
  max: number | null = 10,
  shouldMarkProcessed = false,
) {
  const threadList = getChaseReceipts(start, max);
  Logger.log(JSON.stringify(threadList));
  return recordReceipts(threadList, shouldMarkProcessed);
}

/** Get range of all checkboxes that split a transaction into two. Contains one column */
export function getTransactionSplitCheckboxesRange(
  sheet: GoogleAppsScript.Spreadsheet.Sheet,
) {
  // Get checkboxes for each transaction
  return getTransactionSizeRange(
    sheet,
    Variables.getSheetVariables(sheet).SplitCheckboxesStart,
    1,
  );
}

/** Information about a transaction row derived from a transaction row range. Could be blank */
type TransactionRowInfo = {
  date: GoogleAppsScript.Base.Date | undefined;
  name: string | undefined;
  cost: string | number | undefined;
  category: string | undefined;
  type: string | undefined;
  /** The range for the date, name, and cost of this transaction row */
  range: GoogleAppsScript.Spreadsheet.Range;
  /** The range for the category and type */
  metadataRange: GoogleAppsScript.Spreadsheet.Range;
};

/**
 * Returns a range of the transaction metadata rows corresponding to the rows in the current range of transaction rows
 * @param range current transaction rows range to get metadata range for
 * @returns range with same number of rows as original transaction rows range offset to contain the metadata for those
 * transactions - category, type
 */
function getTransactionMetadataRange(
  range: GoogleAppsScript.Spreadsheet.Range,
) {
  return range.offset(0, 4, range.getNumRows(), 2);
}

/**
 * Get transaction information from a transaction row range
 * @param range transaction range - date, name, cost
 * @returns
 */
function getTransactionRowInfo(
  range: GoogleAppsScript.Spreadsheet.Range,
): TransactionRowInfo {
  const transactionValues = range.getValues();
  const transactionFormulas = range.getFormulas();
  // Get formula or value of each transaction cell
  const [date, name, cost] = transactionFormulas[0].map(
    (formula, i) => formula || transactionValues[0][i],
  );

  // Get the metadata range
  const metadataRange = getTransactionMetadataRange(range);
  const [[category, type]] = metadataRange.getValues();

  return { date, name, cost, category, type, range, metadataRange };
}

/**
 * Determine if two transaction rows seem to be equal based on their info.
 *
 * Checks dates first and then also checks names (Can use | to match just the stuff before the bar)
 *
 * Exported so the web API groups split rows (`splitGroupId`) exactly like the native split.
 */
export function doTransactionRowInfosSeemEqual(
  transactionInfo1: Pick<TransactionRowInfo, "date" | "name">,
  transactionInfo2: Pick<TransactionRowInfo, "date" | "name">,
): boolean {
  // Check dates equal
  if (!Util.areDatesEqual(transactionInfo1.date, transactionInfo2.date))
    return false;

  // Check names or prefixes (before bar|) equal (or at least first 1/3 of the names equal)
  if (transactionInfo1.name !== transactionInfo2.name) {
    if (!transactionInfo1.name || !transactionInfo2.name) return false;

    let nameEqual = false;

    const prefix1 = transactionInfo1.name.split("|")[0].trimEnd();
    const prefix2 = transactionInfo2.name.split("|")[0].trimEnd();

    if (prefix1 === prefix2) nameEqual = true;

    if (!nameEqual) {
      const shorterThirdLength = Math.floor(
        Math.min(
          transactionInfo1.name.length / 3,
          transactionInfo2.name.length / 3,
        ),
      );

      if (
        transactionInfo1.name.substring(0, shorterThirdLength) ===
        transactionInfo2.name.substring(0, shorterThirdLength)
      )
        nameEqual = true;
    }

    if (!nameEqual) return false;
  }

  return true;
}

/**
 * Gets a 2D array of `null`s corresponding to the size of the provided range
 * @param range
 */
function getNullRangeValues(range: GoogleAppsScript.Spreadsheet.Range) {
  return Array.from({ length: range.getNumRows() }, () =>
    Array.from(
      {
        length: range.getNumColumns(),
      },
      () => null,
    ),
  );
}

/** Specification of one new child row created by `splitTransaction` */
export type SplitChildSpec = {
  /** Text after `" | "` in the child's name */
  itemNote: string;
  /** Value to write in the child's cost cell (number or formula). Must come from the shared formula builder */
  cost: string | number;
  /** Envelope (category). `undefined` leaves the cell blank like the native split */
  category: string | undefined;
  /** Paid with (type). `undefined` copies the parent's value like the native split */
  type: string | undefined;
};

/** Optional edits to the original (parent) row, written atomically with the split by the web API */
export type SplitParentSpec = {
  /** New text after ` | ` in the parent's name. `undefined` keeps the native `<name> | ` result */
  itemNote?: string;
  /** New envelope (category) for the parent. `undefined` leaves it unchanged */
  category?: string;
};

/**
 * The single child the checkbox (native) split creates: blank item note, `=${TaxMultiplier}*(0)`,
 * blank envelope, and the parent's Paid with
 */
function getDefaultSplitChildSpecs(): SplitChildSpec[] {
  return [
    {
      itemNote: "",
      cost: `=${Variables.getVariables().TaxMultiplier}*(0)`,
      category: undefined,
      type: undefined,
    },
  ];
}

/** Whether the transaction row info has any content in date, name, cost, category, or type */
function doesTransactionRowInfoHaveContent(
  info: Pick<
    TransactionRowInfo,
    "date" | "name" | "cost" | "category" | "type"
  >,
) {
  return !!(info.date || info.name || info.cost || info.category || info.type);
}

/**
 * Splits a transaction into two rows in the provided transaction sheet.
 *
 * If the checked transaction is already split, it splits it again
 *
 * Generalized for the web API (web-plan.md section 4.4): `childSpecs` creates N child rows at
 * once. Without `childSpecs` it creates the single native child, and its output is unchanged.
 *
 * @param sheet sheet on which to split transaction
 * @param transactionIndex index of transaction to split relative to first transaction (0)
 * @param childSpecs new child rows to add after the group. Defaults to the native single child
 * @param parentSpec optional parent item note and envelope (web API only; the native split passes none)
 * @returns range containing new transaction rows
 */
export function splitTransaction(
  sheet: GoogleAppsScript.Spreadsheet.Sheet,
  transactionIndex: number,
  childSpecs: SplitChildSpec[] = getDefaultSplitChildSpecs(),
  parentSpec: SplitParentSpec = {},
) {
  if (childSpecs.length < 1)
    throw new Error("Must add at least one row when splitting a transaction");
  const numNewRows = childSpecs.length;

  // Get range at transaction index
  /** Top left cell of the transactions */
  const topLeftRange = sheet.getRange(
    Variables.getSheetVariables(sheet).TransactionsStart,
  );

  // Get range of all transactions in this group of split transactions
  // Assume all split transactions are immediately below the transaction to split
  const transactionsMax = Variables.getSheetVariables(sheet).TransactionsMax;
  /**
   * Array of all transactions in this group of split transactions.
   *
   * First row is transaction row to split in two
   */
  const transactionsInGroup: TransactionRowInfo[] = [];
  while (transactionIndex + transactionsInGroup.length < transactionsMax) {
    // Check the next row
    const nextTransactionRange = topLeftRange.offset(
      transactionIndex + transactionsInGroup.length,
      0,
      1,
      3,
    );
    const nextTransactionRangeInfo =
      getTransactionRowInfo(nextTransactionRange);

    if (
      transactionsInGroup.length === 0 &&
      !nextTransactionRangeInfo.date &&
      !nextTransactionRangeInfo.name &&
      !nextTransactionRangeInfo.cost &&
      !nextTransactionRangeInfo.category &&
      !nextTransactionRangeInfo.type
    )
      throw new Error(
        `Checked row ${nextTransactionRange.getRow()} on sheet ${sheet.getName()}, but the transaction row has no content!`,
      );

    // If this is the first transaction (the one to split) or
    // this transaction matches the first one, add it to the group and look for more
    if (
      transactionsInGroup.length === 0 ||
      doTransactionRowInfosSeemEqual(
        nextTransactionRangeInfo,
        transactionsInGroup[0],
      )
    )
      transactionsInGroup.push(nextTransactionRangeInfo);
    // If it's not in this group, break. We have found all transactions in this group
    else break;
  }

  if (transactionsInGroup.length === 0)
    throw new Error(
      `Somehow there are no transactions to split on sheet ${sheet.getName()} transactionIndex ${transactionIndex}`,
    );
  if (
    transactionIndex + transactionsInGroup.length + numNewRows - 1 >=
    transactionsMax
  )
    throw new Error(
      `No room on sheet ${sheet.getName()} to split group of ${
        transactionsInGroup.length
      } starting at row ${transactionsInGroup[0].range.getRow()}!`,
    );

  // If this row to split looks like it's in the middle of a transaction group, reject
  if (transactionIndex > 0) {
    const previousTransactionRange = topLeftRange.offset(
      transactionIndex - 1,
      0,
      1,
      3,
    );
    const nextTransactionRangeInfo = getTransactionRowInfo(
      previousTransactionRange,
    );

    if (
      doTransactionRowInfosSeemEqual(
        nextTransactionRangeInfo,
        transactionsInGroup[0],
      )
    )
      throw new Error(
        `Transaction in sheet ${sheet.getName()} at row ${transactionsInGroup[0].range.getRow()} seems to be in a transaction group already!`,
      );
  }

  // Check to see if the transaction rows after the transaction group (one per new row) are empty
  /** Rows (date, name, cost) directly after the transaction group where the new rows will go */
  const newRowsRange = topLeftRange.offset(
    transactionIndex + transactionsInGroup.length,
    0,
    numNewRows,
    3,
  );
  /** Category and type for the rows where the new rows will go */
  const newRowsMetadataRange = getTransactionMetadataRange(newRowsRange);
  const newRowsValues = newRowsRange.getValues();
  const newRowsFormulas = newRowsRange.getFormulas();
  const newRowsMetadataValues = newRowsMetadataRange.getValues();
  const doNewRowsHaveContent = newRowsValues.some((rowValues, r) => {
    // Get formula or value of each transaction cell like getTransactionRowInfo
    const [date, name, cost] = newRowsFormulas[r].map(
      (formula, i) => formula || rowValues[i],
    );
    const [category, type] = newRowsMetadataValues[r];
    return doesTransactionRowInfoHaveContent({
      date,
      name,
      cost,
      category,
      type,
    });
  });

  /** What the new group of transaction rows should look like */
  const transactionsInNewGroup = transactionsInGroup.map((transaction, i) => {
    // If this is the transaction to split row, prepare it to
    // subtract the new split transaction costs
    if (i === 0)
      return {
        ...transaction,
        name:
          parentSpec.itemNote === undefined
            ? `${transaction.name}${
                transaction.name?.includes("|") ? "" : " | "
              }`
            : buildSplitChildName(`${transaction.name}`, parentSpec.itemNote),
        cost: `${
          Util.isString(transaction.cost) && transaction.cost.startsWith("=")
            ? ""
            : "="
        }${transaction.cost}${childSpecs
          .map((_, j) => `-R[${transactionsInGroup.length + j}]C[0]`)
          .join("")}`,
      };
    // Otherwise just clone it and return it
    return { ...transaction };
  });
  /** New split transaction rows to add after the group */
  const newTransactions = childSpecs.map((childSpec) => ({
    date: transactionsInNewGroup[0].date,
    // Make it the same name as the first transaction but with the item note instead of the extra info after the split
    name: buildSplitChildName(
      `${transactionsInNewGroup[0].name}`,
      childSpec.itemNote,
    ),
    cost: childSpec.cost,
    category: childSpec.category,
    type: childSpec.type ?? transactionsInNewGroup[0].type,
  }));

  // If the transaction rows after the transaction group aren't empty, move all the following transactions down
  if (doNewRowsHaveContent) {
    const nextOpenTransactionRange = getNextOpenTransactionRange(
      sheet,
      numNewRows,
    );

    // Get the range from the one after the transaction group to the one before the next open transaction range
    /** Transactions to move down `numNewRows` rows */
    const transactionsToMove = newRowsRange.offset(
      0,
      0,
      nextOpenTransactionRange.getRow() - newRowsRange.getRow(),
      3,
    );
    /** Transaction metadata to move down `numNewRows` rows */
    const transactionsMetadataToMove = getTransactionMetadataRange(
      transactionsToMove,
    ).offset(0, 0, transactionsToMove.getNumRows(), 3); // Envelope, Paid with, Tax Deductible

    // Copy the transactions down
    transactionsToMove.copyTo(transactionsToMove.offset(numNewRows, 0));
    transactionsMetadataToMove.copyTo(
      transactionsMetadataToMove.offset(numNewRows, 0),
    );

    // Clear the values out of the rows for the new transactions
    const nullArrayNewRowsSize = getNullRangeValues(newRowsRange);
    const nullArrayNewRowsMetadataSize =
      getNullRangeValues(newRowsMetadataRange);

    newRowsRange
      .clearContent()
      .setNotes(nullArrayNewRowsSize)
      .setBackgrounds(nullArrayNewRowsSize);
    newRowsMetadataRange
      .clearContent()
      .setNotes(nullArrayNewRowsMetadataSize)
      .setBackgrounds(nullArrayNewRowsMetadataSize);
    // Tax Deductible (col 6) moved with the rows, so the new rows start blank
    newRowsMetadataRange
      .offset(0, 2, newRowsMetadataRange.getNumRows(), 1)
      .clearContent();
  }

  // Add the split transaction rows directly after this transaction group
  // Get the current transaction group plus the new rows
  /** Range for new group of transaction rows `numNewRows` longer than the current group */
  const splitTransactionRange = topLeftRange.offset(
    transactionIndex,
    0,
    transactionsInNewGroup.length + numNewRows,
    3,
  );

  // Fill in the new split transaction rows
  newRowsRange.setValues(
    newTransactions.map((newTransaction) => [
      newTransaction.date,
      newTransaction.name,
      newTransaction.cost,
    ]),
  );
  newRowsMetadataRange.setValues(
    newTransactions.map((newTransaction) => [
      newTransaction.category,
      newTransaction.type,
    ]),
  );

  // Subtract the new split transaction rows from the row to split
  const newFirstTransactionInfo = transactionsInNewGroup[0];
  transactionsInGroup[0].range.setValues([
    [
      newFirstTransactionInfo.date,
      newFirstTransactionInfo.name,
      newFirstTransactionInfo.cost,
    ],
  ]);

  if (parentSpec.category !== undefined)
    getTransactionMetadataRange(transactionsInGroup[0].range)
      .offset(0, 0, 1, 1)
      .setValue(parentSpec.category);

  return splitTransactionRange;
}

/** Transaction column blocks cleared by `deleteTransactionRows`: Date/Name/Cost and Envelope/Paid with/Tax Deductible */
const DELETE_CLEARED_COLUMN_BLOCKS = [
  { column: 0, numColumns: 3 },
  { column: 4, numColumns: 3 },
] as const;

/**
 * Deletes `count` transaction rows starting at `rowIndex` (0-based from TransactionsStart) by
 * clearing them in place and leaving a gap: nothing moves and no other row is rewritten. Clears
 * contents, notes, and backgrounds of cols 0-2 and 4-6. Never touches col 3 (Current Balance) or the
 * split checkboxes. One batch call per kind of data and block
 */
export function deleteTransactionRows(
  sheet: GoogleAppsScript.Spreadsheet.Sheet,
  rowIndex: number,
  count: number,
) {
  const sheetVariables = Variables.getSheetVariables(sheet);
  const transactionsMax = Number(sheetVariables.TransactionsMax);
  if (
    !Number.isInteger(rowIndex) ||
    !Number.isInteger(count) ||
    rowIndex < 0 ||
    count < 1 ||
    rowIndex + count > transactionsMax
  )
    throw new Error(
      `Cannot delete ${count} transaction row(s) at row ${rowIndex}: out of range`,
    );
  const topLeft = sheet.getRange(sheetVariables.TransactionsStart);

  DELETE_CLEARED_COLUMN_BLOCKS.forEach(({ column, numColumns }) => {
    const range = topLeft.offset(rowIndex, column, count, numColumns);
    const grid = <T>(value: T) =>
      Array.from({ length: count }, () => Array<T>(numColumns).fill(value));
    range.setValues(grid<unknown>(""));
    range.setNotes(grid(""));
    range.setBackgrounds(grid<string | null>(null));
  });
}

export const Budgeting = {
  getChaseReceipts,
  getTransactionSheetInfos,
  getSpreadsheetTimeZone,
  bustSpreadsheetCaches,
  addTransactionSheet,
  addTransactionSheets,
  getAndRecordReceipts,
  recordReceiptsCore,
  getTransactionSplitCheckboxesRange,
  splitTransaction,
  deleteTransactionRows,
};
