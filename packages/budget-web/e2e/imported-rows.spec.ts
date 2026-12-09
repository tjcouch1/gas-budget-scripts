import { callApi, connect, expect, syncedPill, test } from "./helpers.ts";

test.describe("imported receipts notice", () => {
  test("lists the imported rows, jumps to one with Show in All, and stays after a reload until dismissed", async ({
    page,
    sheetName,
  }) => {
    await connect(page);
    await page.getByRole("button", { name: "Sync receipts" }).click();
    const notice = page.getByRole("button", { name: "Imported 4 receipts." });
    await expect(notice).toBeVisible();

    await notice.click();
    const dialog = page.getByRole("dialog", { name: "Imported receipts" });
    await expect(dialog).toBeVisible();
    await expect(dialog.getByText(sheetName)).toBeVisible();
    const cafe = dialog.locator("[data-row-key]", { hasText: "Demo Cafe" });
    await expect(cafe).toBeVisible();
    // Every imported row can be shown in All
    await expect(
      dialog.getByRole("button", { name: "Show in All" }),
    ).toHaveCount(4);
    // Clicking the notice did not close it
    await expect(notice).toBeVisible();

    // Rows are editable from the popup
    await cafe
      .getByRole("button", { name: /Demo Cafe/ })
      .first()
      .click();
    const sheet = page.getByRole("dialog", { name: "Transaction" });
    await expect(sheet).toBeVisible();
    await sheet.getByRole("button", { name: "Close", exact: true }).click();
    await expect(dialog).toBeVisible();

    await cafe.getByRole("button", { name: "Show in All" }).click();
    await expect(dialog).toHaveCount(0);
    await expect(page.getByRole("tab", { name: /^All/ })).toHaveAttribute(
      "aria-selected",
      "true",
    );
    await expect(page.getByLabel("Pay period", { exact: true })).toHaveValue(
      sheetName,
    );
    await expect(
      page.locator("[data-row-key]", { hasText: "Demo Cafe" }).first(),
    ).toHaveClass(/ring-2/);

    // Kept across a reload (IndexedDB) until dismissed
    await expect(syncedPill(page)).toBeVisible();
    await page.reload();
    await expect(notice).toBeVisible();
    await page.getByRole("button", { name: "Dismiss import notice" }).click();
    await expect(notice).toHaveCount(0);
    await page.reload();
    await expect(page.getByLabel("Pay period", { exact: true })).toBeVisible();
    await expect(notice).toHaveCount(0);
  });

  test("finds an imported row again after a split above moved it", async ({
    page,
    sheetName,
  }) => {
    await connect(page);
    await page.getByRole("button", { name: "Sync receipts" }).click();
    await expect(
      page.getByRole("button", { name: "Imported 4 receipts." }),
    ).toBeVisible();
    // Another device splits the first row of the sheet: every row below it moves down one row
    const state = (await callApi({ action: "getState", sheetName })).data;
    const first = state.transactions.find((t: unknown) => t !== null);
    const split = await callApi({
      action: "splitTransaction",
      sheetName,
      rowIndex: first.rowIndex,
      baseFingerprint: first.fingerprint,
      splits: [
        { itemNote: "part", expression: "1", preTax: false, envelope: "" },
      ],
    });
    expect(split.ok).toBe(true);
    await page.getByRole("button", { name: "Sync now" }).click();
    await expect(syncedPill(page)).toBeVisible();

    await page.getByRole("button", { name: "Imported 4 receipts." }).click();
    const dialog = page.getByRole("dialog", { name: "Imported receipts" });
    // Every imported row is still found (none unavailable)
    await expect(
      dialog.getByRole("button", { name: "Show in All" }),
    ).toHaveCount(4);
    await expect(dialog.getByText(/Unavailable/)).toHaveCount(0);
    await dialog
      .locator("[data-row-key]", { hasText: "Demo Cafe" })
      .getByRole("button", { name: "Show in All" })
      .click();
    await expect(
      page.locator("[data-row-key]", { hasText: "Demo Cafe" }).first(),
    ).toHaveClass(/ring-2/);
  });
});
