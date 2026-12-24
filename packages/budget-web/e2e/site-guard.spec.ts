import { API_KEY, backend, expect, GAS_URL, test } from "./helpers.ts";

test.describe("site guard", () => {
  // Specs without the sheetName fixture do not reset: never leave BUDGET_SITE behind
  test.afterEach(() => backend.reset());

  test("the prod site refuses the test sheet and points to Settings", async ({
    page,
    sheetName,
  }) => {
    await backend.setScriptProperty("BUDGET_SITE", "test");
    await page.goto("/");
    const dialog = page.getByRole("dialog", { name: "Connection settings" });
    await dialog.getByLabel("Web app URL").fill(GAS_URL);
    await dialog.getByLabel("API key").fill(API_KEY);
    await dialog.getByRole("button", { name: "Test connection" }).click();
    await expect(dialog).toContainText(/belongs to the test budget sheet/);

    await dialog.getByRole("button", { name: "Save" }).click();
    await dialog
      .getByRole("button", { name: "Close", exact: true })
      .click({ timeout: 1000 })
      .catch(() => {});
    await expect(page.getByRole("alert").first()).toContainText(
      /belongs to the test budget sheet/,
    );
    // Nothing from the test sheet is shown
    await expect(page.locator("[data-row-key]")).toHaveCount(0);
    expect(sheetName).toBeTruthy();
  });
});
