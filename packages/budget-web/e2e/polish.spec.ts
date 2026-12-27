import { connect, expect, test } from "./helpers.ts";

test.describe("expenses filter persistence and incomplete rows", () => {
  test("marks missing fields, and restores the filter and search after a reload", async ({
    page,
    sheetName,
  }) => {
    expect(sheetName).toBeTruthy();
    await connect(page);
    const row = page.locator("[data-row-key]", { hasText: "Test Hardware" });
    await expect(row.getByTestId("missing-fields")).toHaveText("No envelope");
    await expect(
      page.getByRole("tab", { name: /^Incomplete/ }),
    ).toHaveAttribute("aria-selected", "true");

    await page.getByRole("tab", { name: /^All/ }).click();
    await page.getByLabel("Search").fill("hardware");
    await page.reload();
    await expect(page.getByRole("tab", { name: /^All/ })).toHaveAttribute(
      "aria-selected",
      "true",
    );
    await expect(page.getByLabel("Search")).toHaveValue("hardware");
  });
});

test.describe("pay period arrows", () => {
  test("left is newer, right is older, and both hide for All", async ({
    page,
    sheetName,
  }) => {
    await connect(page);
    const select = page.getByLabel("Pay period", { exact: true });
    await expect(select).toHaveValue(sheetName);
    const newer = page.getByRole("button", { name: "Newer pay period" });
    const older = page.getByRole("button", { name: "Older pay period" });
    await expect(newer).toBeDisabled();
    await older.click();
    await expect(select).not.toHaveValue(sheetName);
    await expect(newer).toBeEnabled();
    await newer.click();
    await expect(select).toHaveValue(sheetName);
    await select.selectOption({ label: "All" });
    await expect(newer).toHaveCount(0);
    await expect(older).toHaveCount(0);
  });
});

test.describe("amount keyboard button", () => {
  // The button exists for on-screen keyboards only: emulate a touch device
  test.use({ hasTouch: true, isMobile: true });

  test("switches a decimal amount input to the full keyboard and back on blur", async ({
    page,
    sheetName,
  }) => {
    expect(sheetName).toBeTruthy();
    await connect(page);
    await page.getByRole("button", { name: "New expense" }).click();
    const dialog = page.getByRole("dialog", { name: "New expense" });
    const cost = dialog.getByLabel("Cost");
    await cost.fill("12.34");
    await expect(cost).toHaveAttribute("inputmode", "decimal");
    await dialog.getByRole("button", { name: "Use full keyboard" }).click();
    await expect(cost).toHaveAttribute("inputmode", "text");
    await expect(cost).toBeFocused();
    await expect(
      dialog.getByRole("button", { name: "Use full keyboard" }),
    ).toHaveCount(0);
    await dialog.getByLabel("Name").click();
    await expect(cost).toHaveAttribute("inputmode", "decimal");
  });
});

test.describe("amount keyboard button on a desktop", () => {
  test("is not shown", async ({ page, sheetName }) => {
    expect(sheetName).toBeTruthy();
    await connect(page);
    await page.getByRole("button", { name: "New expense" }).click();
    const dialog = page.getByRole("dialog", { name: "New expense" });
    await dialog.getByLabel("Cost").fill("12.34");
    await expect(
      dialog.getByRole("button", { name: "Use full keyboard" }),
    ).toHaveCount(0);
  });
});

test.describe("copy plain body", () => {
  test("copies the plain body to the clipboard and says Copied", async ({
    page,
    context,
    sheetName,
  }) => {
    expect(sheetName).toBeTruthy();
    await context.grantPermissions(["clipboard-read", "clipboard-write"]);
    await connect(page);
    await page.getByRole("button", { name: "Settings" }).click();
    await page.getByRole("button", { name: "Customize variables" }).click();
    const dialog = page.getByRole("dialog", { name: "Customize variables" });
    await dialog.getByRole("tab", { name: "Emails" }).click();
    await dialog.getByRole("button", { name: "Fetch emails" }).click();
    await expect(dialog.getByTestId("server-query")).toBeVisible();
    await dialog.getByRole("tab", { name: /^Results/ }).click();
    const cafe = dialog.getByRole("article", { name: /Demo Cafe/ });
    await cafe.locator("summary", { hasText: "Plain body" }).click();
    await cafe.getByRole("button", { name: "Copy plain body" }).click();
    await expect(cafe.getByText("Copied")).toBeVisible();
    const copied = await page.evaluate(() => navigator.clipboard.readText());
    expect(copied).not.toContain("\r");
    expect(copied.length).toBeGreaterThan(0);
  });
});
