import {
  backend,
  callApi,
  COL,
  connect,
  expect,
  findRow,
  test,
} from "./helpers.ts";

test.describe("finding rows that lack something", () => {
  test("finds a blank name by its placeholder and by the Details filter", async ({
    page,
    sheetName,
  }) => {
    const rows = await backend.dump(sheetName);
    const { rowIndex } = findRow(rows, "Test Hardware");
    await backend.mutate(sheetName, rowIndex, { name: "" });
    await connect(page);
    const blank = page.locator("[data-row-key]", { hasText: "(no name)" });
    const other = page.locator("[data-row-key]", { hasText: "Sample Cafe" });

    await page.getByLabel("Search").fill("no name");
    await expect(blank).toHaveCount(1);
    await expect(other).toHaveCount(0);
    await page.getByLabel("Search").fill("");

    await page.getByRole("button", { name: /^Filter & sort/ }).click();
    await page
      .getByRole("group", { name: "Missing" })
      .getByRole("checkbox", { name: "Name" })
      .check();
    await page.getByRole("button", { name: "Done" }).click();
    await expect(blank).toHaveCount(1);
    await expect(other).toHaveCount(0);
    await page.reload();
    await expect(blank).toHaveCount(1);
    await expect(other).toHaveCount(0);
    await page.getByRole("button", { name: /^Filter & sort/ }).click();
    const box = page.getByRole("checkbox", { name: "Name", exact: true });
    await expect(box).toBeChecked();
    await box.uncheck();
    await page.getByRole("button", { name: "Done" }).click();
    await expect(other).toHaveCount(1);
  });
});

test.describe("tapping an envelope", () => {
  test("lists that envelope's transactions in All", async ({
    page,
    sheetName,
  }) => {
    expect(sheetName).toBeTruthy();
    await connect(page);
    await page.getByLabel("Search").fill("hardware");
    await page.getByRole("button", { name: "Envelopes" }).click();
    // Anywhere on the card, not only on the name
    await page
      .getByRole("listitem")
      .filter({ has: page.getByTestId("remain-Gas") })
      .click({ position: { x: 12, y: 50 } });
    const filterButton = page.getByRole("button", { name: /^Filter & sort/ });
    await expect(filterButton).toHaveAccessibleName(/1 filter active$/);
    await filterButton.click();
    await expect(
      page.getByRole("checkbox", { name: "Gas", exact: true }),
    ).toBeChecked();
    await page.getByRole("button", { name: "Done" }).click();
    await expect(page.getByRole("tab", { name: /^All/ })).toHaveAttribute(
      "aria-selected",
      "true",
    );
    await expect(page.getByLabel("Search")).toHaveValue("");
    await expect(page.getByLabel("Pay period", { exact: true })).toHaveValue(
      sheetName,
    );
    await expect(
      page.locator("[data-row-key]", { hasText: "Example Fuel Stop" }),
    ).toHaveCount(2);
    await expect(
      page.locator("[data-row-key]", { hasText: "Sample Cafe" }),
    ).toHaveCount(0);
  });
});

test.describe("calendar month ranges", () => {
  for (const [label, monthsBack] of [
    ["This calendar month", 0],
    ["Last calendar month", 1],
  ] as const) {
    test(`${label} counts only transactions dated in it`, async ({
      page,
      sheetName,
    }) => {
      expect(sheetName).toBeTruthy();
      const now = new Date();
      const month = new Date(now.getFullYear(), now.getMonth() - monthsBack, 1);
      const prefix = `${month.getFullYear()}-${String(month.getMonth() + 1).padStart(2, "0")}-`;
      const all = await callApi<{
        data: {
          sheets: {
            transactions: ({ date: string; name: string } | null)[];
          }[];
        };
      }>({ action: "getAllTransactions" });
      const expected = all.data.sheets
        .flatMap((s) => s.transactions)
        .filter((t) => t?.date.startsWith(prefix)).length;

      await connect(page);
      await page.getByRole("tab", { name: /^All/ }).click();
      await page.getByLabel("Pay period", { exact: true }).selectOption({
        label,
      });
      await expect(page.getByRole("tab", { name: /^All/ })).toHaveText(
        `All ${expected}`,
      );
      await expect(
        page.getByRole("button", { name: "New expense" }),
      ).toHaveCount(0);
    });
  }

  test("notes the transactions without a date", async ({ page, sheetName }) => {
    const rows = await backend.dump(sheetName);
    const row = findRow(rows, "Test Hardware");
    expect(row.values[COL.date]).not.toBe("");
    await backend.mutate(sheetName, row.rowIndex, { date: "" });
    await connect(page);
    await page.getByLabel("Pay period", { exact: true }).selectOption({
      label: "This calendar month",
    });
    await expect(page.getByTestId("undated-note")).toHaveText(
      "1 transaction without a date is hidden.",
    );
  });
});
