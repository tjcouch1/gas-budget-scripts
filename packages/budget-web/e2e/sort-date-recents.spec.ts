import { connect, expect, test } from "./helpers.ts";

const names = (page: import("@playwright/test").Page) =>
  page
    .locator("[data-row-key] .truncate.font-medium")
    .evaluateAll((els) => els.map((e) => (e.textContent ?? "").trim()));

test.describe("expenses sort", () => {
  test("lists newest first, keeps Sheet order, sorts with groups kept together, and remembers the choice", async ({
    page,
    sheetName,
  }) => {
    // Requesting the fixture resets the backend: the order below depends on fresh data
    expect(sheetName).toBeTruthy();
    await connect(page);
    await page.getByRole("tab", { name: /^All/ }).click();
    const openPanel = () =>
      page.getByRole("button", { name: /^Filter & sort/ }).click();
    const done = () => page.getByRole("button", { name: "Done" }).click();
    const radio = (name: string) => page.getByRole("radio", { name });
    // The radio is visually hidden: tap its label, as a person does
    const choose = async (name: string) => {
      await openPanel();
      await page.locator("label", { has: radio(name) }).click();
      await expect(radio(name)).toBeChecked();
      await done();
    };
    // Default: date, newest first (same-day rows keep sheet order)
    await openPanel();
    await expect(radio("Date (newest first)")).toBeChecked();
    await done();
    const newest = await names(page);
    expect(newest.slice(0, 3)).toEqual([
      "Fictional Grocer",
      "Placeholder Tacos",
      "Demo Clothing Outlet",
    ]);

    // Sheet order is still an option: the Fake Mart split group is first, its children right below it
    await choose("Sheet order");
    const sheetOrder = await names(page);
    expect(sheetOrder.slice(0, 3)).toEqual([
      "Fake Mart |",
      "Fake Mart | Paper towels",
      "Fake Mart | Birthday card",
    ]);

    await choose("Name (A-Z)");
    const sorted = await names(page);
    expect(sorted[0]).toBe("Cafe Refund");
    const parent = sorted.findIndex((n) => n.startsWith("Fake Mart"));
    expect(sorted.slice(parent, parent + 3)).toEqual([
      "Fake Mart |",
      "Fake Mart | Paper towels",
      "Fake Mart | Birthday card",
    ]);

    // Show in All still finds the row while sorted
    await page.getByRole("tab", { name: /^Incomplete/ }).click();
    await page.getByRole("button", { name: "Show in All" }).first().click();
    await expect(page.getByRole("tab", { name: /^All/ })).toHaveAttribute(
      "aria-selected",
      "true",
    );
    await expect(page.locator("[data-row-key].ring-teal-500")).toHaveCount(1);

    await page.reload();
    await openPanel();
    await expect(radio("Name (A-Z)")).toBeChecked();
  });
});

test.describe("transaction date and time", () => {
  test("pressing the date shows the full date and time, and again goes back", async ({
    page,
  }) => {
    await connect(page);
    await page.getByRole("button", { name: "Sync receipts" }).click();
    await page.getByRole("button", { name: "Imported 4 receipts." }).click();
    const dialog = page.getByRole("dialog", { name: "Imported receipts" });
    await dialog
      .locator("[data-row-key]", { hasText: "Demo Cafe" })
      .getByRole("button", { name: /Demo Cafe/ })
      .first()
      .click();
    const sheet = page.getByRole("dialog", { name: "Transaction" });
    const toggle = sheet.getByRole("button", { expanded: false }).filter({
      hasText: /^\d{4}-\d{2}-\d{2}$/,
    });
    const iso = (await toggle.textContent())!;
    await toggle.click();
    const open = sheet.getByRole("button", { expanded: true }).filter({
      hasText:
        /^[A-Z][a-z]{2}, [A-Z][a-z]{2} \d{1,2}, \d{4}, \d{1,2}:\d{2} [AP]M$/,
    });
    await expect(open).toBeVisible();
    await open.click();
    await expect(sheet.getByRole("button", { name: iso })).toBeVisible();
  });
});

test.describe("envelope recents per name", () => {
  test("a name's last envelope comes first for the same name, case and ' | ' aside", async ({
    page,
  }) => {
    await connect(page);
    const add = async (name: string, envelope: string) => {
      const button = page.getByRole("button", { name: "New expense" });
      await button.scrollIntoViewIfNeeded();
      await button.click();
      const dialog = page.getByRole("dialog", { name: "New expense" });
      await dialog.getByLabel("Name").fill(name);
      await dialog.getByLabel("Cost").fill("3");
      const group = dialog.getByRole("group", { name: "Envelope" });
      return { dialog, group, envelope };
    };

    const save = async (name: string, envelope: string) => {
      const { dialog, group } = await add(name, envelope);
      await group
        .getByRole("button", { name: new RegExp(`^${envelope}`) })
        .click();
      await dialog
        .getByRole("group", { name: "Paid with" })
        .getByRole("button", { name: "Cash", exact: true })
        .click();
      await dialog.getByRole("button", { name: "Save" }).click();
      await expect(dialog).toHaveCount(0);
    };
    await save("Zeta Shop", "Charity");
    // A different name chosen later is the most recent globally
    await save("Other Place", "Pets");

    const third = await add("ZETA shop | snack", "");
    const pills = third.group.locator("button[aria-pressed]");
    await expect(pills.nth(0)).toHaveText(/^Charity/);
    await expect(pills.nth(1)).toHaveText(/^Pets/);
  });
});
