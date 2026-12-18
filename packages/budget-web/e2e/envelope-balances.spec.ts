import { connect, expect, openTransaction, test } from "./helpers.ts";

test.describe("envelope balances and costs", () => {
  test("envelope balances follow a local envelope change at once", async ({
    page,
    sheetName,
  }) => {
    expect(sheetName).toBeTruthy(); // the fixture resets the shared backend
    await connect(page);
    await page.getByRole("button", { name: "Envelopes" }).click();
    const household = page.getByTestId("remain-Household");
    const before = await household.textContent();
    await page.getByRole("button", { name: "Expenses" }).click();

    // Test Hardware ($27.83) goes into Household
    await openTransaction(page, "Test Hardware");
    const chips = page.getByRole("group", { name: "Envelope" });
    const chip = chips.getByRole("button", { name: /^Household/ });
    await chip.click();
    await page.getByRole("button", { name: "Save & close" }).click();

    await page.getByRole("button", { name: "Envelopes" }).click();
    await expect(household).not.toHaveText(before ?? "");
    const toNumber = (text: string | null) =>
      Number((text ?? "").replace(/[$,]/g, ""));
    await expect
      .poll(async () =>
        Math.round(
          (toNumber(before) - toNumber(await household.textContent())) * 100,
        ),
      )
      .toBe(2783);
  });

  test("a saved plain cost shows as currency after the sync", async ({
    page,
    sheetName,
  }) => {
    expect(sheetName).toBeTruthy(); // the fixture resets the shared backend
    await connect(page);
    await openTransaction(page, "Test Hardware");
    const cost = page.getByRole("dialog").getByLabel("Cost");
    await cost.fill("23");
    await page.getByRole("button", { name: "Save & close" }).click();
    await page.getByLabel("Search").fill("Test Hardware");
    const row = page.locator("[data-row-key]", { hasText: "Test Hardware" });
    await expect(row).toContainText("$23.00");
    await page.getByRole("button", { name: "Sync now" }).click();
    await expect(row).toContainText("$23.00");
  });
});
