import {
  backend,
  connect,
  expect,
  findRow,
  COL,
  syncedPill,
  test,
} from "./helpers.ts";

test.describe("inline envelope chips setting", () => {
  test.describe("by default", () => {
    test.use({ inlineEnvelopeChips: "default" });
    test("rows without an envelope show chips, not the dropdown", async ({
      page,
      sheetName,
    }) => {
      expect(sheetName).toBeTruthy();
      await connect(page);
      await expect(page.getByLabel("Envelope for Test Hardware")).toHaveCount(
        0,
      );
      await expect(
        page
          .locator("[data-row-key]", { hasText: "Test Hardware" })
          .getByRole("group", { name: "Envelope" }),
      ).toBeVisible();
    });
  });

  test.describe("with the chips preference on", () => {
    test.use({ inlineEnvelopeChips: true });
    chipTests();
  });
});

function chipTests() {
  test("rows without an envelope show chips under the row; choosing saves and the chips stay", async ({
    page,
    sheetName,
  }) => {
    await connect(page);
    // No dropdown in this mode
    await expect(page.getByLabel("Envelope for Test Hardware")).toHaveCount(0);
    const row = page.locator("[data-row-key]", { hasText: "Test Hardware" });
    const group = row.getByRole("group", { name: "Envelope" });
    await expect(group).toBeVisible();
    // No title or expand button
    await expect(group.getByRole("button", { expanded: false })).toHaveCount(0);

    await group.getByRole("button", { name: /^Household/ }).click();
    // Chosen without opening the transaction
    await expect(page.getByRole("dialog")).toHaveCount(0);
    await expect
      .poll(async () => {
        const saved = findRow(await backend.dump(sheetName), "Test Hardware");
        return saved.values[COL.envelope];
      })
      .toBe("Household");
    await expect(syncedPill(page)).toBeVisible();
    // The chooser stays on the row, showing the selection
    await expect(
      row.getByRole("group", { name: "Envelope" }).getByRole("button", {
        name: /^Household/,
      }),
    ).toHaveAttribute("aria-pressed", "true");
  });

  test("the Settings toggle switches the chips to the dropdown", async ({
    page,
    sheetName,
  }) => {
    expect(sheetName).toBeTruthy();
    await connect(page);
    await expect(page.getByLabel("Envelope for Test Hardware")).toHaveCount(0);
    await page.getByRole("button", { name: "Settings" }).click();
    await page
      .getByLabel(/Choose envelopes with chips instead of the dropdown/)
      .uncheck();
    await page.getByRole("button", { name: "Close", exact: true }).click();
    await expect(page.getByLabel("Envelope for Test Hardware")).toBeVisible();
  });
}
