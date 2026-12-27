import type { Page } from "@playwright/test";
import { connect, expect, test } from "./helpers.ts";

const trigger = (page: Page) =>
  page.getByRole("button", { name: /^Filter & sort/ });
const panel = (page: Page) =>
  page.getByRole("dialog", { name: "Filter & sort" });
const envelope = (page: Page, name: string) =>
  panel(page)
    .getByRole("group", { name: "Envelope" })
    .getByRole("checkbox", { name, exact: true });
const rows = (page: Page) => page.locator("[data-row-key]");

async function box(page: Page) {
  const found = await panel(page).boundingBox();
  if (!found) throw new Error("The panel is not visible");
  return found;
}

test.describe("filter and sort panel on a wide screen", () => {
  test.use({ viewport: { width: 1280, height: 800 } });

  test("is a popover under its button that closes on outside click and Escape", async ({
    page,
    sheetName,
  }) => {
    expect(sheetName).toBeTruthy();
    await connect(page);
    await trigger(page).click();
    const button = (await trigger(page).boundingBox())!;
    const popover = await box(page);
    expect(popover.width).toBeLessThan(500);
    expect(popover.y).toBeGreaterThanOrEqual(button.y + button.height);
    expect(popover.y).toBeLessThan(button.y + button.height + 24);
    expect(
      Math.abs(popover.x + popover.width - (button.x + button.width)),
    ).toBeLessThan(2);
    expect(popover.y + popover.height).toBeLessThanOrEqual(800);

    await page.mouse.click(20, 500);
    await expect(panel(page)).toHaveCount(0);
    await expect(trigger(page)).toBeFocused();
    await trigger(page).click();
    await page.keyboard.press("Escape");
    await expect(panel(page)).toHaveCount(0);
    await expect(trigger(page)).toBeFocused();
  });
});

test.describe("filter and sort panel on a phone", () => {
  test("is a bottom drawer with several filters and a choice that survives reload", async ({
    page,
    sheetName,
  }) => {
    expect(sheetName).toBeTruthy();
    await connect(page);
    await page.getByRole("tab", { name: /^All/ }).click();
    const total = await rows(page).count();
    await trigger(page).click();

    const drawer = await box(page);
    expect(drawer.x).toBe(0);
    expect(drawer.width).toBe(390);
    expect(Math.round(drawer.y + drawer.height)).toBe(844);
    // The actions stay on screen; the long list scrolls inside the panel
    const done = panel(page).getByRole("button", { name: "Done" });
    await expect(done).toBeInViewport({ ratio: 1 });
    await envelope(page, "Gas").scrollIntoViewIfNeeded();
    await expect(done).toBeInViewport({ ratio: 1 });

    await envelope(page, "Gas").check();
    const gas = await rows(page).count();
    expect(gas).toBeLessThan(total);
    await envelope(page, "No envelope").check();
    expect(await rows(page).count()).toBeGreaterThan(gas);
    await done.click();

    // Icon only: as tall as the search box, which takes the rest of the row
    await expect(trigger(page)).toHaveAccessibleName(
      "Filter & sort, sorted by Date (newest first), 2 filters active",
    );
    await expect(trigger(page)).toHaveText("3");
    const button = (await trigger(page).boundingBox())!;
    const search = (await page.getByLabel("Search").boundingBox())!;
    expect(button.height).toBe(search.height);
    expect(button.y).toBe(search.y);
    expect(button.width).toBeLessThan(80);

    await page.reload();
    await trigger(page).click();
    await expect(envelope(page, "Gas")).toBeChecked();
    await envelope(page, "No envelope").uncheck();
    await done.click();
    await expect(rows(page)).toHaveCount(gas);
    await trigger(page).click();
    await expect(envelope(page, "Gas")).toBeChecked();
    await expect(envelope(page, "No envelope")).not.toBeChecked();
    await panel(page).getByRole("button", { name: "Clear filters" }).click();
    await expect(rows(page)).toHaveCount(total);
  });
});
