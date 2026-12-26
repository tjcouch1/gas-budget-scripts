import type { Page } from "@playwright/test";
import { BACKEND, connect, expect, GAS_URL, test } from "./helpers.ts";

/**
 * App links (`#gas=<url>`, the sheet menu "Get app link") and the sign-in hand-off page: a link
 * fills the URL only when none is saved, a different one needs an explicit confirm, and the
 * script's short ID and the link safety warning are shown where it matters.
 */
const OTHER_GAS = `${BACKEND}/macros/s/attacker99/exec`;
const WARNING =
  "Only use the sign-in link from your own budget sheet. A bad link could let someone act on your behalf.";

async function openAppLink(page: Page, gasUrl: string) {
  // A full load (not a same-document hash change), like opening the link
  await page.goto("about:blank");
  await page.goto(`/#gas=${encodeURIComponent(gasUrl)}`);
}

test.describe("app links", () => {
  test("fills Settings when nothing is saved, with the script ID and the warning", async ({
    page,
    sheetName,
  }) => {
    expect(sheetName).toBeTruthy();
    await openAppLink(page, GAS_URL);
    const dialog = page.getByRole("dialog", { name: "Connection settings" });
    await expect(dialog.getByLabel("Web app URL")).toHaveValue(GAS_URL);
    await expect(dialog.getByTestId("script-id")).toContainText(
      "Budget script ID: …demo",
    );
    await expect(dialog.getByTestId("sign-in-area")).toContainText(WARNING);
    // The link leaves the address bar
    expect(new URL(page.url()).hash).toBe("");
  });

  test("a link to a different script warns, keeps the current one by default, and replaces only on confirm", async ({
    page,
    sheetName,
  }) => {
    expect(sheetName).toBeTruthy();
    await connect(page);

    await openAppLink(page, OTHER_GAS);
    const warning = page.getByRole("alertdialog", {
      name: "This link points to a different budget script",
    });
    await expect(warning).toContainText("…demo → …cker99");
    await expect(warning).toContainText(
      "A wrong link can let someone act as you.",
    );
    await expect(
      warning.getByRole("button", { name: "Keep my current script" }),
    ).toBeFocused();
    await page.keyboard.press("Enter");
    await expect(warning).toHaveCount(0);
    await expect(
      page.getByRole("dialog", { name: "Connection settings" }),
    ).toHaveCount(0);
    await expect(page.getByLabel("Pay period", { exact: true })).toBeVisible();

    await openAppLink(page, OTHER_GAS);
    await warning
      .getByRole("button", { name: "Replace with the new script" })
      .click();
    const dialog = page.getByRole("dialog", { name: "Connection settings" });
    await expect(dialog.getByLabel("Web app URL")).toHaveValue(OTHER_GAS);
    await expect(dialog.getByTestId("script-id")).toContainText("…cker99");
  });

  test("a link to the saved script shows no warning", async ({
    page,
    sheetName,
  }) => {
    expect(sheetName).toBeTruthy();
    await connect(page);
    await openAppLink(page, GAS_URL);
    await expect(
      page.getByRole("dialog", { name: "Connection settings" }),
    ).toBeVisible();
    await expect(page.getByRole("alertdialog")).toHaveCount(0);
  });

  test("a whole app link pasted into Settings becomes the web app URL", async ({
    page,
    sheetName,
  }) => {
    expect(sheetName).toBeTruthy();
    await page.goto("/");
    const dialog = page.getByRole("dialog", { name: "Connection settings" });
    const field = dialog.getByLabel("Web app URL");
    await field.fill(
      `https://app.example.com/budget/#gas=${encodeURIComponent(GAS_URL)}`,
    );
    await expect(field).toHaveValue(GAS_URL);
    await expect(
      dialog.getByRole("button", { name: "Sign in with Google" }),
    ).toBeVisible();
  });

  test("pasting a link to a different script into Settings warns first", async ({
    page,
    sheetName,
  }) => {
    expect(sheetName).toBeTruthy();
    await connect(page);
    await page.getByRole("button", { name: "Settings" }).click();
    const dialog = page.getByRole("dialog", { name: "Connection settings" });
    await dialog
      .getByLabel("Web app URL")
      .fill(
        `https://app.example.com/budget/#gas=${encodeURIComponent(OTHER_GAS)}`,
      );
    const warning = page.getByRole("alertdialog");
    await expect(warning).toContainText("…demo → …cker99");
    await page.keyboard.press("Escape");
    await expect(warning).toHaveCount(0);
    await expect(dialog.getByLabel("Web app URL")).toHaveValue("");
  });

  test("the sign-in hand-off page names the target script and warns", async ({
    page,
    sheetName,
  }) => {
    expect(sheetName).toBeTruthy();
    // A sign-in that started in another context (e.g. the installed app) lands here
    const random = "r".repeat(43);
    const encoded = Buffer.from(GAS_URL).toString("base64url");
    await page.goto(`/?code=4%2Ffake&state=${random}.${encoded}`);
    await expect(page.getByRole("button", { name: "Continue" })).toBeVisible();
    await expect(
      page.getByText("127.0.0.1:8788/macros/s/…demo/exec"),
    ).toBeVisible();
    await expect(page.getByText(WARNING)).toBeVisible();
  });
});
