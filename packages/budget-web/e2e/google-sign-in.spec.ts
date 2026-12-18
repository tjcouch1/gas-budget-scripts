import type { Page } from "@playwright/test";
import {
  backend,
  expect,
  findRow,
  GAS_URL,
  syncedPill,
  test,
} from "./helpers.ts";

/**
 * Google sign-in against the demo backend: its fake Google account picker
 * (`/__debug/oauth/authorize`, dev only) and fake token endpoint stand in for Google. The demo
 * sheet is shared with owner@example.com (the account the script runs as) and editor@example.com.
 */
async function signInWithGoogle(page: Page, email: string) {
  await page.goto("/");
  const dialog = page.getByRole("dialog", { name: "Connection settings" });
  await dialog.getByLabel("Web app URL").fill(GAS_URL);
  await dialog.getByRole("button", { name: "Sign in with Google" }).click();
  // The whole window goes to the (fake) Google account picker
  await expect(page).toHaveTitle(/Fake Google sign-in/);
  await page.getByRole("link", { name: `Continue as ${email}` }).click();
  // ...and comes back to the app root, which finishes the sign-in
  await expect(page.getByText(`Signed in as ${email}`)).toBeVisible();
  // The one-time code never stays in the address bar
  expect(new URL(page.url()).search).toBe("");
  await expect(page.getByLabel("Pay period", { exact: true })).toBeVisible();
  await expect(syncedPill(page)).toBeVisible();
}

async function openVariablesAndFetch(page: Page) {
  await page.getByRole("button", { name: "Settings" }).click();
  await page.getByRole("button", { name: "Customize variables" }).click();
  const dialog = page.getByRole("dialog", { name: "Customize variables" });
  await dialog.getByRole("tab", { name: "Emails" }).click();
  await dialog.getByRole("button", { name: "Fetch emails" }).click();
  await expect(dialog.getByTestId("server-query")).toBeVisible();
  return dialog;
}

const PRIVATE_BODY = "Private receipt body for the owner only";

test.describe("Google sign-in", () => {
  test("sign in, sync a change with the session, then sign out", async ({
    page,
    sheetName,
  }) => {
    await signInWithGoogle(page, "editor@example.com");

    // Data loads, and a change in the sheet syncs, with the Google session
    await expect(page.getByText("Sample Cafe").first()).toBeVisible();
    const row = findRow(await backend.dump(sheetName), "Sample Cafe");
    await backend.mutate(sheetName, row.rowIndex, {
      name: "Changed in the sheet",
    });
    await page.getByRole("button", { name: "Sync now" }).click();
    await expect(page.getByText("Changed in the sheet").first()).toBeVisible();

    // Settings shows who is signed in; sign out this device
    await page.getByRole("button", { name: "Settings" }).click();
    const dialog = page.getByRole("dialog", { name: "Connection settings" });
    await expect(dialog).toContainText(
      "Signed in as editor@example.com (editor)",
    );
    await dialog.getByRole("button", { name: "Sign out this device" }).click();
    await expect(dialog.getByText("Signed out on this device.")).toBeVisible();
    await expect(dialog.getByText(/Signed in as/)).toHaveCount(0);
  });

  test("a redirect without a matching sign-in shows try again, not a crash", async ({
    page,
    sheetName,
  }) => {
    expect(sheetName).toBeTruthy();
    await page.goto("/?code=4%2Fstale&state=stale-state");
    await expect(
      page.getByText("Sign-in didn't come back to the app — try again."),
    ).toBeVisible();
    expect(new URL(page.url()).search).toBe("");
  });

  test("only the owner sees receipt email bodies in the rules preview", async ({
    page,
    sheetName,
  }) => {
    expect(sheetName).toBeTruthy();
    await backend.addThreads([
      {
        from: "Chase <no.reply.alerts@chase.com>",
        subject: "You made a $7.00 transaction with Body Test Shop",
        body: PRIVATE_BODY,
      },
    ]);

    await signInWithGoogle(page, "owner@example.com");
    let dialog = await openVariablesAndFetch(page);
    await expect(dialog.getByRole("note")).toHaveCount(0);
    await dialog.getByRole("tab", { name: /^Results/ }).click();
    await expect(
      dialog.getByRole("article", { name: /Body Test Shop/ }),
    ).toContainText(PRIVATE_BODY);

    // Same browser: sign out, then sign in as an editor
    await page.keyboard.press("Escape");
    await page.getByRole("button", { name: "Settings" }).click();
    await page.getByRole("button", { name: "Sign out this device" }).click();
    await expect(page.getByText("Signed out on this device.")).toBeVisible();
    await signInWithGoogle(page, "editor@example.com");
    dialog = await openVariablesAndFetch(page);
    await expect(dialog.getByRole("note")).toContainText(
      "Email bodies are shown only to the budget's owner",
    );
    await dialog.getByRole("tab", { name: /^Results/ }).click();
    await expect(
      dialog.getByRole("article", { name: /Body Test Shop/ }),
    ).not.toContainText(PRIVATE_BODY);
  });
});
