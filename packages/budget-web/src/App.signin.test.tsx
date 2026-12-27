import { describe, expect, it, vi } from "vitest";
import { render, screen, waitFor, within } from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import { App } from "./App.tsx";
import { MemoryKeyValueStore } from "./crypto/kv-store.ts";
import { createServices } from "./services.ts";
import type { RedirectParams } from "./auth/google-sign-in.ts";
import { fakeGas, GAS, OTHER_GAS, SESSION } from "./test/fake-gas-auth.ts";
import { makeRow, makeState } from "./test/fixtures.ts";

const LINK_WARNING =
  "Only use the sign-in link from your own budget sheet\\. A bad link could let someone act on your behalf\\.";

function newServices(gas = fakeGas()) {
  const cacheStore = new MemoryKeyValueStore();
  const services = createServices({
    vaultStore: new MemoryKeyValueStore(),
    cacheStore,
    fetchImpl: gas.fetchImpl as unknown as typeof fetch,
    navigate: vi.fn(),
  });
  return { gas, services, cacheStore };
}

function renderApp(
  services: ReturnType<typeof createServices>,
  props: { redirect?: RedirectParams | null; appLinkUrl?: string | null } = {},
) {
  render(<App services={services} {...props} />);
  return userEvent.setup();
}

describe("App: coming back from Google", () => {
  it("finishes sign-in, says who is signed in, and loads the budget with the session", async () => {
    const { gas, services } = newServices();
    const params = gas.approve(await services.signIn.start(GAS));
    renderApp(services, { redirect: params });
    expect(
      await screen.findByText(/Signed in as editor@example\.com/),
    ).toBeVisible();
    await waitFor(() =>
      expect(
        gas.sent.some(
          (s) => s.req.action === "getState" && s.req.session === SESSION,
        ),
      ).toBe(true),
    );
    // Settings does not pop up over it
    expect(
      screen.queryByRole("dialog", { name: "Connection settings" }),
    ).toBeNull();
  });

  it("shows a clear try-again state when the redirect has no matching sign-in, never a crash", async () => {
    const { gas, services } = newServices();
    const user = renderApp(services, {
      redirect: { code: "4/x", state: "not-a-valid-state" },
    });
    expect(
      await screen.findByText(
        "Sign-in didn't come back to the app — try again.",
      ),
    ).toBeVisible();
    expect(gas.sent).toEqual([]);
    await user.click(screen.getByRole("button", { name: "Try again" }));
    expect(
      await screen.findByRole("dialog", { name: "Connection settings" }),
    ).toBeVisible();
  });

  it("shows the server's own reason until dismissed, wrapping long addresses", async () => {
    const { gas, services } = newServices();
    const reason =
      "Google refused the sign-in (HTTP 400, redirect_uri_mismatch). The owner must add this Authorized redirect URI to the Google Cloud OAuth client, exactly: https://app.example.com/budget/test/";
    gas.failClaim({ code: "unauthorized", message: reason });
    const params = gas.approve(await services.signIn.start(GAS));
    const user = renderApp(services, { redirect: params });
    const text = await screen.findByText(reason);
    expect(text).toHaveClass("wrap-anywhere");
    await new Promise((resolve) => setTimeout(resolve, 300));
    expect(text).toBeVisible();
    const banner = within(text.closest<HTMLElement>("[role=alert]")!);
    await user.click(banner.getByRole("button", { name: "Dismiss" }));
    expect(screen.queryByText(reason)).toBeNull();
  });

  it("outside the app: hands the code over only after confirming, then says to return to the app", async () => {
    const { gas, services } = newServices();
    const params = gas.approve(await services.signIn.start(GAS));
    // The redirect opens in another context (e.g. Safari instead of the installed app)
    const elsewhere = newServices(gas).services;
    const user = renderApp(elsewhere, { redirect: params });
    const continueButton = await screen.findByRole("button", {
      name: "Continue",
    });
    // The hand-off page names the exact target and warns about links
    expect(
      screen.getByText(/script\.google\.com\/macros\/s\/…TEST\/exec/),
    ).toBeVisible();
    expect(screen.getByText(/…TEST/, { selector: "strong" })).toBeVisible();
    expect(screen.getByText(new RegExp(LINK_WARNING))).toBeVisible();
    await user.click(continueButton);
    expect(
      await screen.findByText("Sign-in finished — return to the Budget app."),
    ).toBeVisible();
    expect(gas.sent.map((s) => s.req.action)).toEqual([
      "getAuthConfig",
      "oauthCallback",
    ]);
    expect(await elsewhere.vault.load()).toBeNull();
  });

  it("in the app: waits for a hand-off and finishes with the Finish sign-in button", async () => {
    const { gas, services } = newServices();
    const params = gas.approve(await services.signIn.start(GAS));
    const user = renderApp(services);
    expect(
      await screen.findByRole("button", { name: "Finish sign-in" }),
    ).toBeVisible();
    // Meanwhile the other context handed the code over
    const elsewhere = newServices(gas).services;
    const outcome = await elsewhere.signIn.completeRedirect(params);
    if (outcome.kind === "confirm-handoff") await outcome.confirm();
    await user.click(screen.getByRole("button", { name: "Finish sign-in" }));
    expect(
      await screen.findByText(/Signed in as editor@example\.com/),
    ).toBeVisible();
    expect((await services.vault.load())?.session).toBe(SESSION);
  });

  it("finishes a handed-off sign-in by itself when the app comes back to the foreground", async () => {
    const { gas, services } = newServices();
    const params = gas.approve(await services.signIn.start(GAS));
    renderApp(services);
    await screen.findByRole("button", { name: "Finish sign-in" });
    const elsewhere = newServices(gas).services;
    const outcome = await elsewhere.signIn.completeRedirect(params);
    if (outcome.kind === "confirm-handoff") await outcome.confirm();
    window.dispatchEvent(new Event("focus"));
    expect(
      await screen.findByText(/Signed in as editor@example\.com/),
    ).toBeVisible();
  });

  it("an app link opens Settings with the web app URL filled in", async () => {
    const { services } = newServices();
    renderApp(services, { appLinkUrl: GAS });
    const dialog = await screen.findByRole("dialog", {
      name: "Connection settings",
    });
    expect(dialog.querySelector("input[type=url]")).toHaveValue(GAS);
  });
});

describe("App: an app link when a budget script is already saved", () => {
  async function savedServices() {
    const { gas, services } = newServices();
    await services.vault.save({
      gasWebAppUrl: GAS,
      session: SESSION,
      email: "editor@example.com",
      role: "editor",
    });
    return { gas, services };
  }

  it("the same script: no warning, nothing replaced", async () => {
    const { services } = await savedServices();
    renderApp(services, { appLinkUrl: GAS });
    await screen.findByRole("dialog", { name: "Connection settings" });
    expect(
      screen.queryByRole("alertdialog", { name: /different budget script/i }),
    ).toBeNull();
    expect((await services.vault.load())?.gasWebAppUrl).toBe(GAS);
  });

  it("a different script: warns, and keeping the current one is the default", async () => {
    const { services } = await savedServices();
    const user = renderApp(services, { appLinkUrl: OTHER_GAS });
    const warning = await screen.findByRole("alertdialog", {
      name: /different budget script/i,
    });
    expect(warning).toHaveTextContent("…TEST → …OTHER");
    expect(warning).toHaveTextContent(
      'Only continue if you got this link directly from your own budget sheet\'s "Get app link". A wrong link can let someone act as you.',
    );
    const keep = screen.getByRole("button", { name: "Keep my current script" });
    expect(keep).toHaveFocus();
    // Never filled in behind the warning
    expect(
      screen.queryByRole("dialog", { name: "Connection settings" }),
    ).toBeNull();
    await user.keyboard("{Enter}");
    expect(
      screen.queryByRole("alertdialog", { name: /different budget script/i }),
    ).toBeNull();
    expect(
      screen.queryByRole("dialog", { name: "Connection settings" }),
    ).toBeNull();
    expect((await services.vault.load())?.gasWebAppUrl).toBe(GAS);
  });

  it("a different script: replacing needs an explicit confirm, then fills Settings", async () => {
    const { services } = await savedServices();
    const user = renderApp(services, { appLinkUrl: OTHER_GAS });
    await screen.findByRole("alertdialog", {
      name: /different budget script/i,
    });
    await user.click(
      screen.getByRole("button", { name: "Replace with the new script" }),
    );
    const dialog = await screen.findByRole("dialog", {
      name: "Connection settings",
    });
    expect(dialog.querySelector("input[type=url]")).toHaveValue(OTHER_GAS);
    // Nothing saved until the person signs in or saves there
    expect((await services.vault.load())?.gasWebAppUrl).toBe(GAS);
  });
});

describe("App: an expired session", () => {
  it("asks to sign in to sync and keeps queued changes, without storing credentials in the queue", async () => {
    const { gas, services, cacheStore } = newServices();
    await services.vault.save({
      gasWebAppUrl: GAS,
      session: SESSION,
      email: "editor@example.com",
      role: "editor",
    });
    const user = renderApp(services);
    await waitFor(() => expect(services.engine.getSnapshot().ready).toBe(true));
    await waitFor(() =>
      expect(services.engine.getSnapshot().refreshing).toBe(false),
    );
    gas.expireSessions();
    const state = makeState([makeRow(0, { name: "Aldi" })]);
    services.engine.enqueueUpdate(state.sheetName, state.transactions[0]!, {
      envelope: "Gas",
    });
    await services.engine.flush();
    expect(
      (await screen.findAllByText(/Sign in to sync/)).length,
    ).toBeGreaterThan(0);
    expect(services.engine.getSnapshot().queue).toHaveLength(1);
    await user.click(screen.getByRole("button", { name: "Open Settings" }));
    expect(
      await screen.findByRole("dialog", { name: "Connection settings" }),
    ).toBeVisible();
    const persisted = JSON.stringify([...cacheStore.data.entries()]);
    expect(persisted).not.toContain(SESSION);
    expect(persisted).not.toContain('"session"');
  });
});
