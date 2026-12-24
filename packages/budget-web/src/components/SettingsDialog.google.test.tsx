import { describe, expect, it, vi } from "vitest";
import { render, screen, waitFor } from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import { MemoryKeyValueStore } from "../crypto/kv-store.ts";
import { createServices } from "../services.ts";
import { CLIENT_ID, fakeGas, GAS, SESSION } from "../test/fake-gas-auth.ts";
import { SettingsDialog } from "./SettingsDialog.tsx";

async function setup(
  options: {
    mode?: { apiKey: boolean; google: boolean };
    signedIn?: boolean;
    initialUrl?: string;
  } = {},
) {
  const gas = fakeGas();
  if (options.mode) gas.setMode(options.mode);
  const navigate = vi.fn();
  const services = createServices({
    vaultStore: new MemoryKeyValueStore(),
    cacheStore: new MemoryKeyValueStore(),
    fetchImpl: gas.fetchImpl as unknown as typeof fetch,
    navigate,
  });
  if (options.signedIn)
    await services.vault.save({
      gasWebAppUrl: GAS,
      session: SESSION,
      email: "editor@example.com",
      role: "editor",
    });
  const onChanged = vi.fn();
  render(
    <SettingsDialog
      services={services}
      onClose={() => {}}
      onChanged={onChanged}
      onOpenVariables={() => {}}
      initialUrl={options.initialUrl}
    />,
  );
  return { gas, services, navigate, onChanged, user: userEvent.setup() };
}

describe("SettingsDialog: Google sign-in", () => {
  it("offers Sign in with Google once the URL's budget supports it, and sends the window to Google", async () => {
    const { user, navigate, services } = await setup();
    expect(
      screen.queryByRole("button", { name: "Sign in with Google" }),
    ).toBeNull();
    await user.type(screen.getByLabelText("Web app URL"), GAS);
    await user.click(
      await screen.findByRole("button", { name: "Sign in with Google" }),
    );
    await waitFor(() => expect(navigate).toHaveBeenCalled());
    const target = new URL(navigate.mock.calls[0][0] as string);
    expect(target.origin).toBe("https://accounts.google.com");
    expect(target.searchParams.get("client_id")).toBe(CLIENT_ID);
    expect((await services.vault.loadPending())?.gasWebAppUrl).toBe(GAS);
  });

  it("shows the typed URL's short script ID and that it must match the sheet's Get app link", async () => {
    const { user } = await setup();
    expect(screen.queryByText(/Budget script ID/)).toBeNull();
    await user.type(screen.getByLabelText("Web app URL"), GAS);
    const id = await screen.findByTestId("script-id");
    expect(id).toHaveTextContent("Budget script ID: …TEST");
    expect(id).toHaveTextContent(
      /must match the ID that "Get app link" shows in your own budget sheet/,
    );
  });

  it("shows the saved script's short ID when the URL field is empty", async () => {
    await setup({ signedIn: true });
    expect(await screen.findByTestId("script-id")).toHaveTextContent(
      "Budget script ID: …TEST",
    );
  });

  it("names the script and warns about links next to Sign in with Google", async () => {
    const { user } = await setup();
    await user.type(screen.getByLabelText("Web app URL"), GAS);
    await screen.findByRole("button", { name: "Sign in with Google" });
    const area = screen.getByTestId("sign-in-area");
    expect(area).toHaveTextContent("Signs in to budget script …TEST");
    expect(area).toHaveTextContent(
      "Only use the sign-in link from your own budget sheet. A bad link could let someone act on your behalf.",
    );
  });

  it("hides the API key when the budget accepts only Google sign-in", async () => {
    const { user } = await setup({ mode: { apiKey: false, google: true } });
    expect(screen.getByLabelText("API key")).toBeInTheDocument();
    await user.type(screen.getByLabelText("Web app URL"), GAS);
    await screen.findByRole("button", { name: "Sign in with Google" });
    expect(screen.queryByLabelText("API key")).toBeNull();
  });

  it("shows no Google button for an API-key-only budget", async () => {
    const { user, gas } = await setup({
      mode: { apiKey: true, google: false },
    });
    await user.type(screen.getByLabelText("Web app URL"), GAS);
    await waitFor(() =>
      expect(gas.sent.some((s) => s.req.action === "getAuthConfig")).toBe(true),
    );
    expect(
      screen.queryByRole("button", { name: "Sign in with Google" }),
    ).toBeNull();
    expect(screen.getByLabelText("API key")).toBeInTheDocument();
  });

  it("is prefilled from an app link", async () => {
    await setup({ initialUrl: GAS });
    expect(screen.getByLabelText("Web app URL")).toHaveValue(GAS);
    expect(
      await screen.findByRole("button", { name: "Sign in with Google" }),
    ).toBeInTheDocument();
  });

  it("shows who is signed in and signs this device out", async () => {
    const { user, gas, services, onChanged } = await setup({ signedIn: true });
    expect(
      await screen.findByText(/Signed in as editor@example\.com \(editor\)/),
    ).toBeInTheDocument();
    await user.click(
      screen.getByRole("button", { name: "Sign out this device" }),
    );
    expect(await screen.findByText(/Signed out on this device/)).toBeVisible();
    expect(gas.sent.at(-1)?.req).toMatchObject({
      action: "signOut",
      session: SESSION,
    });
    expect(await services.vault.load()).toBeNull();
    expect(onChanged).toHaveBeenCalled();
    expect(screen.queryByText(/Signed in as/)).toBeNull();
  });
});
