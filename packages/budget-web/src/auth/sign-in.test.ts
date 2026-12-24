import { beforeEach, describe, expect, it, vi } from "vitest";
import { MemoryKeyValueStore } from "../crypto/kv-store.ts";
import { createServices } from "../services.ts";
import {
  CLIENT_ID,
  fakeGas,
  GAS,
  OTHER_GAS,
  SESSION,
} from "../test/fake-gas-auth.ts";
import { pkceChallenge } from "./google-sign-in.ts";

let gas: ReturnType<typeof fakeGas>;
let services: ReturnType<typeof createServices>;
let vaultStore: MemoryKeyValueStore;

beforeEach(() => {
  gas = fakeGas();
  vaultStore = new MemoryKeyValueStore();
  services = createServices({
    vaultStore,
    cacheStore: new MemoryKeyValueStore(),
    fetchImpl: gas.fetchImpl as unknown as typeof fetch,
  });
});

const actions = () => gas.sent.map((s) => s.req.action);

describe("Google sign-in flow", () => {
  it("start asks the budget for its client ID, keeps the secrets encrypted and returns Google's URL", async () => {
    const authorizeUrl = await services.signIn.start(GAS);
    const url = new URL(authorizeUrl);
    expect(url.origin).toBe("https://accounts.google.com");
    expect(url.searchParams.get("client_id")).toBe(CLIENT_ID);
    expect(url.searchParams.get("redirect_uri")).toBe(
      `${window.location.origin}/`,
    );
    expect(actions()).toEqual(["getAuthConfig"]);
    // The getAuthConfig request carries no credentials
    expect(gas.sent[0].req).not.toHaveProperty("apiKey");
    expect(gas.sent[0].req).not.toHaveProperty("session");
    const pending = await services.vault.loadPending();
    expect(pending?.gasWebAppUrl).toBe(GAS);
    expect(url.searchParams.get("state")).toBe(pending?.state);
    expect(url.searchParams.get("code_challenge")).toBe(
      await pkceChallenge(pending!.verifier),
    );
    expect(url.searchParams.has("code_verifier")).toBe(false);
  });

  it("start refuses when the budget has Google sign-in turned off", async () => {
    gas.setMode({ apiKey: true, google: false });
    await expect(services.signIn.start(GAS)).rejects.toThrow(
      /Google sign-in is not turned on/,
    );
    expect(await services.vault.loadPending()).toBeNull();
  });

  it("completes: hands the code over, claims it with the verifier, stores the session in the vault", async () => {
    const params = gas.approve(await services.signIn.start(GAS));
    const outcome = await services.signIn.completeRedirect(params);
    expect(outcome).toEqual({
      kind: "signed-in",
      email: "editor@example.com",
      role: "editor",
    });
    expect(actions()).toEqual(["getAuthConfig", "oauthCallback", "oauthClaim"]);
    const [, callback, claim] = gas.sent;
    expect(callback.url).toBe(GAS);
    expect(callback.req).toMatchObject({
      state: params.state,
      code: params.code,
      redirectUri: `${window.location.origin}/`,
    });
    expect(callback.req).not.toHaveProperty("codeVerifier");
    expect(claim.req).toMatchObject({
      state: params.state,
      codeVerifier: expect.stringMatching(/^[A-Za-z0-9_-]{64}$/),
      nonce: expect.any(String),
      deviceLabel: expect.any(String),
    });
    expect(claim.req).not.toHaveProperty("code");
    expect(await services.vault.load()).toEqual({
      gasWebAppUrl: GAS,
      session: SESSION,
      email: "editor@example.com",
      role: "editor",
    });
    expect(await services.vault.loadPending()).toBeNull();
    // The session is stored only encrypted
    expect(JSON.stringify([...vaultStore.data.entries()])).not.toContain(
      SESSION,
    );

    // Later requests carry the session in the body, not an API key
    await services.api({ action: "getState" });
    const last = gas.sent.at(-1)!.req;
    expect(last.session).toBe(SESSION);
    expect(last).not.toHaveProperty("apiKey");
  });

  it("a replayed redirect cannot be completed twice", async () => {
    const params = gas.approve(await services.signIn.start(GAS));
    expect((await services.signIn.completeRedirect(params)).kind).toBe(
      "signed-in",
    );
    const again = await services.signIn.completeRedirect(params);
    expect(again.kind).not.toBe("signed-in");
    expect(actions().filter((a) => a === "oauthClaim")).toHaveLength(1);
  });

  it("refuses a foreign state while a different sign-in is pending (try again, nothing sent)", async () => {
    await services.signIn.start(GAS);
    const sentBefore = gas.sent.length;
    const outcome = await services.signIn.completeRedirect({
      code: "4/foreign",
      state: "x".repeat(43),
    });
    expect(outcome).toEqual({
      kind: "try-again",
      message: expect.stringMatching(/didn't come back to the app/),
    });
    expect(gas.sent.length).toBe(sentBefore);
  });

  it("an expired pending sign-in asks to try again", async () => {
    vi.useFakeTimers({ toFake: ["Date"] });
    try {
      const params = gas.approve(await services.signIn.start(GAS));
      vi.setSystemTime(Date.now() + 11 * 60 * 1000);
      expect((await services.signIn.completeRedirect(params)).kind).toBe(
        "try-again",
      );
      expect(await services.vault.loadPending()).toBeNull();
    } finally {
      vi.useRealTimers();
    }
  });

  it("a cancelled sign-in asks to try again", async () => {
    await services.signIn.start(GAS);
    const outcome = await services.signIn.completeRedirect({
      error: "access_denied",
      state: "x",
    });
    expect(outcome).toEqual({
      kind: "try-again",
      message: expect.stringMatching(/cancelled/),
    });
    expect(await services.vault.loadPending()).toBeNull();
  });

  it("a redirect with nothing usable asks to try again and never crashes", async () => {
    for (const params of [{}, { code: "4/x" }, { code: "4/x", state: "junk" }])
      expect((await services.signIn.completeRedirect(params)).kind).toBe(
        "try-again",
      );
    expect(gas.sent).toEqual([]);
  });

  it("shows the server's reason when the account is not shared", async () => {
    gas.failClaim({
      code: "unauthorized",
      message:
        "This Google account (x@example.com) isn't shared on this budget.",
    });
    const params = gas.approve(await services.signIn.start(GAS));
    expect(await services.signIn.completeRedirect(params)).toEqual({
      kind: "error",
      message:
        "This Google account (x@example.com) isn't shared on this budget.",
    });
    expect(await services.vault.load()).toBeNull();
    expect(await services.vault.loadPending()).toBeNull();
  });

  it("clears the old budget's local data when signing in to a different URL", async () => {
    await services.vault.save({ gasWebAppUrl: OTHER_GAS, apiKey: "KEY" });
    const clear = vi.spyOn(services.engine, "clearLocalData");
    const params = gas.approve(await services.signIn.start(GAS));
    await services.signIn.completeRedirect(params);
    expect(clear).toHaveBeenCalled();
  });
});

describe("hand-off when the redirect lands outside the app (installed iOS app)", () => {
  /** The app (context A) starts; Google sends the browser to another context (B, no pending) */
  async function landElsewhere() {
    const params = gas.approve(await services.signIn.start(GAS));
    const elsewhere = createServices({
      vaultStore: new MemoryKeyValueStore(),
      cacheStore: new MemoryKeyValueStore(),
      fetchImpl: gas.fetchImpl as unknown as typeof fetch,
    });
    return { params, elsewhere };
  }

  it("the other context asks before handing the code over, then tells the person to return to the app", async () => {
    const { params, elsewhere } = await landElsewhere();
    const outcome = await elsewhere.signIn.completeRedirect(params);
    expect(outcome.kind).toBe("confirm-handoff");
    if (outcome.kind !== "confirm-handoff") return;
    // The page names the exact target: host + path with the deployment ID suffix
    expect(outcome.target).toBe("script.google.com/macros/s/…TEST/exec");
    expect(outcome.shortId).toBe("…TEST");
    // Nothing is sent until the person confirms
    expect(actions()).toEqual(["getAuthConfig"]);
    expect(await outcome.confirm()).toEqual({ kind: "handed-off" });
    expect(actions()).toEqual(["getAuthConfig", "oauthCallback"]);
    expect(gas.sent[1].url).toBe(GAS);
    // The other context never gets a session
    expect(await elsewhere.vault.load()).toBeNull();

    // Back in the app: finishing the pending sign-in claims the code
    expect(await services.signIn.finishPending()).toEqual({
      kind: "signed-in",
      email: "editor@example.com",
      role: "editor",
    });
    expect((await services.vault.load())?.session).toBe(SESSION);
  });

  it("the app waits while the code has not been handed over yet, keeping the pending sign-in", async () => {
    await services.signIn.start(GAS);
    expect(await services.signIn.finishPending()).toEqual({ kind: "waiting" });
    expect(await services.vault.loadPending()).not.toBeNull();
    await services.signIn.cancelPending();
    expect(await services.signIn.finishPending()).toBeNull();
  });

  it("a stolen code and state are useless without the verifier", async () => {
    const { params, elsewhere } = await landElsewhere();
    const outcome = await elsewhere.signIn.completeRedirect(params);
    if (outcome.kind === "confirm-handoff") await outcome.confirm();
    // An attacker claims with a verifier of their own
    const res = await gas.fetchImpl(GAS, {
      body: JSON.stringify({
        apiVersion: 1,
        action: "oauthClaim",
        state: params.state,
        codeVerifier: "a".repeat(64),
        nonce: "n".repeat(43),
      }),
    } as RequestInit);
    expect(JSON.parse(await res.text()).ok).toBe(false);
    // ...and the code is used up, so the real app must start over
    expect((await services.signIn.finishPending())?.kind).toBe("try-again");
  });
});

describe("signing out and auth failures", () => {
  async function signedIn() {
    const params = gas.approve(await services.signIn.start(GAS));
    await services.signIn.completeRedirect(params);
  }

  it("sign out deletes the session on the server and locally", async () => {
    await signedIn();
    await services.signOut();
    const req = gas.sent.at(-1)!.req;
    expect(req).toMatchObject({ action: "signOut", session: SESSION });
    expect(await services.vault.load()).toBeNull();
  });

  it("sign out still forgets the session locally when the server is unreachable", async () => {
    await signedIn();
    gas.fetchImpl.mockRejectedValueOnce(new Error("offline"));
    await services.signOut();
    expect(await services.vault.load()).toBeNull();
  });

  it("an expired session asks to sign in to sync", async () => {
    await services.vault.save({
      gasWebAppUrl: GAS,
      session: `s1.00000000-0000-4000-8000-000000000009.${"cd".repeat(32)}`,
      email: "editor@example.com",
      role: "editor",
    });
    await expect(services.api({ action: "getState" })).rejects.toMatchObject({
      code: "unauthorized",
      message: "Sign in to sync. Your sign-in expired. Sign in again.",
      needsSettings: true,
    });
  });

  it("reports the signed-in account without exposing the session", async () => {
    expect(await services.getAccount()).toBeNull();
    await signedIn();
    expect(await services.getAccount()).toEqual({
      method: "google",
      email: "editor@example.com",
      role: "editor",
    });
    await services.vault.save({ gasWebAppUrl: GAS, apiKey: "KEY" });
    expect(await services.getAccount()).toEqual({ method: "apiKey" });
  });

  it("getAuthConfig uses the given URL, or the saved one", async () => {
    expect(await services.getAuthConfig(GAS)).toEqual({
      apiKey: true,
      google: true,
      clientId: CLIENT_ID,
    });
    expect(await services.getAuthConfig()).toBeNull();
    await services.vault.save({ gasWebAppUrl: OTHER_GAS, apiKey: "KEY" });
    await services.getAuthConfig();
    expect(gas.sent.at(-1)!.url).toBe(OTHER_GAS);
  });
});
