/* eslint-disable @typescript-eslint/no-explicit-any */
/**
 * Google sign-in and sessions (README "Google sign-in"): the API called through `doPost` with the
 * mocks, Google's token endpoint answered by `FakeGoogleOAuth` via the `UrlFetchApp` mock.
 */
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { chasePurchaseEmail } from "./fixtures/receipts";
import {
  addTransactionSheet,
  addVariablesSheet,
  FakeGoogleOAuth,
  GasEnv,
  getEnv,
  GOOGLE_TOKEN_URL,
  makeThread,
  MockTextOutput,
  pkceChallenge,
} from "./gas-mocks";

const load = () => import("../src/index");

const KEY = "test-api-key-0123456789abcdef";
const CLIENT_ID = "test-client.apps.googleusercontent.com";
const SECRET = "test-client-secret";
const APP_URL = "https://app.example.com/budget/";
const OWNER = "owner@example.com";
const EDITOR = "editor@example.com";
const VIEWER = "viewer@example.com";
const STRANGER = "stranger@example.com";
const DAY = 24 * 60 * 60 * 1000;
const T0 = new Date("2024-03-05T12:00:00Z");

let env: GasEnv;
let google: FakeGoogleOAuth;
let props: GasEnv["PropertiesService"]["scriptProperties"];

beforeEach(() => {
  env = getEnv();
  props = env.PropertiesService.scriptProperties;
  addVariablesSheet(env);
  addTransactionSheet(env, "3/1/2024 - 3/15/2024");
  env.spreadsheet.owner = OWNER;
  env.spreadsheet.editors = [OWNER, EDITOR];
  env.spreadsheet.viewers = [VIEWER];
  env.Session.effectiveUserEmail = OWNER;
  props.setProperty("AUTH_MODE", "google");
  props.setProperty("OAUTH_CLIENT_ID", CLIENT_ID);
  props.setProperty("OAUTH_CLIENT_SECRET", SECRET);
  props.setProperty("APP_URL", APP_URL);
  google = new FakeGoogleOAuth(CLIENT_ID, SECRET);
  env.UrlFetchApp.handler = (c) => google.handle(c);
  vi.useFakeTimers({ toFake: ["Date"] });
  vi.setSystemTime(T0);
});

afterEach(() => {
  vi.useRealTimers();
});

async function call(request: Record<string, unknown>): Promise<any> {
  const { doPost } = await load();
  const output = doPost({
    postData: { contents: JSON.stringify(request) },
  } as unknown as GoogleAppsScript.Events.DoPost) as unknown as MockTextOutput;
  return JSON.parse(output.getContent());
}

const as = (session: string, action: string, fields = {}) =>
  call({ apiVersion: 1, session, action, ...fields });

let attempt = 0;

/** One sign-in attempt's client-side secrets, as the web app makes them */
function newAttempt() {
  attempt += 1;
  return {
    state: `state-${attempt}-0123456789abcdefghijklmnopqrstuvwxyz`,
    verifier: `verifier-${attempt}-0123456789abcdefghijklmnopqrstuvwxyzABCDEFGH`,
    nonce: `nonce-${attempt}-0123456789abcdef`,
  };
}

/** Google approves `email` for this attempt and redirects back with a code */
function googleApproves(
  email: string,
  a: ReturnType<typeof newAttempt>,
  extra: { emailVerified?: boolean; claims?: Record<string, unknown> } = {},
) {
  return google.authorize({
    email,
    nonce: a.nonce,
    codeChallenge: pkceChallenge(a.verifier),
    redirectUri: APP_URL,
    ...extra,
  });
}

const callback = (state: string, code: string, redirectUri = APP_URL) =>
  call({ apiVersion: 1, action: "oauthCallback", state, code, redirectUri });

const claim = (
  a: { state: string; verifier: string; nonce: string },
  extra = {},
) =>
  call({
    apiVersion: 1,
    action: "oauthClaim",
    state: a.state,
    codeVerifier: a.verifier,
    nonce: a.nonce,
    ...extra,
  });

/** Full sign-in: callback then claim. Returns the claim response */
async function signIn(
  email: string,
  extra: Parameters<typeof googleApproves>[2] = {},
) {
  const a = newAttempt();
  const code = googleApproves(email, a, extra);
  expect(await callback(a.state, code)).toEqual({ ok: true, data: {} });
  return claim(a, { deviceLabel: "Test phone" });
}

async function sessionFor(email: string): Promise<string> {
  const res = await signIn(email);
  expect(res.ok).toBe(true);
  return res.data.session;
}

const sessionKeys = () =>
  props.getKeys().filter((k) => k.startsWith("auth.session."));

describe("getAuthConfig (unauthenticated)", () => {
  const config = async () =>
    (await call({ apiVersion: 1, action: "getAuthConfig" })).data;

  it("defaults to the API key when AUTH_MODE is unset and API_KEY exists", async () => {
    props.deleteProperty("AUTH_MODE");
    props.setProperty("API_KEY", KEY);
    expect(await config()).toEqual({
      apiKey: true,
      google: false,
      clientId: null,
    });
  });

  it("defaults to Google when AUTH_MODE and API_KEY are both unset", async () => {
    props.deleteProperty("AUTH_MODE");
    expect(await config()).toEqual({
      apiKey: false,
      google: true,
      clientId: CLIENT_ID,
    });
  });

  it.each([
    ["apikey", { apiKey: true, google: false, clientId: null }],
    ["both", { apiKey: true, google: true, clientId: CLIENT_ID }],
    ["google", { apiKey: false, google: true, clientId: CLIENT_ID }],
    [" Both ", { apiKey: true, google: true, clientId: CLIENT_ID }],
  ])("AUTH_MODE=%s", async (mode, expected) => {
    props.setProperty("AUTH_MODE", mode);
    expect(await config()).toEqual(expected);
  });

  it("reports Google off while OAUTH_CLIENT_ID is missing", async () => {
    props.setProperty("AUTH_MODE", "both");
    props.deleteProperty("OAUTH_CLIENT_ID");
    expect(await config()).toEqual({
      apiKey: true,
      google: false,
      clientId: null,
    });
  });

  it("rejects an unknown AUTH_MODE with invalid_config", async () => {
    props.setProperty("AUTH_MODE", "everyone");
    const res = await call({ apiVersion: 1, action: "getAuthConfig" });
    expect(res.error.code).toBe("invalid_config");
    expect(res.error.message).toMatch(/AUTH_MODE/);
  });

  it("still applies the site guard", async () => {
    const res = await call({
      apiVersion: 1,
      action: "getAuthConfig",
      site: "test",
    });
    expect(res.error.code).toBe("wrong_site");
  });
});

describe("sign-in handoff (oauthCallback + oauthClaim)", () => {
  it("signs an editor in: parks the code, exchanges it on claim, issues a session", async () => {
    const a = newAttempt();
    const code = googleApproves(EDITOR, a);
    expect(await callback(a.state, code)).toEqual({ ok: true, data: {} });
    // The callback only parks the code: no exchange yet
    expect(env.UrlFetchApp.calls).toEqual([]);

    const res = await claim(a, { deviceLabel: "Sam's phone" });
    expect(res.ok).toBe(true);
    expect(res.data).toEqual({
      session: expect.stringMatching(/^s1\.[0-9a-f-]{36}\.[0-9a-f]{64}$/),
      email: EDITOR,
      role: "editor",
    });
    expect(env.UrlFetchApp.calls).toEqual([
      {
        url: GOOGLE_TOKEN_URL,
        params: {
          method: "post",
          payload: {
            code,
            client_id: CLIENT_ID,
            client_secret: SECRET,
            redirect_uri: APP_URL,
            grant_type: "authorization_code",
            code_verifier: a.verifier,
          },
          muteHttpExceptions: true,
        },
      },
    ]);

    // Only a hash of the token is stored, with the metadata
    const [key] = sessionKeys();
    const stored = props.getProperty(key)!;
    const secret = res.data.session.split(".")[2];
    expect(stored).not.toContain(secret);
    expect(JSON.parse(stored)).toMatchObject({
      email: EDITOR,
      device: "Sam's phone",
      created: T0.getTime(),
      lastUsed: T0.getTime(),
    });

    // The session works
    expect((await as(res.data.session, "getReceiptRules")).ok).toBe(true);
  });

  it("never logs the code, verifier, tokens or the client secret", async () => {
    const a = newAttempt();
    const code = googleApproves(EDITOR, a);
    await callback(a.state, code);
    const res = await claim(a);
    const logs = JSON.stringify(env.logs);
    for (const secret of [
      code,
      a.verifier,
      SECRET,
      res.data.session,
      "fake-access-token",
    ])
      expect(logs).not.toContain(secret);
  });

  it("gives the account the script runs as the owner role", async () => {
    const res = await signIn(OWNER);
    expect(res.data.role).toBe("owner");
  });

  it("matches emails case-insensitively and returns them lower-cased", async () => {
    env.spreadsheet.editors = [OWNER, "Editor@Example.com"];
    const res = await signIn("EDITOR@example.COM");
    expect(res.data).toMatchObject({ email: EDITOR, role: "editor" });
  });

  it("treats the sheet owner as an editor when the script runs as someone else", async () => {
    env.Session.effectiveUserEmail = "deployer@example.com";
    env.spreadsheet.editors = ["deployer@example.com"];
    const res = await signIn(OWNER);
    expect(res.data.role).toBe("editor");
  });

  it("answers not_found while no code is parked, so the app can wait for the callback", async () => {
    const a = newAttempt();
    const res = await claim(a);
    expect(res.error.code).toBe("not_found");
    expect(env.UrlFetchApp.calls).toEqual([]);
  });

  it("forgets a parked code after about five minutes", async () => {
    const a = newAttempt();
    await callback(a.state, googleApproves(EDITOR, a));
    const key = [...env.CacheService.scriptCache.store.keys()].find((k) =>
      k.startsWith("auth.code."),
    )!;
    expect(env.CacheService.scriptCache.expirations.get(key)).toBe(300);
    // The key is a hash of the state, never the state or the code itself
    expect(key).not.toContain(a.state);
    expect(env.CacheService.scriptCache.store.get(key)).not.toContain(a.state);
    // The mock cache never expires: the stored time limit is enforced too
    vi.setSystemTime(T0.getTime() + 6 * 60 * 1000);
    expect((await claim(a)).error.code).toBe("not_found");
  });

  it("uses a code once: a second claim fails and makes no second exchange", async () => {
    const a = newAttempt();
    await callback(a.state, googleApproves(EDITOR, a));
    expect((await claim(a)).ok).toBe(true);
    expect((await claim(a)).error).toEqual({
      code: "bad_request",
      message: "This sign-in was already used. Start again.",
    });
    expect(env.UrlFetchApp.calls).toHaveLength(1);
  });

  it("two parallel claims for the same state: one session, the second fails cleanly", async () => {
    const a = newAttempt();
    await callback(a.state, googleApproves(EDITOR, a));
    const { doPost } = await load();
    const post = (request: Record<string, unknown>) =>
      JSON.parse(
        (
          doPost({
            postData: { contents: JSON.stringify(request) },
          } as unknown as GoogleAppsScript.Events.DoPost) as unknown as MockTextOutput
        ).getContent(),
      );
    const request = {
      apiVersion: 1,
      action: "oauthClaim",
      state: a.state,
      codeVerifier: a.verifier,
      nonce: a.nonce,
    };
    // The second claim runs (as another execution) while the first one reads the parked code
    const cache = env.CacheService.scriptCache;
    const lock = env.LockService.scriptLock;
    const realGet = cache.get.bind(cache);
    let second: any;
    let raced = false;
    vi.spyOn(cache, "get").mockImplementation((key: string) => {
      if (!raced && key.startsWith("auth.code.")) {
        raced = true;
        // Another execution cannot take the lock while this one holds it
        lock.contended = lock.held;
        second = post(request);
        lock.contended = false;
      }
      return realGet(key);
    });
    const first = post(request);
    expect(first.ok).toBe(true);
    expect(second.ok).toBe(false);
    expect(["busy", "bad_request"]).toContain(second.error.code);
    expect(env.UrlFetchApp.calls).toHaveLength(1);
    expect(sessionKeys()).toHaveLength(1);
  });

  it("refuses a second callback for the same state (the first code wins)", async () => {
    const a = newAttempt();
    await callback(a.state, googleApproves(EDITOR, a));
    const res = await callback(a.state, "4/attacker-code");
    expect(res.error.code).toBe("bad_request");
    expect((await claim(a)).ok).toBe(true);
  });

  it("fails safely with a wrong verifier, and the code is then used up", async () => {
    const a = newAttempt();
    await callback(a.state, googleApproves(EDITOR, a));
    const wrong = await claim({ ...a, verifier: `${a.verifier}x` });
    expect(wrong).toEqual({
      ok: false,
      error: {
        code: "unauthorized",
        message: "Google sign-in failed. Please try again.",
      },
    });
    expect((await claim(a)).error.code).toBe("bad_request");
    expect(sessionKeys()).toEqual([]);
  });

  it("fails safely on a replayed or foreign code (Google refuses the exchange)", async () => {
    const a = newAttempt();
    await callback(a.state, "4/someone-elses-code");
    expect((await claim(a)).error.code).toBe("unauthorized");
    expect(sessionKeys()).toEqual([]);
  });

  it("fails safely when the token endpoint is down", async () => {
    env.UrlFetchApp.handler = () => ({ code: 503, body: "unavailable" });
    const res = await signIn(EDITOR);
    expect(res.error.code).toBe("unauthorized");
    expect(sessionKeys()).toEqual([]);
  });

  it.each([
    [
      "a wrong audience",
      { claims: { aud: "other.apps.googleusercontent.com" } },
    ],
    ["a wrong issuer", { claims: { iss: "https://evil.example.com" } }],
    ["an expired token", { claims: { exp: T0.getTime() / 1000 - 10 } }],
    ["an unverified email", { emailVerified: false }],
    ["a missing email", { claims: { email: undefined } }],
  ])("rejects %s", async (_, extra) => {
    const res = await signIn(EDITOR, extra);
    expect(res.error.code).toBe("unauthorized");
    expect(sessionKeys()).toEqual([]);
  });

  it("accepts the issuer without https://", async () => {
    const res = await signIn(EDITOR, {
      claims: { iss: "accounts.google.com" },
    });
    expect(res.ok).toBe(true);
  });

  it("rejects a nonce that does not match the ID token", async () => {
    const a = newAttempt();
    await callback(a.state, googleApproves(EDITOR, a));
    const res = await claim({ ...a, nonce: "nonce-from-another-attempt" });
    expect(res.error.code).toBe("unauthorized");
    expect(sessionKeys()).toEqual([]);
  });

  it("rejects a redirect URI other than APP_URL", async () => {
    const a = newAttempt();
    const res = await callback(
      a.state,
      googleApproves(EDITOR, a),
      "https://evil.example.com/",
    );
    expect(res.error.code).toBe("bad_request");
  });

  it("accepts extra redirect URIs from OAUTH_REDIRECT_URIS", async () => {
    props.setProperty(
      "OAUTH_REDIRECT_URIS",
      "http://localhost:5173/, https://other.example.com/",
    );
    const a = newAttempt();
    const code = google.authorize({
      email: EDITOR,
      nonce: a.nonce,
      codeChallenge: pkceChallenge(a.verifier),
      redirectUri: "http://localhost:5173/",
    });
    expect((await callback(a.state, code, "http://localhost:5173/")).ok).toBe(
      true,
    );
    expect((await claim(a)).ok).toBe(true);
  });

  it.each([
    ["a short state", { state: "short", code: "4/x", redirectUri: APP_URL }],
    ["a missing code", { state: "s".repeat(40), redirectUri: APP_URL }],
    [
      "a state with odd characters",
      { state: `${"s".repeat(40)}<script>`, code: "4/x", redirectUri: APP_URL },
    ],
  ])("rejects %s", async (_, fields) => {
    const res = await call({
      apiVersion: 1,
      action: "oauthCallback",
      ...fields,
    });
    expect(res.error.code).toBe("bad_request");
  });

  it("is off in AUTH_MODE=apikey", async () => {
    props.setProperty("AUTH_MODE", "apikey");
    props.setProperty("API_KEY", KEY);
    const a = newAttempt();
    expect(
      (await callback(a.state, googleApproves(EDITOR, a))).error.code,
    ).toBe("unauthorized");
    expect((await claim(a)).error.code).toBe("unauthorized");
  });

  it("reports invalid_config when the client secret is missing", async () => {
    props.deleteProperty("OAUTH_CLIENT_SECRET");
    const res = await signIn(EDITOR);
    expect(res.error.code).toBe("invalid_config");
    expect(res.error.message).toMatch(/OAUTH_CLIENT_SECRET/);
  });
});

describe("who may sign in", () => {
  it("refuses someone the sheet is not shared with", async () => {
    const res = await signIn(STRANGER);
    expect(res.error.code).toBe("unauthorized");
    expect(res.error.message).toContain(STRANGER);
    expect(res.error.message).toMatch(/isn't shared/);
    expect(sessionKeys()).toEqual([]);
  });

  it("refuses viewers unless AUTH_ALLOW_VIEWERS=true", async () => {
    expect((await signIn(VIEWER)).error.code).toBe("unauthorized");
    props.setProperty("AUTH_ALLOW_VIEWERS", "true");
    expect((await signIn(VIEWER)).data.role).toBe("viewer");
  });

  it("always reads the sharing fresh at sign-in, ignoring the cache", async () => {
    await sessionFor(EDITOR); // fills the cache with EDITOR as an editor
    env.spreadsheet.editors = [OWNER];
    expect((await signIn(EDITOR)).error.code).toBe("unauthorized");
  });

  it("caches the sharing lists for AUTH_ACL_CACHE_SECONDS (default 600) between sign-ins", async () => {
    const session = await sessionFor(EDITOR);
    const cache = env.CacheService.scriptCache;
    const [aclKey] = [...cache.store.keys()].filter((k) => k === "auth.acl");
    expect(cache.expirations.get(aclKey)).toBe(600);
    const before = env.calls.get("Spreadsheet.getEditors");
    await as(session, "getReceiptRules");
    await as(session, "getReceiptRules");
    expect(env.calls.get("Spreadsheet.getEditors")).toBe(before);
    props.setProperty("AUTH_ACL_CACHE_SECONDS", "60");
    cache.store.clear();
    await as(session, "getReceiptRules");
    expect(cache.expirations.get("auth.acl")).toBe(60);
  });
});

describe("sessions", () => {
  it("rejects a missing, malformed, unknown or wrong-secret session", async () => {
    const session = await sessionFor(EDITOR);
    const [, id, secret] = session.split(".");
    const flipped = secret.replace(/^./, (c) => (c === "a" ? "b" : "a"));
    for (const bad of [
      undefined,
      "",
      "nonsense",
      `s1.${id}.${flipped}`,
      `s1.00000000-0000-4000-8000-999999999999.${secret}`,
      12345,
    ]) {
      const res = await call({
        apiVersion: 1,
        session: bad,
        action: "getReceiptRules",
      });
      expect(res.ok).toBe(false);
      expect(res.error.code).toBe("unauthorized");
    }
    // A wrong secret does not delete the real session
    expect((await as(session, "getReceiptRules")).ok).toBe(true);
  });

  it("slides: a session used within AUTH_SESSION_IDLE_DAYS (default 180) keeps working", async () => {
    const session = await sessionFor(EDITOR);
    vi.setSystemTime(T0.getTime() + 170 * DAY);
    expect((await as(session, "getReceiptRules")).ok).toBe(true);
    vi.setSystemTime(T0.getTime() + 340 * DAY);
    expect((await as(session, "getReceiptRules")).ok).toBe(true);
  });

  it("expires after AUTH_SESSION_IDLE_DAYS without use and deletes the record", async () => {
    const session = await sessionFor(EDITOR);
    vi.setSystemTime(T0.getTime() + 181 * DAY);
    const res = await as(session, "getReceiptRules");
    expect(res.error.code).toBe("unauthorized");
    expect(res.error.message).toMatch(/expired/i);
    expect(sessionKeys()).toEqual([]);
  });

  it("honors a custom AUTH_SESSION_IDLE_DAYS", async () => {
    props.setProperty("AUTH_SESSION_IDLE_DAYS", "7");
    const session = await sessionFor(EDITOR);
    vi.setSystemTime(T0.getTime() + 8 * DAY);
    expect((await as(session, "getReceiptRules")).error.code).toBe(
      "unauthorized",
    );
  });

  it("caps the lifetime with AUTH_SESSION_MAX_DAYS when set (0 = no cap)", async () => {
    props.setProperty("AUTH_SESSION_MAX_DAYS", "30");
    const session = await sessionFor(EDITOR);
    for (const day of [10, 20, 29]) {
      vi.setSystemTime(T0.getTime() + day * DAY);
      expect((await as(session, "getReceiptRules")).ok).toBe(true);
    }
    vi.setSystemTime(T0.getTime() + 31 * DAY);
    expect((await as(session, "getReceiptRules")).error.code).toBe(
      "unauthorized",
    );
  });

  it("signOut deletes this session only", async () => {
    const mine = await sessionFor(EDITOR);
    const other = await sessionFor(EDITOR);
    expect(await as(mine, "signOut")).toEqual({ ok: true, data: {} });
    expect((await as(mine, "getReceiptRules")).error.code).toBe("unauthorized");
    expect((await as(other, "getReceiptRules")).ok).toBe(true);
    expect(sessionKeys()).toHaveLength(1);
  });

  it("a sign-out racing a lastUsed update does not bring the session back", async () => {
    const session = await sessionFor(EDITOR);
    const key = sessionKeys()[0];
    // Due for a lastUsed update
    vi.setSystemTime(T0.getTime() + 2 * 60 * 60 * 1000);
    const { doPost } = await load();
    const post = (request: Record<string, unknown>) =>
      JSON.parse(
        (
          doPost({
            postData: { contents: JSON.stringify(request) },
          } as unknown as GoogleAppsScript.Events.DoPost) as unknown as MockTextOutput
        ).getContent(),
      );
    // The sign-out (another execution) lands right after this request read the session
    const realGet = props.getProperty.bind(props);
    let signedOut: any;
    let raced = false;
    vi.spyOn(props, "getProperty").mockImplementation((name: string) => {
      const value = realGet(name);
      if (!raced && name === key) {
        raced = true;
        signedOut = post({ apiVersion: 1, session, action: "signOut" });
      }
      return value;
    });
    const racing = post({ apiVersion: 1, session, action: "getReceiptRules" });
    expect(signedOut).toEqual({ ok: true, data: {} });
    expect(racing.ok).toBe(false);
    expect(racing.error.code).toBe("unauthorized");
    expect(sessionKeys()).toEqual([]);
    vi.restoreAllMocks();
    expect((await as(session, "getReceiptRules")).error.code).toBe(
      "unauthorized",
    );
  });

  it("is cut off (and deleted) once the person is unshared and the cached lists expire", async () => {
    const session = await sessionFor(EDITOR);
    env.spreadsheet.editors = [OWNER];
    // Still inside the cache window
    expect((await as(session, "getReceiptRules")).ok).toBe(true);
    env.CacheService.scriptCache.store.clear(); // the 600 s passed
    const res = await as(session, "getReceiptRules");
    expect(res.error.code).toBe("unauthorized");
    expect(res.error.message).toMatch(/no longer shared/i);
    expect(sessionKeys()).toEqual([]);
  });

  it("is cut off when AUTH_EPOCH changes", async () => {
    const session = await sessionFor(EDITOR);
    props.setProperty("AUTH_EPOCH", "7");
    const res = await as(session, "getReceiptRules");
    expect(res.error.code).toBe("unauthorized");
    expect(res.error.message).toMatch(/signed out/i);
  });

  it("prunes expired sessions at sign-in", async () => {
    await sessionFor(EDITOR);
    await sessionFor(OWNER);
    vi.setSystemTime(T0.getTime() + 200 * DAY);
    await sessionFor(EDITOR);
    expect(sessionKeys()).toHaveLength(1);
  });

  it("keeps the store small: at most 100 sessions, dropping the least recently used", async () => {
    for (let i = 0; i < 100; i++) {
      vi.setSystemTime(T0.getTime() + i * 1000);
      await sessionFor(EDITOR);
    }
    const oldestKey = sessionKeys()[0];
    vi.setSystemTime(T0.getTime() + 200 * 1000);
    await sessionFor(EDITOR);
    expect(sessionKeys()).toHaveLength(100);
    expect(sessionKeys()).not.toContain(oldestKey);
  });

  it("an API key is not accepted in AUTH_MODE=google", async () => {
    props.setProperty("API_KEY", KEY);
    const res = await call({
      apiVersion: 1,
      apiKey: KEY,
      action: "getReceiptRules",
    });
    expect(res.error.code).toBe("unauthorized");
  });
});

describe("AUTH_MODE matrix for ordinary requests", () => {
  it.each([
    ["apikey", true, false],
    ["both", true, true],
    ["google", false, true],
  ])("AUTH_MODE=%s: key %s, session %s", async (mode, keyOk, sessionOk) => {
    props.setProperty("API_KEY", KEY);
    props.setProperty("AUTH_MODE", "both");
    const session = await sessionFor(EDITOR);
    props.setProperty("AUTH_MODE", mode);
    const withKey = await call({
      apiVersion: 1,
      apiKey: KEY,
      action: "getReceiptRules",
    });
    const withSession = await as(session, "getReceiptRules");
    expect(withKey.ok).toBe(keyOk);
    expect(withSession.ok).toBe(sessionOk);
  });

  it("keeps an unset AUTH_MODE with an API_KEY working exactly as before", async () => {
    props.deleteProperty("AUTH_MODE");
    props.setProperty("API_KEY", KEY);
    const res = await call({
      apiVersion: 1,
      apiKey: "wrong",
      action: "getReceiptRules",
    });
    expect(res).toEqual({
      ok: false,
      error: { code: "unauthorized", message: "Invalid or missing API key" },
    });
  });
});

describe("roles", () => {
  beforeEach(() => {
    props.setProperty("AUTH_ALLOW_VIEWERS", "true");
    env.GmailApp.threads = [
      makeThread({
        ...chasePurchaseEmail("4.50", "Demo Cafe", "2024-03-01T18:30:00Z"),
        body: "Private receipt details",
        html: "<p>Private receipt details</p>",
        id: "m1",
      }),
    ];
  });

  it("returns receipt email bodies only to the owner", async () => {
    const owner = await sessionFor(OWNER);
    const editor = await sessionFor(EDITOR);
    const ownerRes = await as(owner, "fetchReceiptEmails", {
      includeHtml: true,
    });
    expect(ownerRes.data.bodiesWithheld).toBeUndefined();
    expect(ownerRes.data.emails[0].plainBody).not.toBe("");
    expect(ownerRes.data.emails[0].htmlBody).toBeDefined();

    const editorRes = await as(editor, "fetchReceiptEmails", {
      includeHtml: true,
    });
    expect(editorRes.data.bodiesWithheld).toBe(true);
    expect(editorRes.data.emails).toHaveLength(1);
    expect(editorRes.data.emails[0]).toMatchObject({
      subject: ownerRes.data.emails[0].subject,
      from: ownerRes.data.emails[0].from,
      plainBody: "",
      plainBodyTruncated: false,
    });
    expect(editorRes.data.emails[0].htmlBody).toBeUndefined();
  });

  it("the API key keeps full access to bodies (unchanged behavior)", async () => {
    props.setProperty("AUTH_MODE", "both");
    props.setProperty("API_KEY", KEY);
    const res = await call({
      apiVersion: 1,
      apiKey: KEY,
      action: "fetchReceiptEmails",
    });
    expect(res.data.bodiesWithheld).toBeUndefined();
    expect(res.data.emails[0].plainBody).not.toBe("");
  });

  it("lets editors run the receipt import", async () => {
    const editor = await sessionFor(EDITOR);
    const res = await as(editor, "syncReceipts", { mark: false });
    expect(res.ok).toBe(true);
    expect(res.data.receiptInfosAdded).toBe(1);
  });

  it("lets viewers only read", async () => {
    const viewer = await sessionFor(VIEWER);
    expect((await as(viewer, "getReceiptRules")).ok).toBe(true);
    expect((await as(viewer, "getState")).ok).toBe(true);
    expect((await as(viewer, "getAllTransactions")).ok).toBe(true);
    for (const action of [
      "updateTransaction",
      "splitTransaction",
      "updateSplitGroup",
      "deleteTransaction",
      "addTransaction",
      "syncReceipts",
      "fetchReceiptEmails",
      "saveReceiptRules",
    ]) {
      const res = await as(viewer, action);
      expect(res.error, action).toEqual({
        code: "forbidden",
        message: expect.stringMatching(/view/i),
      });
    }
    expect(env.GmailApp.searches).toEqual([]);
    // A viewer can still sign out
    expect((await as(viewer, "signOut")).ok).toBe(true);
  });

  it("a viewer loses access when AUTH_ALLOW_VIEWERS is turned off", async () => {
    const viewer = await sessionFor(VIEWER);
    props.deleteProperty("AUTH_ALLOW_VIEWERS");
    env.CacheService.scriptCache.store.clear();
    expect((await as(viewer, "getReceiptRules")).error.code).toBe(
      "unauthorized",
    );
  });
});

describe("sheet menu: sign out all devices and app link", () => {
  it("signOutAllDevices bumps AUTH_EPOCH, deletes every session and returns a dated confirmation", async () => {
    const a = await sessionFor(EDITOR);
    const b = await sessionFor(OWNER);
    const { signOutAllDevices } = await load();
    const result = signOutAllDevices();
    expect(result).toMatch(/^Signed out all devices at 2024-03-05 06:00/);
    expect(props.getProperty("AUTH_EPOCH")).toBe("2");
    expect(sessionKeys()).toEqual([]);
    for (const s of [a, b])
      expect((await as(s, "getReceiptRules")).error.code).toBe("unauthorized");
    // New sign-ins work under the new epoch
    const c = await sessionFor(EDITOR);
    expect((await as(c, "getReceiptRules")).ok).toBe(true);
    expect(env.SpreadsheetApp.ui.alerts).toEqual([
      expect.stringMatching(/Signed out all devices/),
    ]);
  });

  it("signOutAllDevices works without a UI (in-sheet menu on mobile)", async () => {
    env.SpreadsheetApp.uiAvailable = false;
    const { signOutAllDevices } = await load();
    expect(signOutAllDevices()).toMatch(/^Signed out all devices/);
    expect(props.getProperty("AUTH_EPOCH")).toBe("2");
  });

  it("getAppLink shows and returns APP_URL with the deployment URL in the fragment", async () => {
    env.ScriptApp.serviceUrl =
      "https://script.google.com/macros/s/<deployment-id>/exec";
    const { getAppLink } = await load();
    const link = getAppLink();
    // The cell output: the link, then the short ID (none here: not a real ID) and the warning
    expect(link).toBe(
      `${APP_URL}#gas=${encodeURIComponent("https://script.google.com/macros/s/<deployment-id>/exec")}
` +
        "Only use the sign-in link from your own budget sheet. A bad link could let someone act on your behalf.",
    );
    const [dialog] = env.SpreadsheetApp.ui.dialogs;
    expect(dialog.title).toBe("Budget app link");
    // The link is HTML-escaped in the dialog
    expect(dialog.html).toContain(
      `href="${APP_URL}#gas=${encodeURIComponent("https://script.google.com/macros/s/<deployment-id>/exec")}"`,
    );
    expect(dialog.html).not.toContain("<deployment-id>");
  });

  it("getAppLink shows the deployment's short ID and the link safety warning", async () => {
    env.ScriptApp.serviceUrl =
      "https://script.google.com/macros/s/AKfycbDEPLOYxyz789/exec";
    const { getAppLink } = await load();
    const output = getAppLink();
    expect(output).toContain("Budget script ID …xyz789");
    expect(output).toContain(
      "Only use the sign-in link from your own budget sheet. A bad link could let someone act on your behalf.",
    );
    const [dialog] = env.SpreadsheetApp.ui.dialogs;
    expect(dialog.html).toContain("…xyz789");
    expect(dialog.html).toContain(
      "Only use the sign-in link from your own budget sheet. A bad link could let someone act on your behalf.",
    );
    expect(dialog.html).toMatch(/must match/i);
  });

  it("getAppLink prefers WEB_APP_URL when ScriptApp gives a /dev URL", async () => {
    env.ScriptApp.serviceUrl = "https://script.google.com/macros/s/abc/dev";
    props.setProperty(
      "WEB_APP_URL",
      "https://script.google.com/macros/s/xyz/exec",
    );
    const { getAppLink } = await load();
    expect(getAppLink()).toContain(
      encodeURIComponent("https://script.google.com/macros/s/xyz/exec"),
    );
  });

  it("getAppLink returns the link without a UI, and explains a missing APP_URL", async () => {
    env.SpreadsheetApp.uiAvailable = false;
    env.ScriptApp.serviceUrl = "https://script.google.com/macros/s/abc/exec";
    const { getAppLink } = await load();
    expect(getAppLink()).toMatch(/^https:\/\/app\.example\.com\/budget\/#gas=/);
    props.deleteProperty("APP_URL");
    expect(getAppLink()).toMatch(/Set the Script Property APP_URL/);
  });
});
