/* eslint-disable @typescript-eslint/no-explicit-any */
/**
 * Google sign-in and sessions (README "Google sign-in"): the API called through `doPost` with the
 * mocks, Google's token endpoint answered by `FakeGoogleOAuth` via the `UrlFetchApp` mock.
 */
import * as fs from "node:fs";
import * as path from "node:path";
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
        message: expect.stringContaining("HTTP 400, invalid_grant"),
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

describe("why the token exchange failed", () => {
  const json = (code: number, body: unknown) => () => ({
    code,
    body: JSON.stringify(body),
  });
  const throwing = (message: string) => () => {
    throw new Error(message);
  };
  const failure = async (
    handler: GasEnv["UrlFetchApp"]["handler"],
  ): Promise<string> => {
    env.UrlFetchApp.handler = handler;
    const res = await signIn(EDITOR);
    expect(res.error.code).toBe("unauthorized");
    expect(sessionKeys()).toEqual([]);
    return res.error.message;
  };

  it.each([
    "You do not have permission to call UrlFetchApp.fetch. Required permissions: https://www.googleapis.com/auth/script.external_request",
    "Nincs engedély: https://www.googleapis.com/auth/script.external_request",
  ])("a missing Apps Script permission: %s", async (text) => {
    const message = await failure(throwing(text));
    expect(message).toMatch(/permission/);
    expect(message).toMatch(/owner must run checkGoogleSignIn/);
    expect(message).toMatch(/approve every permission/);
  });

  it("a network failure says Google could not be reached", async () => {
    const message = await failure(
      throwing("Address unavailable: https://oauth2.googleapis.com/token"),
    );
    expect(message).toMatch(/could not reach Google/);
    expect(message).not.toMatch(/permission/);
  });

  it.each([
    [401, "invalid_client", /OAUTH_CLIENT_ID.*OAUTH_CLIENT_SECRET/],
    [
      400,
      "redirect_uri_mismatch",
      /exactly: https:\/\/app\.example\.com\/budget\/(\s|$)/,
    ],
    [400, "invalid_grant", /expired or was already used.*again/],
    [401, "unauthorized_client", /Web application/],
    [400, "some_new_error", /checkGoogleSignIn/],
  ])("HTTP %i %s has a specific hint", async (code, error, hint) => {
    const message = await failure(json(code, { error }));
    expect(message).toContain(`HTTP ${code}, ${error}`);
    expect(message).toMatch(hint);
  });

  it("names only the status when Google's error code is not a plain code", async () => {
    for (const error of [
      "<b>secret</b>",
      "4/code-123",
      "a".repeat(65),
      { nested: 1 },
      undefined,
    ]) {
      const message = await failure(
        json(503, { error, error_description: "raw-description" }),
      );
      expect(message).toContain("(HTTP 503)");
      expect(message).not.toMatch(/raw-description|secret<|4\/code|aaaa/);
    }
    expect(
      await failure(() => ({ code: 502, body: "<html>raw-page</html>" })),
    ).toContain("(HTTP 502)");
    expect(JSON.stringify(env.logs)).not.toMatch(
      /raw-description|raw-page|4\/code|aaaa/,
    );
  });

  it.each([
    ["no ID token", { access_token: "raw-access" }],
    ["an undecodable ID token", { id_token: "a.!!!.c" }],
    ["no object", null],
  ])("says so when the answer has %s", async (_, body) => {
    const message = await failure(json(200, body));
    expect(message).toMatch(/ID token.*could not be read/);
    expect(message).not.toContain("raw-access");
  });

  it("names the failed claims, never their values", async () => {
    const res = await signIn(EDITOR, {
      claims: { aud: "someone-else", iss: "https://evil.example.com" },
    });
    expect(res.error.message).toMatch(/failed checks: iss, aud\)/);
    expect(res.error.message).not.toMatch(/someone-else|evil/);
  });

  it("never returns or logs the code, verifier, secret or thrown text", async () => {
    const a = newAttempt();
    const code = googleApproves(EDITOR, a);
    env.UrlFetchApp.handler = throwing(`boom ${code} ${a.verifier} ${SECRET}`);
    await callback(a.state, code);
    const out = JSON.stringify([await claim(a), env.logs]);
    for (const secret of [code, a.verifier, SECRET, "boom"])
      expect(out).not.toContain(secret);
  });

  it.each(["", "x", "xx", "xxx"])(
    "decodes unpadded ID token segments of any length (+%s)",
    async (filler) => {
      expect((await signIn(EDITOR, { claims: { filler } })).ok).toBe(true);
    },
  );
});

describe("checkGoogleSignIn", () => {
  const EXEC =
    "https://script.google.com/macros/s/AKfycbDEPLOYxyz789xyz789/exec";
  beforeEach(() => props.setProperty("WEB_APP_URL", EXEC));
  const check = async () => (await load()).checkGoogleSignIn();

  it("asks for every permission, then reports each setting and shows it", async () => {
    const report = await check();
    expect(env.ScriptApp.requireAllScopesCalls).toEqual(["FULL"]);
    const lines = report.split("\n");
    expect(lines).toEqual([
      expect.stringMatching(/^Google sign-in check/),
      expect.stringMatching(/^OK: AUTH_MODE is google/),
      expect.stringMatching(/^OK: OAUTH_CLIENT_ID/),
      expect.stringMatching(/^OK: OAUTH_CLIENT_SECRET is set/),
      `OK: APP_URL is ${APP_URL}`,
      expect.stringMatching(/^OK: .*…xyz789.*WEB_APP_URL/),
      expect.stringMatching(/^OK: Google is reachable/),
      expect.stringMatching(/^OK: Google accepted the client ID and secret/),
    ]);
    // A dummy code gets this far whether or not the redirect URI is registered
    expect(lines[7]).toMatch(/does not prove/);
    expect(lines[7]).toContain(APP_URL);
    expect(env.SpreadsheetApp.ui.alerts).toEqual([report]);
    expect(JSON.stringify([report, env.logs])).not.toContain(SECRET);
    expect(env.UrlFetchApp.calls).toHaveLength(1);
    expect(env.UrlFetchApp.calls[0].params.muteHttpExceptions).toBe(true);
  });

  it("works without a UI and without requireAllScopes", async () => {
    env.SpreadsheetApp.uiAvailable = false;
    (env.ScriptApp as { requireAllScopes?: unknown }).requireAllScopes =
      undefined;
    expect(await check()).toMatch(/OK: Google is reachable/);
  });

  it("lets the authorization prompt end the run", async () => {
    env.ScriptApp.requireAllScopes = () => {
      throw new Error("authorization prompt");
    };
    await expect(check()).rejects.toThrow("authorization prompt");
  });

  it("reports missing settings and does not judge the client without them", async () => {
    for (const name of [
      "OAUTH_CLIENT_ID",
      "OAUTH_CLIENT_SECRET",
      "APP_URL",
      "WEB_APP_URL",
    ])
      props.deleteProperty(name);
    const report = await check();
    expect(report).toMatch(/PROBLEM: OAUTH_CLIENT_ID is not set/);
    expect(report).toMatch(/PROBLEM: OAUTH_CLIENT_SECRET is not set/);
    expect(report).toMatch(/PROBLEM: APP_URL is not set/);
    expect(report).toMatch(/PROBLEM: .*WEB_APP_URL/);
    expect(report).toMatch(/OK: Google is reachable/);
    expect(report).toMatch(/NOTE: The client ID and secret were not tested/);
  });

  it.each([
    ["AUTH_MODE", "everyone", /PROBLEM: .*AUTH_MODE must be/],
    ["AUTH_MODE", "apikey", /PROBLEM: AUTH_MODE is apikey.*turned off/],
    [
      "OAUTH_CLIENT_ID",
      "wrong-shape",
      /PROBLEM: OAUTH_CLIENT_ID.*\.apps\.googleusercontent\.com/,
    ],
    ["APP_URL", "http://app.example.com/", /PROBLEM: APP_URL.*https/],
    [
      "APP_URL",
      "https://app.example.com/budget",
      /PROBLEM: APP_URL.*end in "\/"/,
    ],
  ])("flags %s=%s", async (name, value, expected) => {
    props.setProperty(name, value);
    expect(await check()).toMatch(expected);
  });

  it.each([
    ["invalid_client", /PROBLEM: .*invalid_client.*OAUTH_CLIENT_SECRET/],
    [
      "redirect_uri_mismatch",
      /PROBLEM: .*redirect_uri_mismatch.*exactly: https:\/\/app\.example\.com\/budget\//,
    ],
    ["odd_error", /NOTE: .*HTTP 400, odd_error/],
  ])("interprets %s from the probe", async (error, expected) => {
    env.UrlFetchApp.handler = () => ({
      code: 400,
      body: JSON.stringify({ error }),
    });
    expect(await check()).toMatch(expected);
  });

  it.each([
    ["Required permissions: script.external_request", /PROBLEM: .*permission/],
    ["DNS error", /PROBLEM: .*could not reach Google/],
  ])("reports a failed fetch: %s", async (text, expected) => {
    env.UrlFetchApp.handler = () => {
      throw new Error(text);
    };
    const report = await check();
    expect(report).toMatch(expected);
    expect(report).not.toMatch(/reachable/);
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

  const EXEC = "https://script.google.com/macros/s/AKfycbDEPLOYxyz789/exec";
  const BUILT_ID = "AKfycbBUILTINbuiltin123456";
  const g = globalThis as { __GAS_DEPLOYMENT_ID__?: string };
  afterEach(() => {
    delete g.__GAS_DEPLOYMENT_ID__;
  });

  it("getAppLink shows and returns APP_URL with the deployment URL in the fragment", async () => {
    props.setProperty("WEB_APP_URL", EXEC);
    const { getAppLink } = await load();
    const link = getAppLink();
    // The cell output: the link, then the short ID and the warning
    expect(link).toBe(
      `${APP_URL}#gas=${encodeURIComponent(EXEC)}
` +
        "Budget script ID …xyz789. Only use the sign-in link from your own budget sheet. A bad link could let someone act on your behalf.",
    );
    // A plain message box, which needs no extra Google permission
    expect(env.SpreadsheetApp.ui.alerts).toHaveLength(1);
    expect(env.SpreadsheetApp.ui.alerts[0]).toContain(
      `\n\n${APP_URL}#gas=${encodeURIComponent(EXEC)}\n\n`,
    );
  });

  it("getAppLink shows the deployment's short ID and the link safety warning", async () => {
    props.setProperty("WEB_APP_URL", EXEC);
    const { getAppLink } = await load();
    const output = getAppLink();
    expect(output).toContain("Budget script ID …xyz789");
    expect(output).toContain(
      "Only use the sign-in link from your own budget sheet. A bad link could let someone act on your behalf.",
    );
    const [message] = env.SpreadsheetApp.ui.alerts;
    expect(message).toContain("…xyz789");
    expect(message).toContain(
      "Only use the sign-in link from your own budget sheet. A bad link could let someone act on your behalf.",
    );
    expect(message).toMatch(/must match/i);
  });

  it('the script never uses the services behind the "third-party web content" permission', () => {
    // Apps Script asks for script.container.ui as soon as the code mentions one of these
    const src = path.resolve("src");
    const files = fs
      .readdirSync(src, { recursive: true, encoding: "utf8" })
      .filter((name) => name.endsWith(".ts"));
    expect(files.length).toBeGreaterThan(10);
    const users = files.filter((name) =>
      /HtmlService|showModalDialog|showModelessDialog|showSidebar/.test(
        fs.readFileSync(path.join(src, name), "utf8"),
      ),
    );
    expect(users).toEqual([]);
  });

  it("getAppLink run from the script editor (no UI) puts the link in the execution log", async () => {
    env.SpreadsheetApp.uiAvailable = false;
    props.setProperty("WEB_APP_URL", EXEC);
    const log = vi.spyOn(Logger, "log");
    const { getAppLink } = await load();
    getAppLink();
    const logged = log.mock.calls.map(([line]) => String(line)).join("\n");
    expect(logged).toContain(`${APP_URL}#gas=${encodeURIComponent(EXEC)}`);
    // Nothing that looks like a failure
    expect(logged).not.toMatch(/exception|error|cannot/i);
  });

  it("getAppLink uses the deployment ID built in by CI, and WEB_APP_URL wins over it", async () => {
    g.__GAS_DEPLOYMENT_ID__ = BUILT_ID;
    // Another deployment of the project: never used
    env.ScriptApp.serviceUrl = "https://script.google.com/macros/s/other/exec";
    const { getAppLink } = await load();
    expect(getAppLink()).toContain(
      encodeURIComponent(`https://script.google.com/macros/s/${BUILT_ID}/exec`),
    );
    props.setProperty("WEB_APP_URL", EXEC);
    expect(getAppLink()).toContain(encodeURIComponent(EXEC));
  });

  it("getAppLink never guesses with ScriptApp.getService().getUrl()", async () => {
    env.ScriptApp.serviceUrl = "https://script.google.com/macros/s/other/exec";
    const { getAppLink } = await load();
    const message = getAppLink();
    expect(message).toMatch(
      /Set the Script Property WEB_APP_URL to the \/exec/,
    );
    expect(message).not.toContain("#gas=");
    expect(env.SpreadsheetApp.ui.alerts).toEqual([message]);
  });

  it.each([
    "https://script.google.com/macros/s/abc/dev",
    "AKfycbDEPLOYxyz789",
    "https://evil.example.com/macros/s/abc/exec",
  ])("getAppLink refuses WEB_APP_URL=%s", async (value) => {
    g.__GAS_DEPLOYMENT_ID__ = BUILT_ID;
    props.setProperty("WEB_APP_URL", value);
    const { getAppLink } = await load();
    const message = getAppLink();
    expect(message).toMatch(/WEB_APP_URL is not an \/exec URL/);
    expect(message).not.toContain("#gas=");
  });

  it("getAppLink returns the link without a UI, and explains a missing APP_URL", async () => {
    env.SpreadsheetApp.uiAvailable = false;
    props.setProperty("WEB_APP_URL", EXEC);
    const { getAppLink } = await load();
    expect(getAppLink()).toMatch(/^https:\/\/app\.example\.com\/budget\/#gas=/);
    props.deleteProperty("APP_URL");
    expect(getAppLink()).toMatch(/Set the Script Property APP_URL/);
  });
});
