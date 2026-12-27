import { afterEach, describe, expect, it } from "vitest";
import {
  appRedirectUri,
  authorizeEndpoint,
  buildAuthorizeUrl,
  createSignInSecrets,
  deviceLabel,
  encodeState,
  gasUrlFromAppLink,
  gasUrlFromState,
  GOOGLE_AUTHORIZE_URL,
  pkceChallenge,
  takeAppLink,
  takeRedirectParams,
} from "./google-sign-in.ts";

const GAS = "https://script.google.com/macros/s/TEST_deploy-1/exec";

afterEach(() => window.history.replaceState(null, "", "/"));

describe("PKCE, state and nonce", () => {
  it("computes the S256 challenge of RFC 7636's example", async () => {
    expect(
      await pkceChallenge("dBjftJeZ4CVP-mB92K27uhbUJU1p1r_wW1gFWFOEjXk"),
    ).toBe("E9Melhoa2OwvFrEMTJguCHaoeK1t8URWbuGJSstw-cM");
  });

  it("makes a 64-character verifier and long random state and nonce, new each time", () => {
    const a = createSignInSecrets(GAS);
    const b = createSignInSecrets(GAS);
    expect(a.verifier).toMatch(/^[A-Za-z0-9_-]{64}$/);
    expect(a.nonce).toMatch(/^[A-Za-z0-9_-]{43}$/);
    expect(a.state).toMatch(/^[A-Za-z0-9_-]{43}\.[A-Za-z0-9_-]+$/);
    expect(new Set([a.verifier, b.verifier]).size).toBe(2);
    expect(new Set([a.state, b.state]).size).toBe(2);
    expect(new Set([a.nonce, b.nonce]).size).toBe(2);
  });

  it("carries the web app URL in the state, and reads back only a valid one", () => {
    expect(gasUrlFromState(encodeState("r".repeat(43), GAS))).toBe(GAS);
    expect(
      gasUrlFromState(
        encodeState("r".repeat(43), "https://evil.example.com/exec"),
      ),
    ).toBeNull();
    for (const bad of ["", "nodot", `${"r".repeat(43)}.%%%`, "a.b.c"])
      expect(gasUrlFromState(bad)).toBeNull();
  });
});

describe("authorization request", () => {
  it("asks Google for a code with PKCE S256, state, nonce and only openid email", () => {
    const url = new URL(
      buildAuthorizeUrl({
        endpoint: GOOGLE_AUTHORIZE_URL,
        clientId: "test-client.apps.googleusercontent.com",
        redirectUri: "https://app.example.com/budget/",
        state: "STATE",
        nonce: "NONCE",
        codeChallenge: "CHALLENGE",
      }),
    );
    expect(url.origin + url.pathname).toBe(
      "https://accounts.google.com/o/oauth2/v2/auth",
    );
    expect(Object.fromEntries(url.searchParams)).toEqual({
      client_id: "test-client.apps.googleusercontent.com",
      redirect_uri: "https://app.example.com/budget/",
      response_type: "code",
      scope: "openid email",
      code_challenge: "CHALLENGE",
      code_challenge_method: "S256",
      state: "STATE",
      nonce: "NONCE",
      prompt: "select_account",
    });
  });

  it("uses Google for real web app URLs, and the demo's fake page only for a local dev backend", () => {
    expect(authorizeEndpoint(GAS)).toBe(GOOGLE_AUTHORIZE_URL);
    expect(authorizeEndpoint("http://127.0.0.1:8788/macros/s/demo/exec")).toBe(
      "http://127.0.0.1:8788/__debug/oauth/authorize",
    );
  });

  it("redirects back to the app's root", () => {
    expect(appRedirectUri()).toBe(`${window.location.origin}/`);
  });

  it("labels the device from the user agent", () => {
    expect(
      deviceLabel(
        "Mozilla/5.0 (iPhone; CPU iPhone OS 17_0 like Mac OS X) AppleWebKit/605.1.15 Version/17.0 Mobile/15E148 Safari/604.1",
      ),
    ).toBe("iPhone (Safari)");
    expect(
      deviceLabel(
        "Mozilla/5.0 (Linux; Android 14; Pixel 8) AppleWebKit/537.36 Chrome/126.0 Mobile Safari/537.36",
      ),
    ).toBe("Android (Chrome)");
    expect(deviceLabel("")).toBe("Browser");
  });
});

describe("a pasted app link", () => {
  const link = (gas: string) =>
    `https://app.example.com/budget/test/#gas=${encodeURIComponent(gas)}`;

  it("gives the web app URL", () => {
    expect(gasUrlFromAppLink(` ${link(GAS)}\n`)).toBe(GAS);
    expect(gasUrlFromAppLink(`https://app.example.com/#gas=${GAS}`)).toBe(GAS);
  });

  it("is null for anything but a link to a valid /exec URL", () => {
    for (const text of [
      "",
      GAS,
      link("https://evil.example.com/macros/s/x/exec"),
      link("https://script.google.com/macros/s/x/dev"),
      "https://app.example.com/#gas=%E0%A4%A",
      `#gas=${encodeURIComponent(GAS)}`,
    ])
      expect(gasUrlFromAppLink(text), text).toBeNull();
  });
});

describe("reading the address bar", () => {
  it("takes the code and state and strips them, keeping the rest", () => {
    window.history.replaceState(
      null,
      "",
      "/?code=4%2Fabc&state=S.T&scope=email&keep=1#/envelopes",
    );
    expect(takeRedirectParams(window)).toEqual({
      code: "4/abc",
      state: "S.T",
    });
    expect(window.location.search).toBe("?keep=1");
    expect(window.location.hash).toBe("#/envelopes");
    expect(takeRedirectParams(window)).toBeNull();
  });

  it("takes an error answer (cancelled sign-in)", () => {
    window.history.replaceState(null, "", "/?error=access_denied&state=S");
    expect(takeRedirectParams(window)).toEqual({
      error: "access_denied",
      state: "S",
    });
    expect(window.location.search).toBe("");
  });

  it("is null without sign-in parameters", () => {
    window.history.replaceState(null, "", "/?x=1");
    expect(takeRedirectParams(window)).toBeNull();
    expect(window.location.search).toBe("?x=1");
  });

  it("takes the web app URL from an app link fragment and clears it", () => {
    window.history.replaceState(null, "", `/#gas=${encodeURIComponent(GAS)}`);
    expect(takeAppLink(window)).toBe(GAS);
    expect(window.location.hash).toBe("");
    expect(takeAppLink(window)).toBeNull();
  });

  it("ignores and clears an app link with an invalid URL", () => {
    window.history.replaceState(
      null,
      "",
      `/#gas=${encodeURIComponent("https://evil.example.com/exec")}`,
    );
    expect(takeAppLink(window)).toBeNull();
    expect(window.location.hash).toBe("");
  });
});
