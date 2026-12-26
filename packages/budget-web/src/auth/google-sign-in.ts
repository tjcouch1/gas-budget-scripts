/**
 * Google sign-in helpers (README "Google sign-in"): a full-page OAuth 2.0 authorization-code
 * redirect with PKCE (S256), `state` and `nonce`. No Google script runs in the page; the app only
 * builds the authorization URL and reads `code`/`state` from the address bar when Google sends the
 * browser back to the app's root.
 */
import { validateGasUrl } from "../crypto/credential-vault.ts";

export const GOOGLE_AUTHORIZE_URL =
  "https://accounts.google.com/o/oauth2/v2/auth";

function base64Url(bytes: Uint8Array): string {
  let binary = "";
  for (const b of bytes) binary += String.fromCharCode(b);
  return btoa(binary)
    .replace(/\+/g, "-")
    .replace(/\//g, "_")
    .replace(/=+$/, "");
}

function fromBase64Url(text: string): string | null {
  if (!/^[A-Za-z0-9_-]+$/.test(text)) return null;
  try {
    const binary = atob(text.replace(/-/g, "+").replace(/_/g, "/"));
    const bytes = Uint8Array.from(binary, (c) => c.charCodeAt(0));
    return new TextDecoder("utf-8", { fatal: true }).decode(bytes);
  } catch {
    return null;
  }
}

/** `bytes` random bytes from the platform CSPRNG, base64url without padding */
export function randomBase64Url(bytes: number): string {
  return base64Url(crypto.getRandomValues(new Uint8Array(bytes)));
}

/** PKCE S256: base64url(SHA-256(verifier)) */
export async function pkceChallenge(verifier: string): Promise<string> {
  const digest = await crypto.subtle.digest(
    "SHA-256",
    new TextEncoder().encode(verifier),
  );
  return base64Url(new Uint8Array(digest));
}

/**
 * `state` = 32 random bytes + the web app URL, so a callback that lands in a browser context
 * without the pending sign-in (an installed iOS app's redirect opening in Safari) still knows which
 * budget to hand the code to. The URL is not secret; the random part makes the state unguessable.
 */
export function encodeState(random: string, gasWebAppUrl: string): string {
  return `${random}.${base64Url(new TextEncoder().encode(gasWebAppUrl))}`;
}

/** The web app URL a state carries, only when it is a valid one */
export function gasUrlFromState(state: string): string | null {
  const parts = state.split(".");
  if (parts.length !== 2 || parts[0].length < 32) return null;
  const url = fromBase64Url(parts[1]);
  return url !== null && validateGasUrl(url) ? url : null;
}

export interface SignInSecrets {
  state: string;
  nonce: string;
  verifier: string;
}

export function createSignInSecrets(gasWebAppUrl: string): SignInSecrets {
  return {
    state: encodeState(randomBase64Url(32), gasWebAppUrl),
    nonce: randomBase64Url(32),
    // 48 bytes -> 64 base64url characters (RFC 7636 allows 43-128)
    verifier: randomBase64Url(48),
  };
}

/**
 * Where to send the browser to sign in. Always Google, except for the local demo backend in a dev
 * build (`import.meta.env.DEV` is a build-time constant, so production bundles drop that branch)
 */
export function authorizeEndpoint(gasWebAppUrl: string): string {
  if (import.meta.env.DEV) {
    const url = new URL(gasWebAppUrl);
    if (
      url.protocol === "http:" &&
      (url.hostname === "127.0.0.1" || url.hostname === "localhost")
    )
      return `${url.origin}/__debug/oauth/authorize`;
  }
  return GOOGLE_AUTHORIZE_URL;
}

export function buildAuthorizeUrl(options: {
  endpoint: string;
  clientId: string;
  redirectUri: string;
  state: string;
  nonce: string;
  codeChallenge: string;
}): string {
  const url = new URL(options.endpoint);
  const params: Record<string, string> = {
    client_id: options.clientId,
    redirect_uri: options.redirectUri,
    response_type: "code",
    scope: "openid email",
    code_challenge: options.codeChallenge,
    code_challenge_method: "S256",
    state: options.state,
    nonce: options.nonce,
    // Always show the account picker, so a family member can choose their own account
    prompt: "select_account",
  };
  for (const [key, value] of Object.entries(params))
    url.searchParams.set(key, value);
  return url.toString();
}

/** The app's root URL: the redirect URI registered for this site (prod root or /test/) */
export function appRedirectUri(): string {
  return new URL(import.meta.env.BASE_URL, window.location.origin).href;
}

export interface RedirectParams {
  code?: string;
  state?: string;
  error?: string;
}

const SIGN_IN_PARAMS = [
  "code",
  "state",
  "error",
  "scope",
  "authuser",
  "prompt",
  "hd",
  "iss",
  "error_description",
  "error_uri",
];

/**
 * Reads Google's answer (`code` and `state`, or `error`) from the address bar and removes it
 * right away (history.replaceState), so the code is never bookmarked, shared or reused on reload
 */
export function takeRedirectParams(win: Window): RedirectParams | null {
  const url = new URL(win.location.href);
  const code = url.searchParams.get("code");
  const state = url.searchParams.get("state");
  const error = url.searchParams.get("error");
  if (code === null && error === null) return null;
  for (const name of SIGN_IN_PARAMS) url.searchParams.delete(name);
  win.history.replaceState(
    win.history.state,
    "",
    url.pathname + url.search + url.hash,
  );
  const params: RedirectParams = {};
  if (code !== null) params.code = code;
  if (error !== null) params.error = error;
  if (state !== null) params.state = state;
  return params;
}

/** The web app URL in an app link's fragment (`#gas=<url>`), only when it is a valid one */
function gasUrlFromHash(hash: string): string | null {
  if (!hash.startsWith("#gas=")) return null;
  let value: string;
  try {
    value = decodeURIComponent(hash.slice("#gas=".length));
  } catch {
    return null;
  }
  return validateGasUrl(value) ? value.trim() : null;
}

/** The web app URL in a whole pasted app link (`https://…/#gas=…`), or null when it is not one */
export function gasUrlFromAppLink(text: string): string | null {
  const match = /^https?:\/\/[^#\s]+(#gas=\S+)$/.exec(text.trim());
  return match ? gasUrlFromHash(match[1]!) : null;
}

/**
 * Reads the web app URL from an app link (`#gas=<url>`, from the sheet menu "Get app link") and
 * clears the fragment. A fragment never reaches a server or its logs
 */
export function takeAppLink(win: Window): string | null {
  const hash = win.location.hash;
  if (!hash.startsWith("#gas=")) return null;
  const url = new URL(win.location.href);
  win.history.replaceState(win.history.state, "", url.pathname + url.search);
  return gasUrlFromHash(hash);
}

/** A short label for this device, shown with its session (e.g. "iPhone (Safari)") */
export function deviceLabel(userAgent: string): string {
  const platform = /iPhone/.test(userAgent)
    ? "iPhone"
    : /iPad/.test(userAgent)
      ? "iPad"
      : /Android/.test(userAgent)
        ? "Android"
        : /Windows/.test(userAgent)
          ? "Windows"
          : /Mac OS X|Macintosh/.test(userAgent)
            ? "Mac"
            : /Linux/.test(userAgent)
              ? "Linux"
              : "";
  const browser = /Edg\//.test(userAgent)
    ? "Edge"
    : /Firefox\//.test(userAgent)
      ? "Firefox"
      : /Chrome\/|CriOS\//.test(userAgent)
        ? "Chrome"
        : /Safari\//.test(userAgent)
          ? "Safari"
          : "";
  if (!platform && !browser) return "Browser";
  return browser ? `${platform || "Browser"} (${browser})` : platform;
}
