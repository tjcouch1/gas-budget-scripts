/**
 * Google sign-in (OAuth 2.0 authorization code + PKCE, README "Google sign-in"). The web app
 * redirects the whole window to Google; Google redirects back to the app with a one-time `code`.
 *
 * 1. `oauthCallback {state, code, redirectUri}`: the page Google redirected to (whatever browser
 *    context that is) parks the code here for about 5 minutes under a hash of `state`. No exchange.
 * 2. `oauthClaim {state, codeVerifier, nonce}`: the context that started sign-in (only it has the
 *    PKCE verifier) claims the code. The code is used up first, then exchanged at Google's token
 *    endpoint with the client secret and the verifier. The ID token comes straight from that TLS
 *    response, so (per Google) its signature needs no check; its claims are checked.
 *
 * The code, verifier, tokens and secret are never logged. The access token is discarded unused.
 */
import type { AuthConfigDto, AuthMode, SignInResultDto } from "@budget/shared";
import { ApiError } from "./api-error";
import { normalizeEmail, resolveRole } from "./access";
import { createSession } from "./sessions";
import { tryWithScriptLock } from "../util/lock.util";

export const CLIENT_ID_PROPERTY = "OAUTH_CLIENT_ID";
export const CLIENT_SECRET_PROPERTY = "OAUTH_CLIENT_SECRET";
/** Script Property: the web app's address for this sheet; also the OAuth redirect URI */
export const APP_URL_PROPERTY = "APP_URL";
/** Script Property: extra allowed redirect URIs, comma-separated (e.g. a localhost dev server) */
export const EXTRA_REDIRECT_URIS_PROPERTY = "OAUTH_REDIRECT_URIS";

export const GOOGLE_TOKEN_URL = "https://oauth2.googleapis.com/token";
const GOOGLE_ISSUERS = ["https://accounts.google.com", "accounts.google.com"];

/** How long a parked code waits for its claim */
export const CODE_TTL_SECONDS = 300;
const CODE_PREFIX = "auth.code.";

const STATE_PATTERN = /^[A-Za-z0-9._~-]{32,1024}$/;
const CODE_PATTERN = /^[\x21-\x7e]{1,2048}$/;
const VERIFIER_PATTERN = /^[A-Za-z0-9._~-]{43,128}$/;
const NONCE_PATTERN = /^[A-Za-z0-9._~-]{16,256}$/;

/** How long sign-in waits for the script lock (taking a code, storing a session) */
export const SIGN_IN_LOCK_TRY_MS = 10000;

const props = () => PropertiesService.getScriptProperties();
/** A Script Property, trimmed; "" when unset */
export const property = (name: string) =>
  props().getProperty(name)?.trim() || "";

export function getClientId(): string {
  return property(CLIENT_ID_PROPERTY);
}

/** Which sign-in methods the API accepts (`AUTH_MODE`, see `AuthMode`) */
export function getAuthMode(): AuthMode {
  const raw = props().getProperty("AUTH_MODE")?.trim().toLowerCase() ?? "";
  if (raw === "") return props().getProperty("API_KEY") ? "apikey" : "google";
  if (raw === "apikey" || raw === "both" || raw === "google") return raw;
  throw new ApiError(
    "invalid_config",
    "The Script Property AUTH_MODE must be apikey, both or google.",
  );
}

export function getAuthConfig(mode: AuthMode): AuthConfigDto {
  const clientId = mode === "apikey" ? "" : getClientId();
  return {
    apiKey: mode !== "google",
    google: clientId !== "",
    clientId: clientId || null,
  };
}

function requireGoogle(mode: AuthMode): void {
  if (mode === "apikey")
    throw new ApiError(
      "unauthorized",
      "Google sign-in is turned off for this budget (Script Property AUTH_MODE).",
    );
}

function requireString(value: unknown, name: string, pattern: RegExp): string {
  if (typeof value !== "string" || !pattern.test(value))
    throw new ApiError("bad_request", `Invalid ${name}`);
  return value;
}

function allowedRedirectUris(): string[] {
  return [
    property(APP_URL_PROPERTY),
    ...property(EXTRA_REDIRECT_URIS_PROPERTY).split(","),
  ]
    .map((uri) => uri.trim())
    .filter((uri) => uri !== "");
}

const codeKey = (state: string) =>
  CODE_PREFIX +
  Utilities.base64Encode(
    Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, state),
  );

interface ParkedCode {
  code?: string;
  redirectUri?: string;
  at: number;
  /** Claimed already: kept until it expires so the state cannot be parked again */
  used?: boolean;
}

/** Step 1: parks the code for `CODE_TTL_SECONDS` under a hash of `state` (single use) */
export function handleOAuthCallback(
  req: Record<string, unknown>,
  mode: AuthMode,
): Record<string, never> {
  requireGoogle(mode);
  const state = requireString(req.state, "state", STATE_PATTERN);
  const code = requireString(req.code, "code", CODE_PATTERN);
  const redirectUri =
    typeof req.redirectUri === "string" ? req.redirectUri : "";
  if (!allowedRedirectUris().includes(redirectUri))
    throw new ApiError(
      "bad_request",
      "This redirect URI is not the app's address (Script Property APP_URL).",
    );
  const cache = CacheService.getScriptCache();
  const key = codeKey(state);
  if (cache.get(key) !== null)
    throw new ApiError("bad_request", "This sign-in was already handed over.");
  const parked: ParkedCode = { code, redirectUri, at: Date.now() };
  cache.put(key, JSON.stringify(parked), CODE_TTL_SECONDS);
  return {};
}

/** Takes the parked code for `state` (marking it used), or null when there is none */
function takeParkedCode(
  state: string,
): { code: string; redirectUri: string } | null {
  // Under the script lock: two parallel claims for one state cannot both read the code
  return tryWithScriptLock(
    () => takeParkedCodeLocked(state),
    () => {
      throw new ApiError("busy", "Sign-in is busy. Try again.");
    },
    SIGN_IN_LOCK_TRY_MS,
  );
}

function takeParkedCodeLocked(
  state: string,
): { code: string; redirectUri: string } | null {
  const cache = CacheService.getScriptCache();
  const key = codeKey(state);
  const raw = cache.get(key);
  if (raw === null) return null;
  let parked: ParkedCode;
  try {
    parked = JSON.parse(raw) as ParkedCode;
  } catch {
    return null;
  }
  if (parked.used)
    throw new ApiError(
      "bad_request",
      "This sign-in was already used. Start again.",
    );
  if (!parked.code || !parked.redirectUri) return null;
  if (Date.now() - parked.at > CODE_TTL_SECONDS * 1000) return null;
  // Used up before the exchange, so it can never be claimed twice
  const used: ParkedCode = { at: parked.at, used: true };
  cache.put(key, JSON.stringify(used), CODE_TTL_SECONDS);
  return { code: parked.code, redirectUri: parked.redirectUri };
}

/** Decodes the claims of a JWT (no signature check: it came straight from Google over TLS) */
function decodeClaims(idToken: unknown): Record<string, unknown> | null {
  if (typeof idToken !== "string") return null;
  const parts = idToken.split(".");
  if (parts.length !== 3) return null;
  try {
    // JWT segments have no base64 padding; Apps Script does not promise to accept that
    const segment = parts[1].replace(/=+$/, "");
    const padded = segment + "=".repeat((4 - (segment.length % 4)) % 4);
    const json = Utilities.newBlob(
      Utilities.base64DecodeWebSafe(padded),
    ).getDataAsString();
    const claims: unknown = JSON.parse(json);
    return typeof claims === "object" &&
      claims !== null &&
      !Array.isArray(claims)
      ? (claims as Record<string, unknown>)
      : null;
  } catch {
    return null;
  }
}

export type TokenFailure =
  /** The script may not call other servers (never authorized for it) */
  | { kind: "permission" }
  | { kind: "network" }
  /** Google answered with an error; `error` is its code, "" when it is not a plain code */
  | { kind: "refused"; status: number; error: string };

/** Google's `error` code from an answer, only when it is a plain code. Nothing else is kept */
function errorCodeOf(text: string): string {
  try {
    const error = (JSON.parse(text) as { error?: unknown } | null)?.error;
    return typeof error === "string" && /^[a-z_]{1,64}$/.test(error)
      ? error
      : "";
  } catch {
    return "";
  }
}

/** POSTs to Google's token endpoint. Failures never carry the request, the body or thrown text */
export function requestToken(
  payload: Record<string, string>,
): TokenFailure | { kind: "ok"; status: 200; text: string } {
  let status: number;
  let text: string;
  try {
    const response = UrlFetchApp.fetch(GOOGLE_TOKEN_URL, {
      method: "post",
      payload,
      muteHttpExceptions: true,
    });
    status = response.getResponseCode();
    text = response.getContentText();
  } catch (e) {
    // The scope name is in the message whatever its language
    return /permission|script\.external_request/i.test(String(e))
      ? { kind: "permission" }
      : { kind: "network" };
  }
  return status === 200
    ? { kind: "ok", status, text }
    : { kind: "refused", status, error: errorCodeOf(text) };
}

const RUN_CHECK =
  "The owner can run checkGoogleSignIn in the Apps Script editor to find the cause.";

function refusalHint(error: string, redirectUri: string): string {
  switch (error) {
    case "invalid_client":
      return `The client ID or client secret is wrong. The owner must copy both again from the Google Cloud OAuth client into the Script Properties ${CLIENT_ID_PROPERTY} and ${CLIENT_SECRET_PROPERTY}.`;
    case "redirect_uri_mismatch":
      return `The app's address is not registered. The owner must add this Authorized redirect URI to the Google Cloud OAuth client, exactly: ${redirectUri}`;
    case "invalid_grant":
      return `The sign-in code expired or was already used. Please sign in again. If it keeps failing: ${RUN_CHECK}`;
    case "unauthorized_client":
      return `This OAuth client may not sign people in this way. The owner must use a client of type "Web application" in Google Cloud.`;
    default:
      return `Please try again. If it keeps failing: ${RUN_CHECK}`;
  }
}

/** What went wrong and what to do, safe to show to anyone signing in */
export function tokenFailureMessage(
  failure: TokenFailure,
  redirectUri: string,
): string {
  switch (failure.kind) {
    case "permission":
      return "The budget script does not have permission to contact Google. The owner must run checkGoogleSignIn in the Apps Script editor and approve every permission.";
    case "network":
      return "The budget script could not reach Google. Please try again in a few minutes.";
    case "refused":
      return `Google refused the sign-in (HTTP ${failure.status}${failure.error ? `, ${failure.error}` : ""}). ${refusalHint(failure.error, redirectUri)}`;
  }
}

/** Exchanges the code at Google and returns the verified email. Throws `unauthorized` */
function exchangeCode(
  code: string,
  redirectUri: string,
  codeVerifier: string,
  nonce: string,
  clientId: string,
  clientSecret: string,
): string {
  const result = requestToken({
    code,
    client_id: clientId,
    client_secret: clientSecret,
    redirect_uri: redirectUri,
    grant_type: "authorization_code",
    code_verifier: codeVerifier,
  });
  if (result.kind !== "ok") {
    Logger.log(
      `Google token exchange failed: ${
        result.kind === "refused"
          ? `HTTP ${result.status} ${result.error}`.trim()
          : result.kind
      }`,
    );
    throw new ApiError(
      "unauthorized",
      tokenFailureMessage(result, redirectUri),
    );
  }
  let idToken: unknown;
  try {
    idToken = (JSON.parse(result.text) as { id_token?: unknown } | null)
      ?.id_token;
  } catch {
    idToken = undefined;
  }
  const claims = decodeClaims(idToken);
  if (!claims) {
    Logger.log("Google ID token missing or unreadable");
    throw new ApiError(
      "unauthorized",
      "Google approved the sign-in, but its ID token was missing or could not be read. Please try again, and report this if it keeps happening.",
    );
  }

  const audience = Array.isArray(claims.aud) ? claims.aud : [claims.aud];
  const nowSeconds = Date.now() / 1000;
  const problems: string[] = [];
  if (!GOOGLE_ISSUERS.includes(String(claims.iss))) problems.push("iss");
  if (!audience.includes(clientId)) problems.push("aud");
  if (typeof claims.exp !== "number" || claims.exp <= nowSeconds)
    problems.push("exp");
  if (claims.email_verified !== true && claims.email_verified !== "true")
    problems.push("email_verified");
  if (claims.nonce !== nonce) problems.push("nonce");
  const email = normalizeEmail(claims.email);
  if (!email) problems.push("email");
  if (problems.length > 0) {
    // Names of the checks only, never the values
    Logger.log(`Google ID token rejected: ${problems.join(", ")}`);
    throw new ApiError(
      "unauthorized",
      `Google's ID token was rejected (failed checks: ${problems.join(", ")}). Please try again, and report this if it keeps happening.`,
    );
  }
  return email;
}

/** Step 2: claims the parked code with the PKCE verifier and issues a session */
export function handleOAuthClaim(
  req: Record<string, unknown>,
  mode: AuthMode,
): SignInResultDto {
  requireGoogle(mode);
  const state = requireString(req.state, "state", STATE_PATTERN);
  const codeVerifier = requireString(
    req.codeVerifier,
    "codeVerifier",
    VERIFIER_PATTERN,
  );
  const nonce = requireString(req.nonce, "nonce", NONCE_PATTERN);
  const clientId = getClientId();
  const clientSecret = property(CLIENT_SECRET_PROPERTY);
  if (!clientId || !clientSecret)
    throw new ApiError(
      "invalid_config",
      `Google sign-in needs the Script Properties ${CLIENT_ID_PROPERTY} and ${CLIENT_SECRET_PROPERTY}.`,
    );

  const parked = takeParkedCode(state);
  if (!parked)
    throw new ApiError(
      "not_found",
      "Sign-in has not finished yet, or it expired. Try again.",
    );
  const email = exchangeCode(
    parked.code,
    parked.redirectUri,
    codeVerifier,
    nonce,
    clientId,
    clientSecret,
  );
  // Always the current sharing at sign-in, never the cache
  const role = resolveRole(email, true);
  if (!role)
    throw new ApiError(
      "unauthorized",
      `This Google account (${email}) isn't shared on this budget. Ask the owner to share the spreadsheet with it, or sign in with the account it is shared with.`,
    );
  const session = createSession(email, req.deviceLabel);
  Logger.log(`Signed in to the web app: ${email} (${role})`);
  return { session, email, role };
}
