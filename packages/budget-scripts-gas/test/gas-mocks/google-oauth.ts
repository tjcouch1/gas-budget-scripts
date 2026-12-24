/**
 * A fake of Google's OAuth 2.0 token endpoint for the `UrlFetchApp` mock (tests and the local demo
 * backend only). It checks what Google checks for a Web client: the client ID and secret, a one-time
 * code, the redirect URI of the authorization, and the PKCE S256 verifier. It answers with an
 * unsigned ID token (the server takes tokens from this direct response, so it never checks a
 * signature).
 */
import { createHash, randomBytes } from "node:crypto";
import type { MockFetchCall } from "./services";

export const GOOGLE_TOKEN_URL = "https://oauth2.googleapis.com/token";

/** What the fake "account picker" approved for one authorization code */
export interface FakeAuthorization {
  email: string;
  /** The nonce of the authorization request (copied into the ID token) */
  nonce: string;
  codeChallenge: string;
  redirectUri: string;
  /** Default true */
  emailVerified?: boolean;
  /** Overrides any ID token claim (e.g. `aud`, `iss`, `exp`) */
  claims?: Record<string, unknown>;
}

const base64Url = (text: string | Buffer) =>
  Buffer.from(text).toString("base64url");

/** An unsigned JWT with these claims */
export function encodeIdToken(claims: Record<string, unknown>): string {
  return `${base64Url(JSON.stringify({ alg: "RS256", typ: "JWT" }))}.${base64Url(
    JSON.stringify(claims),
  )}.${base64Url("fake-signature")}`;
}

/** PKCE S256: base64url(SHA-256(verifier)) without padding */
export function pkceChallenge(verifier: string): string {
  return createHash("sha256").update(verifier).digest("base64url");
}

const fail = (code: number, error: string) => ({
  code,
  body: JSON.stringify({ error }),
});

export class FakeGoogleOAuth {
  readonly codes = new Map<string, FakeAuthorization>();

  constructor(
    public clientId: string,
    public clientSecret: string,
  ) {}

  /** Approves an authorization (as if the person picked `email`) and returns its one-time code */
  authorize(authorization: FakeAuthorization): string {
    const code = `4/fake-${randomBytes(12).toString("base64url")}`;
    this.codes.set(code, authorization);
    return code;
  }

  /** Answers a `UrlFetchApp.fetch` call like Google's token endpoint */
  handle(call: MockFetchCall): { code: number; body: string } {
    if (call.url !== GOOGLE_TOKEN_URL) return fail(404, "not_found");
    if (call.params.method?.toLowerCase() !== "post")
      return fail(405, "method_not_allowed");
    const payload =
      typeof call.params.payload === "object" ? call.params.payload : {};
    if (payload.grant_type !== "authorization_code")
      return fail(400, "unsupported_grant_type");
    if (
      payload.client_id !== this.clientId ||
      payload.client_secret !== this.clientSecret
    )
      return fail(401, "invalid_client");
    const authorization = this.codes.get(payload.code ?? "");
    if (!authorization) return fail(400, "invalid_grant");
    // A code works once, even when the exchange fails
    this.codes.delete(payload.code ?? "");
    if (authorization.redirectUri !== payload.redirect_uri)
      return fail(400, "redirect_uri_mismatch");
    if (
      pkceChallenge(payload.code_verifier ?? "") !== authorization.codeChallenge
    )
      return fail(400, "invalid_grant");
    const now = Math.floor(Date.now() / 1000);
    const idToken = encodeIdToken({
      iss: "https://accounts.google.com",
      aud: this.clientId,
      azp: this.clientId,
      sub: `sub-${authorization.email}`,
      email: authorization.email,
      email_verified: authorization.emailVerified ?? true,
      nonce: authorization.nonce,
      iat: now,
      exp: now + 3600,
      ...authorization.claims,
    });
    return {
      code: 200,
      body: JSON.stringify({
        access_token: "fake-access-token",
        expires_in: 3599,
        scope: "openid https://www.googleapis.com/auth/userinfo.email",
        token_type: "Bearer",
        id_token: idToken,
      }),
    };
  }
}
