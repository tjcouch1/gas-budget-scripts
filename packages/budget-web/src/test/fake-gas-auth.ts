/**
 * A fake budget web app for Google sign-in tests: parks codes (oauthCallback) and hands out a
 * session on a claim whose verifier matches the authorization's PKCE challenge, like the real
 * server and Google together. Every other action answers with an empty pay period.
 */
import { vi } from "vitest";
import { pkceChallenge } from "../auth/google-sign-in.ts";
import { makeState } from "./fixtures.ts";

export const GAS = "https://script.google.com/macros/s/TEST/exec";
export const OTHER_GAS = "https://script.google.com/macros/s/OTHER/exec";
export const CLIENT_ID = "test-client.apps.googleusercontent.com";
export const SESSION = `s1.00000000-0000-4000-8000-000000000001.${"ab".repeat(32)}`;

type Req = Record<string, unknown> & { action: string };

/**
 * A fake budget web app: parks codes (oauthCallback) and hands out a session on a claim whose
 * verifier matches the authorization's PKCE challenge, like the real server and Google together
 */
export function fakeGas() {
  const sent: { url: string; req: Req }[] = [];
  const parked = new Map<string, string>();
  /** code -> PKCE challenge + nonce, as "Google" approved it */
  const approved = new Map<string, { challenge: string; nonce: string }>();
  let mode = { apiKey: true, google: true };
  let claimError: { code: string; message: string } | null = null;
  let sessionsValid = true;
  const fetchImpl = vi.fn(async (url: string, init: RequestInit) => {
    const req = JSON.parse(init.body as string) as Req;
    sent.push({ url, req });
    const ok = (data: unknown) => ({ ok: true, data });
    const fail = (code: string, message: string) => ({
      ok: false,
      error: { code, message },
    });
    let body: unknown;
    switch (req.action) {
      case "getAuthConfig":
        body = ok({ ...mode, clientId: mode.google ? CLIENT_ID : null });
        break;
      case "oauthCallback":
        if (parked.has(String(req.state)))
          body = fail("bad_request", "already handed over");
        else {
          parked.set(String(req.state), String(req.code));
          body = ok({});
        }
        break;
      case "oauthClaim": {
        const code = parked.get(String(req.state));
        if (code === undefined) {
          body = fail("not_found", "Sign-in has not finished yet");
          break;
        }
        if (code === "") {
          body = fail(
            "bad_request",
            "This sign-in was already used. Start again.",
          );
          break;
        }
        parked.set(String(req.state), "");
        const auth = approved.get(code);
        if (claimError) body = { ok: false, error: claimError };
        else if (
          !auth ||
          auth.challenge !== (await pkceChallenge(String(req.codeVerifier))) ||
          auth.nonce !== req.nonce
        )
          body = fail(
            "unauthorized",
            "Google refused the sign-in (HTTP 400, invalid_grant). The sign-in code expired or was already used. Please sign in again.",
          );
        else
          body = ok({
            session: SESSION,
            email: "editor@example.com",
            role: "editor",
          });
        break;
      }
      case "signOut":
        body = ok({});
        break;
      default:
        body =
          (req.session === SESSION && sessionsValid) || req.apiKey === "KEY"
            ? ok(makeState([]))
            : fail("unauthorized", "Your sign-in expired. Sign in again.");
    }
    return { text: () => Promise.resolve(JSON.stringify(body)) } as Response;
  });
  return {
    sent,
    fetchImpl,
    setMode: (m: typeof mode) => (mode = m),
    failClaim: (e: { code: string; message: string }) => (claimError = e),
    /** Every session is refused from now on (expired or revoked) */
    expireSessions: () => (sessionsValid = false),
    /** "Google": approves the authorization URL and returns the redirect parameters */
    approve(authorizeUrl: string) {
      const url = new URL(authorizeUrl);
      const code = `4/code-${approved.size + 1}`;
      approved.set(code, {
        challenge: url.searchParams.get("code_challenge")!,
        nonce: url.searchParams.get("nonce")!,
      });
      return { code, state: url.searchParams.get("state")! };
    },
  };
}
