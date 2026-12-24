/**
 * The Google sign-in flow (README "Google sign-in"), robust to the redirect landing outside the
 * app (an installed iOS app whose redirect opens in Safari):
 *
 * 1. `start`: make the PKCE verifier, state and nonce; keep them encrypted in this app's vault
 *    (`PendingSignIn`, 10 minutes); return Google's authorization URL.
 * 2. Google redirects to the app root with `code` and `state`. `completeRedirect` hands the code to
 *    the budget (`oauthCallback`: parked server-side, no verifier needed), then, in the context that
 *    holds the matching verifier, claims it (`oauthClaim`) and stores the session in the vault.
 * 3. In a context without the pending sign-in, it only offers to hand the code over (after the
 *    person confirms) and asks them to return to the app, which claims it with `finishPending`
 *    (on focus, or the "Finish sign-in" button). The code is useless without the verifier.
 */
import {
  describeExecTarget,
  shortDeploymentId,
  type AuthConfigDto,
  type AuthRole,
  type SignInResultDto,
} from "@budget/shared";
import { ApiError, type CallPublicApi } from "../api/client.ts";
import {
  type CredentialVault,
  type PendingSignIn,
  validateGasUrl,
} from "../crypto/credential-vault.ts";
import {
  appRedirectUri,
  authorizeEndpoint,
  buildAuthorizeUrl,
  createSignInSecrets,
  deviceLabel,
  gasUrlFromState,
  pkceChallenge,
  type RedirectParams,
} from "./google-sign-in.ts";

/** How long a started sign-in may take */
export const PENDING_MAX_AGE_MS = 10 * 60 * 1000;

export const DIDNT_COME_BACK =
  "Sign-in didn't come back to the app — try again.";

export type SignInOutcome =
  | { kind: "signed-in"; email: string; role: AuthRole }
  /** The code has not been handed over yet (the redirect went to another browser context). */
  | { kind: "waiting" }
  /** Landed outside the app: hand the code to `target` only after the person confirms. */
  | {
      kind: "confirm-handoff";
      /** Host + path of the target /exec URL with the deployment ID suffix (`describeExecTarget`) */
      target: string;
      /** The deployment's short ID (`…abc123`), as "Get app link" shows it */
      shortId: string;
      confirm: () => Promise<SignInOutcome>;
    }
  /** Handed over: the person should return to the Budget app to finish. */
  | { kind: "handed-off" }
  | { kind: "try-again"; message: string }
  | { kind: "error"; message: string };

const messageOf = (error: unknown) =>
  error instanceof Error ? error.message : String(error);

export class GoogleSignIn {
  constructor(
    private readonly vault: CredentialVault,
    private readonly callPublic: CallPublicApi,
    /** Called before a session for a different web app URL replaces the saved one. */
    private readonly onBudgetChange: () => Promise<void>,
  ) {}

  async getAuthConfig(gasWebAppUrl: string): Promise<AuthConfigDto> {
    const { data } = await this.callPublic<AuthConfigDto>(gasWebAppUrl, {
      action: "getAuthConfig",
    });
    // An older server answers something else: it knows only the API key
    if (
      typeof data !== "object" ||
      data === null ||
      typeof data.apiKey !== "boolean" ||
      typeof data.google !== "boolean"
    )
      return { apiKey: true, google: false, clientId: null };
    return data;
  }

  /** Starts sign-in for this web app URL: returns the URL to send the whole window to. */
  async start(gasWebAppUrl: string): Promise<string> {
    const url = gasWebAppUrl.trim();
    if (!validateGasUrl(url))
      throw new Error(
        "The URL must look like https://script.google.com/macros/s/<deployment-id>/exec",
      );
    if (!globalThis.crypto?.subtle)
      throw new Error(
        "Google sign-in needs a secure page (the HTTPS site or localhost).",
      );
    const config = await this.getAuthConfig(url);
    if (!config.google || !config.clientId)
      throw new Error(
        "Google sign-in is not turned on for this budget (Script Properties AUTH_MODE and OAUTH_CLIENT_ID).",
      );
    const secrets = createSignInSecrets(url);
    const redirectUri = appRedirectUri();
    const pending: PendingSignIn = {
      ...secrets,
      gasWebAppUrl: url,
      redirectUri,
      createdAt: Date.now(),
    };
    await this.vault.savePending(pending);
    return buildAuthorizeUrl({
      endpoint: authorizeEndpoint(url),
      clientId: config.clientId,
      redirectUri,
      state: secrets.state,
      nonce: secrets.nonce,
      codeChallenge: await pkceChallenge(secrets.verifier),
    });
  }

  /** The started sign-in, or null (none, or older than 10 minutes: then it is dropped). */
  private async freshPending(): Promise<PendingSignIn | null> {
    return (await this.loadPending()).pending;
  }

  private async loadPending(): Promise<{
    pending: PendingSignIn | null;
    expired: boolean;
  }> {
    const pending = await this.vault.loadPending().catch(() => null);
    if (!pending) return { pending: null, expired: false };
    if (Date.now() - pending.createdAt > PENDING_MAX_AGE_MS) {
      await this.vault.clearPending();
      return { pending: null, expired: true };
    }
    return { pending, expired: false };
  }

  async hasPending(): Promise<boolean> {
    return (await this.freshPending()) !== null;
  }

  async cancelPending(): Promise<void> {
    await this.vault.clearPending();
  }

  /** Handles Google's redirect back to the app (`takeRedirectParams`). Never throws. */
  async completeRedirect(params: RedirectParams): Promise<SignInOutcome> {
    try {
      const { pending, expired } = await this.loadPending();
      if (params.error) {
        // Whatever was started here is over
        if (pending) await this.vault.clearPending();
        return {
          kind: "try-again",
          message:
            params.error === "access_denied"
              ? "Sign-in was cancelled. Try again."
              : `Google sign-in failed (${params.error}). Try again.`,
        };
      }
      const { code, state } = params;
      if (!code || !state || expired)
        return { kind: "try-again", message: DIDNT_COME_BACK };

      if (pending) {
        // A different sign-in is under way here: never forward a code we did not ask for
        if (pending.state !== state)
          return { kind: "try-again", message: DIDNT_COME_BACK };
        await this.callPublic(pending.gasWebAppUrl, {
          action: "oauthCallback",
          state,
          code,
          redirectUri: pending.redirectUri,
        });
        return await this.claim(pending);
      }

      // No pending sign-in here: maybe it started in the installed app (iOS opens the redirect in
      // Safari). Offer to hand the code to the budget named in the state; the app claims it.
      const gasWebAppUrl = gasUrlFromState(state);
      if (!gasWebAppUrl) return { kind: "try-again", message: DIDNT_COME_BACK };
      const redirectUri = appRedirectUri();
      return {
        kind: "confirm-handoff",
        target: describeExecTarget(gasWebAppUrl),
        shortId: shortDeploymentId(gasWebAppUrl) ?? "",
        confirm: async () => {
          try {
            await this.callPublic(gasWebAppUrl, {
              action: "oauthCallback",
              state,
              code,
              redirectUri,
            });
            return { kind: "handed-off" };
          } catch (error) {
            return { kind: "try-again", message: messageOf(error) };
          }
        },
      };
    } catch (error) {
      return { kind: "error", message: messageOf(error) };
    }
  }

  /**
   * Claims a code handed over from another context (on focus or "Finish sign-in"). Null when
   * nothing is pending. Never throws.
   */
  async finishPending(): Promise<SignInOutcome | null> {
    const pending = await this.freshPending();
    if (!pending) return null;
    try {
      return await this.claim(pending);
    } catch (error) {
      return { kind: "error", message: messageOf(error) };
    }
  }

  private async claim(pending: PendingSignIn): Promise<SignInOutcome> {
    let result: SignInResultDto;
    try {
      ({ data: result } = await this.callPublic<SignInResultDto>(
        pending.gasWebAppUrl,
        {
          action: "oauthClaim",
          state: pending.state,
          codeVerifier: pending.verifier,
          nonce: pending.nonce,
          deviceLabel: deviceLabel(navigator.userAgent),
        },
      ));
    } catch (error) {
      if (error instanceof ApiError && error.code === "not_found") {
        // Not handed over yet; it may still come (the person is finishing in another context)
        return { kind: "waiting" };
      }
      if (error instanceof ApiError && error.isTransient) throw error;
      // The code is used up (or refused): start over
      await this.vault.clearPending();
      if (error instanceof ApiError && error.code === "unauthorized")
        return { kind: "error", message: error.message };
      return { kind: "try-again", message: messageOf(error) };
    }
    const previous = await this.vault.load().catch(() => null);
    if (
      previous &&
      previous.gasWebAppUrl.replace(/\/+$/, "") !==
        pending.gasWebAppUrl.replace(/\/+$/, "")
    )
      await this.onBudgetChange();
    await this.vault.save({
      gasWebAppUrl: pending.gasWebAppUrl,
      session: result.session,
      email: result.email,
      role: result.role,
    });
    await this.vault.clearPending();
    return { kind: "signed-in", email: result.email, role: result.role };
  }
}
