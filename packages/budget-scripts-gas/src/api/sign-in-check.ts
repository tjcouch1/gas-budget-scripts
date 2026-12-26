/**
 * "Check Google sign-in" (sheet menu, or run it in the Apps Script editor): asks for every
 * permission the script needs, then reports what Google sign-in depends on, one line each. Never
 * shows the client secret.
 */
import { shortDeploymentId } from "@budget/shared";
import { tryAlert } from "./auth-menu";
import { getDeploymentUrl } from "./deployment";
import {
  APP_URL_PROPERTY,
  CLIENT_ID_PROPERTY,
  CLIENT_SECRET_PROPERTY,
  getAuthMode,
  getClientId,
  property,
  requestToken,
  tokenFailureMessage,
} from "./google-auth";

const CLIENT_ID_PATTERN = /^[A-Za-z0-9._-]+\.apps\.googleusercontent\.com$/;

function checkAuthMode(): string {
  try {
    const mode = getAuthMode();
    return mode === "apikey"
      ? "PROBLEM: AUTH_MODE is apikey, so Google sign-in is turned off. Set it to both or google."
      : `OK: AUTH_MODE is ${mode}`;
  } catch (e) {
    return `PROBLEM: ${e instanceof Error ? e.message : "AUTH_MODE is not valid."}`;
  }
}

function checkClientId(clientId: string): string {
  if (!clientId) return `PROBLEM: ${CLIENT_ID_PROPERTY} is not set`;
  return CLIENT_ID_PATTERN.test(clientId)
    ? `OK: ${CLIENT_ID_PROPERTY} is set and has the right form`
    : `PROBLEM: ${CLIENT_ID_PROPERTY} must end in .apps.googleusercontent.com. Copy the client ID again.`;
}

function checkAppUrl(appUrl: string): string {
  if (!appUrl) return `PROBLEM: ${APP_URL_PROPERTY} is not set`;
  if (!/^https:\/\/[^\s/?#]+\//.test(appUrl))
    return `PROBLEM: ${APP_URL_PROPERTY} must be a full https:// address`;
  return appUrl.endsWith("/")
    ? `OK: ${APP_URL_PROPERTY} is ${appUrl}`
    : `PROBLEM: ${APP_URL_PROPERTY} must end in "/"`;
}

function checkDeployment(): string {
  const deployment = getDeploymentUrl();
  return deployment.url === null
    ? `PROBLEM: ${deployment.problem}`
    : `OK: The web app deployment is ${shortDeploymentId(deployment.url)} (${deployment.source}). It must match the ID in the app's Settings.`;
}

/**
 * Asks Google's token endpoint with a made-up code: how it refuses tells whether it accepts the
 * client. Google does not document which check comes first, so only what an answer proves is said.
 */
function probeGoogle(
  clientId: string,
  clientSecret: string,
  appUrl: string,
): string[] {
  const result = requestToken({
    code: "4/checkGoogleSignIn-not-a-real-code",
    client_id: clientId,
    client_secret: clientSecret,
    redirect_uri: appUrl,
    grant_type: "authorization_code",
  });
  if (result.kind === "permission" || result.kind === "network")
    return [`PROBLEM: ${tokenFailureMessage(result, appUrl)}`];
  const reachable = "OK: Google is reachable from this script";
  if (!clientId || !clientSecret)
    return [
      reachable,
      "NOTE: The client ID and secret were not tested, because one is missing.",
    ];
  const error = result.kind === "refused" ? result.error : "";
  if (error === "invalid_grant")
    return [
      reachable,
      `OK: Google accepted the client ID and secret (it refused only the made-up test code, as expected). This does not prove that the redirect URI is registered: check that the OAuth client's Authorized redirect URIs contain exactly ${appUrl || `the ${APP_URL_PROPERTY}`}`,
    ];
  if (
    result.kind === "refused" &&
    (error === "invalid_client" ||
      error === "redirect_uri_mismatch" ||
      error === "unauthorized_client")
  )
    return [reachable, `PROBLEM: ${tokenFailureMessage(result, appUrl)}`];
  return [
    reachable,
    `NOTE: Google's answer to the test was unexpected (HTTP ${result.status}${error ? `, ${error}` : ""}), so the client ID and secret could not be judged. Try again later.`,
  ];
}

/** Returns the report (the in-sheet menu writes it next to the item) and shows it on desktop */
export function checkGoogleSignIn(): string {
  // Ends the run with Google's authorization prompt when a permission is missing. Not caught, so
  // the prompt is never swallowed.
  if (typeof ScriptApp.requireAllScopes === "function")
    ScriptApp.requireAllScopes(ScriptApp.AuthMode.FULL);

  const clientId = getClientId();
  const clientSecret = property(CLIENT_SECRET_PROPERTY);
  const appUrl = property(APP_URL_PROPERTY);
  const report = [
    "Google sign-in check",
    checkAuthMode(),
    checkClientId(clientId),
    clientSecret
      ? `OK: ${CLIENT_SECRET_PROPERTY} is set (its value is never shown)`
      : `PROBLEM: ${CLIENT_SECRET_PROPERTY} is not set`,
    checkAppUrl(appUrl),
    checkDeployment(),
    ...probeGoogle(clientId, clientSecret, appUrl),
  ].join("\n");
  // The execution log shows it when run from the editor, where the alert opens in the sheet's tab
  Logger.log(report);
  tryAlert(report);
  return report;
}
