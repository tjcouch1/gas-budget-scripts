/**
 * Sheet menu actions for the web app's Google sign-in. Both work from the menu bar (desktop, with
 * a message box) and from the in-sheet checkbox menu (mobile, no UI): they return a short text that the
 * in-sheet menu writes next to the item.
 */
import { APP_LINK_WARNING, shortDeploymentId } from "@budget/shared";
import { getDeploymentUrl } from "./deployment";
import { APP_URL_PROPERTY } from "./google-auth";
import { revokeAllSessions } from "./sessions";

/** Shows an alert on desktop; only logs where there is no UI */
export function tryAlert(message: string): void {
  try {
    SpreadsheetApp.getUi().alert(message);
  } catch (e) {
    Logger.log(`No UI for the alert (in-sheet menu or trigger): ${e}`);
  }
}

/**
 * Menu "Get app link": the web app's address (Script Property `APP_URL`) with this sheet's
 * deployment URL in the fragment (`#gas=`), which browsers never send to a server. The app reads
 * it into Settings (only when none is saved; otherwise it warns) and removes it from the address
 * bar. Shows the deployment's short ID, which the app shows too. Returns the link with the ID and
 * the link safety warning on a second line, or what is missing
 */
export function getAppLink(): string {
  const appUrl = (
    PropertiesService.getScriptProperties().getProperty(APP_URL_PROPERTY) ?? ""
  )
    .trim()
    .replace(/#.*$/, "");
  if (!appUrl) {
    const message =
      "Set the Script Property APP_URL to the web app's address (see the README), then try again.";
    tryAlert(message);
    return message;
  }
  const deployment = getDeploymentUrl();
  if (deployment.url === null) {
    tryAlert(deployment.problem);
    return deployment.problem;
  }
  const execUrl = deployment.url;
  const link = `${appUrl}#gas=${encodeURIComponent(execUrl)}`;
  const shortId = shortDeploymentId(execUrl);
  const idCheck = shortId
    ? `\n\nBudget script ID: ${shortId}. The app shows this ID in Settings and when you sign in; it must match.`
    : "";
  // A plain message box: an HTML dialog would need another Google permission
  tryAlert(
    `Copy this link and open it on each phone or computer to connect the Budget app to this sheet, then sign in with Google:\n\n${link}${idCheck}\n\n${APP_LINK_WARNING}`,
  );
  // The in-sheet menu writes this next to the item: the link, then what to check
  const idText = shortId ? `Budget script ID ${shortId}. ` : "";
  return `${link}
${idText}${APP_LINK_WARNING}`;
}

/** Menu "Sign out all devices": every web app session ends (bumps `AUTH_EPOCH`) */
export function signOutAllDevices(): string {
  revokeAllSessions();
  const now = new Date();
  const timeZone =
    SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
  const message = `Signed out all devices at ${Utilities.formatDate(now, timeZone, "yyyy-MM-dd")} ${Utilities.formatDate(now, timeZone, "HH:mm")}`;
  tryAlert(`${message}. Everyone has to sign in to the web app again.`);
  return message;
}
