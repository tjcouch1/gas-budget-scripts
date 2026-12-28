/**
 * Sheet menu actions for the web app's Google sign-in. From the menu bar (desktop) they show a
 * message box. From the in-sheet checkbox menu they only return a short text, which the menu writes
 * next to the item. In the script editor, the text is in the execution log.
 */
import { APP_LINK_WARNING, shortDeploymentId } from "@budget/shared";
import { getDeploymentUrl } from "./deployment";
import { APP_URL_PROPERTY } from "./google-auth";
import { revokeAllSessions } from "./sessions";

let alertsOn = true;

/**
 * Runs an in-sheet menu action without `tryAlert`'s message boxes. Its result goes in the cell, and a
 * message box pauses the script until someone closes it, so the cell would stay empty meanwhile.
 */
export function withoutAlerts<T>(action: () => T): T {
  alertsOn = false;
  try {
    return action();
  } finally {
    alertsOn = true;
  }
}

/** Logs the message, and shows it in a message box where there is one (the menu bar on desktop) */
export function tryAlert(message: string): void {
  Logger.log(message);
  if (!alertsOn) return;
  try {
    SpreadsheetApp.getUi().alert(message);
  } catch {
    // Expected in the script editor, on phones and in triggers: Google has no message box there
    Logger.log("(Shown only here: this run has no message box.)");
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
