/**
 * Sheet menu actions for the web app's Google sign-in. Both work from the menu bar (desktop, with
 * a dialog) and from the in-sheet checkbox menu (mobile, no UI): they return a short text that the
 * in-sheet menu writes next to the item.
 */
import { APP_LINK_WARNING, shortDeploymentId } from "@budget/shared";
import { APP_URL_PROPERTY } from "./google-auth";
import { revokeAllSessions } from "./sessions";

/** Script Property: the `/exec` URL, when `ScriptApp.getService().getUrl()` does not give it */
export const WEB_APP_URL_PROPERTY = "WEB_APP_URL";

const EXEC_URL_PATTERN = /^https:\/\/script\.google\.com\/.*\/exec$/;

function tryAlert(message: string): void {
  try {
    SpreadsheetApp.getUi().alert(message);
  } catch (e) {
    Logger.log(`No UI for the alert (in-sheet menu or trigger): ${e}`);
  }
}

const escapeHtml = (text: string) =>
  text
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");

function getDeploymentUrl(): string | null {
  const configured =
    PropertiesService.getScriptProperties()
      .getProperty(WEB_APP_URL_PROPERTY)
      ?.trim() ?? "";
  if (configured) return configured;
  let serviceUrl: string | null;
  try {
    serviceUrl = ScriptApp.getService().getUrl();
  } catch {
    serviceUrl = null;
  }
  return serviceUrl && EXEC_URL_PATTERN.test(serviceUrl) ? serviceUrl : null;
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
  const execUrl = getDeploymentUrl();
  if (!execUrl) {
    const message =
      "Could not find this sheet's web app URL. Deploy the web app, or set the Script Property WEB_APP_URL to its /exec URL.";
    tryAlert(message);
    return message;
  }
  const link = `${appUrl}#gas=${encodeURIComponent(execUrl)}`;
  const shortId = shortDeploymentId(execUrl);
  const safe = escapeHtml(link);
  const idHtml = shortId
    ? `<p>Budget script ID: <b>${escapeHtml(shortId)}</b>. The app shows this ID in Settings and when you sign in; it must match.</p>`
    : "";
  const html = `<div style="font-family:sans-serif;font-size:14px">
<p>Open this link on each phone or computer to connect the Budget app to this sheet, then sign in with Google:</p>
<p><a href="${safe}" target="_blank" rel="noopener">Open the Budget app</a></p>
<input readonly value="${safe}" style="width:100%" onclick="this.select()">
${idHtml}<p style="color:#b91c1c"><b>${escapeHtml(APP_LINK_WARNING)}</b></p>
</div>`;
  try {
    SpreadsheetApp.getUi().showModalDialog(
      HtmlService.createHtmlOutput(html).setWidth(460).setHeight(300),
      "Budget app link",
    );
  } catch (e) {
    Logger.log(`No UI for the app link dialog (in-sheet menu): ${e}`);
  }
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
