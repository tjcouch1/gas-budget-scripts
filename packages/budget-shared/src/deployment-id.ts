/**
 * Short identifiers for an Apps Script web app deployment, shown by the sheet's "Get app link" and
 * by the web app (Settings, sign-in, the sign-in hand-off page), so a person can check that an app
 * link points at their own budget script. Regex only: Apps Script has no `URL` global.
 */

/** How many trailing characters of the deployment ID are shown */
export const SHORT_DEPLOYMENT_ID_LENGTH = 6;

/** The link safety warning, the same in the sheet and in the app */
export const APP_LINK_WARNING =
  "Only use the sign-in link from your own budget sheet. A bad link could let someone act on your behalf.";

const EXEC_URL =
  /^[a-z]+:\/\/([^/?#]+)(\/[^?#]*?)\/s\/([A-Za-z0-9_-]+)\/exec\/?$/;

/** The deployment ID of a web app URL (`…/macros/s/<id>/exec`), or null */
export function deploymentIdOf(url: string): string | null {
  return EXEC_URL.exec(url.trim())?.[3] ?? null;
}

/** `…` + the last 6 characters of the deployment ID (e.g. `…abc123`), or null */
export function shortDeploymentId(url: string): string | null {
  const id = deploymentIdOf(url);
  return id === null ? null : `…${id.slice(-SHORT_DEPLOYMENT_ID_LENGTH)}`;
}

/** Host and path of the target with the ID shortened, e.g. `script.google.com/macros/s/…abc123/exec` */
export function describeExecTarget(url: string): string {
  const trimmed = url.trim();
  const match = EXEC_URL.exec(trimmed);
  if (match)
    return `${match[1]}${match[2]}/s/${shortDeploymentId(trimmed)}/exec`;
  return trimmed.replace(/^[a-z]+:\/\//, "").replace(/[?#].*$/, "");
}
