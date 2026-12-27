/**
 * This sheet's web app URL (`/exec`), for "Get app link" and the sign-in check. A project can have
 * several deployments and `ScriptApp.getService().getUrl()` may name one the app does not use, so
 * it is never used: the URL is configured, built in by CI, or unknown.
 */

/** Script Property: the `/exec` URL; wins over the built-in deployment ID */
export const WEB_APP_URL_PROPERTY = "WEB_APP_URL";

/** The only shape the web app accepts */
const EXEC_URL_PATTERN =
  /^https:\/\/script\.google\.com\/macros\/s\/[A-Za-z0-9_-]+\/exec$/;

/**
 * Replaced by esbuild (scripts/build.ts `define`) with the build's `GAS_DEPLOYMENT_ID`. Unbuilt
 * (tests), it is a global that tests may set; `typeof` keeps an undefined one from throwing
 */
declare const __GAS_DEPLOYMENT_ID__: string | undefined;

function builtInDeploymentId(): string {
  return typeof __GAS_DEPLOYMENT_ID__ === "string" ? __GAS_DEPLOYMENT_ID__ : "";
}

export type DeploymentUrl =
  | { url: string; source: string }
  /** What the owner has to do */
  | { url: null; problem: string };

export function getDeploymentUrl(): DeploymentUrl {
  const configured =
    PropertiesService.getScriptProperties()
      .getProperty(WEB_APP_URL_PROPERTY)
      ?.trim() ?? "";
  if (configured)
    return EXEC_URL_PATTERN.test(configured)
      ? {
          url: configured,
          source: `from the Script Property ${WEB_APP_URL_PROPERTY}`,
        }
      : {
          url: null,
          problem: `The Script Property ${WEB_APP_URL_PROPERTY} is not an /exec URL. It must look like https://script.google.com/macros/s/<deployment-id>/exec (Deploy > Manage deployments > Web app URL).`,
        };
  const id = builtInDeploymentId();
  if (id)
    return {
      url: `https://script.google.com/macros/s/${id}/exec`,
      source: "built in by the deploy workflow",
    };
  return {
    url: null,
    problem: `This script does not know its web app URL. Set the Script Property ${WEB_APP_URL_PROPERTY} to the /exec URL of the deployment you use (Deploy > Manage deployments > Web app URL), then try again.`,
  };
}
