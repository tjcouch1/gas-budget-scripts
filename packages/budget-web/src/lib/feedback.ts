/** The project's issue tracker. The link only prefills a template; nothing from the user's data. */
export const FEEDBACK_ISSUES_URL =
  "https://github.com/tjcouch1/gas-budget-scripts/issues/new";

declare const __APP_VERSION__: string | undefined;

export interface FeedbackInfo {
  version: string;
  mode: string;
  userAgent: string;
}

/** Build info of this app and browser. Never credentials, URLs, sheet data or emails. */
export function currentFeedbackInfo(): FeedbackInfo {
  return {
    version: typeof __APP_VERSION__ === "string" ? __APP_VERSION__ : "unknown",
    mode: import.meta.env.MODE,
    userAgent:
      typeof navigator === "undefined" ? "unknown" : navigator.userAgent,
  };
}

export function buildFeedbackUrl(
  info: FeedbackInfo = currentFeedbackInfo(),
): string {
  const body = [
    "**What happened or what would you like?**",
    "",
    "",
    "**Steps to reproduce (if a bug)**",
    "",
    "",
    "---",
    `App version: ${info.version} (${info.mode})`,
    `User agent: ${info.userAgent}`,
    "",
    "_Please do not paste your web app URL, API key or sheet data._",
  ].join("\n");
  const params = new URLSearchParams({ title: "Feedback: ", body });
  return `${FEEDBACK_ISSUES_URL}?${params.toString()}`;
}
