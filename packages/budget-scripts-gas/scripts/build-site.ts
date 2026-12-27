/**
 * Which budget site a GAS build serves (README "Release process"). The deploy workflow builds
 * with `BUDGET_SITE=prod` or `BUDGET_SITE=test`; `--site=prod|test` does the same without setting
 * an environment variable (any shell, including Windows). Nothing set builds an unset site, which
 * the script treats as prod. At runtime the Script Property `BUDGET_SITE` overrides this
 * (src/api/site.ts).
 */
export type BuildSite = "" | "prod" | "test";

export function resolveBuildSite(
  env: Record<string, string | undefined>,
  argv: readonly string[],
): BuildSite {
  const flag = argv.find((arg) => arg.startsWith("--site="));
  const [name, raw] =
    flag !== undefined
      ? ["--site", flag.slice("--site=".length)]
      : ["BUDGET_SITE", env.BUDGET_SITE ?? ""];
  const value = raw.trim();
  if (value === "" || value === "prod" || value === "test") return value;
  throw new Error(`${name} must be prod or test (got "${raw}")`);
}

/** The esbuild `define` that bakes the site into the bundle */
export function buildSiteDefine(site: BuildSite): Record<string, string> {
  return { __BUDGET_SITE__: JSON.stringify(site) };
}

/**
 * The web app deployment "Get app link" points to, from the optional `GAS_DEPLOYMENT_ID` (the deploy
 * workflow passes its secret). Never printed, not even in the error
 */
export function resolveBuildDeploymentId(
  env: Record<string, string | undefined>,
): string {
  const id = env.GAS_DEPLOYMENT_ID?.trim() ?? "";
  if (id === "" || /^[A-Za-z0-9_-]{20,200}$/.test(id)) return id;
  throw new Error(
    "GAS_DEPLOYMENT_ID must be a deployment ID (letters, digits, - and _), not a URL. Its value is not shown here.",
  );
}

/** The esbuild `define` that bakes the deployment ID into the bundle */
export function buildDeploymentIdDefine(id: string): Record<string, string> {
  return { __GAS_DEPLOYMENT_ID__: JSON.stringify(id) };
}
