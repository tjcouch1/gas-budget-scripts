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
