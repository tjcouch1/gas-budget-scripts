/**
 * Which site this build is: the production site at the Pages root, or the test site under /test/.
 * Both are served from the same origin, so they share localStorage and IndexedDB; every storage
 * name goes through `storageName` so the test site never reads or writes prod's data.
 *
 * Chosen at build time with `VITE_SITE=prod|test` (see vite.config.ts and the deploy workflow).
 */
export type Site = "prod" | "test";

export function resolveSite(raw: string | undefined): Site {
  return raw === "test" ? "test" : "prod";
}

// import.meta.env is undefined when vite.config.ts loads this module (Node, not Vite).
export const SITE: Site = resolveSite(
  typeof import.meta.env === "undefined"
    ? undefined
    : (import.meta.env.VITE_SITE as string | undefined),
);

/**
 * The storage name (localStorage key or IndexedDB database name) for this site. Prod keeps today's
 * names unchanged so existing installs keep their data; the test site swaps the leading "budget"
 * for "budget-test" (`budget.x` -> `budget-test.x`, `budget-vault` -> `budget-test-vault`).
 */
export function storageName(name: string, site: Site = SITE): string {
  if (!/^budget[.-]/.test(name))
    throw new Error(`Storage name must start with "budget": ${name}`);
  return site === "test" ? name.replace(/^budget/, "budget-test") : name;
}
