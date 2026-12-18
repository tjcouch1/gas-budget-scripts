/**
 * Site guard: the real budget sheet and the test budget sheet each serve only their own web site.
 * This sheet's site is the Script Property `BUDGET_SITE` (`prod` or `test`) when it is set, else
 * the site the bundle was built for (`BUDGET_SITE` when building, scripts/build-site.ts; the
 * deploy workflow sets it per environment), else prod. Requests carry `site` (omitted means prod).
 * A mismatch is refused before any handler runs, so a test-site build can never read or write the
 * real sheet, and the prod site never the test sheet.
 */
import type { BudgetSite } from "@budget/shared";
import { ApiError } from "./api-error";

/** Script Property naming which site this sheet serves (overrides the build-time site) */
export const BUDGET_SITE_PROPERTY = "BUDGET_SITE";

/**
 * Replaced by esbuild (scripts/build.ts `define`). Unbuilt (tests), it is a global that tests may
 * set; `typeof` keeps an undefined one from throwing
 */
declare const __BUDGET_SITE__: string | undefined;

function buildTimeSite(): string {
  return typeof __BUDGET_SITE__ === "string" ? __BUDGET_SITE__ : "";
}

/** This sheet's site: the Script Property if set, else the build-time site; `test` only exactly */
export function getSheetSite(): BudgetSite {
  const property =
    PropertiesService.getScriptProperties()
      .getProperty(BUDGET_SITE_PROPERTY)
      ?.trim() ?? "";
  const value = property !== "" ? property : buildTimeSite().trim();
  return value === "test" ? "test" : "prod";
}

/** Throws `wrong_site` when the request's site is not this sheet's site */
export function assertRequestSite(site: unknown): void {
  if (site !== undefined && site !== "prod" && site !== "test")
    throw new ApiError("bad_request", "site must be prod or test");
  const requestSite: BudgetSite = site ?? "prod";
  const sheetSite = getSheetSite();
  if (requestSite === sheetSite) return;
  throw new ApiError(
    "wrong_site",
    requestSite === "test"
      ? "This is the test site, but this web app URL belongs to the real budget sheet. Use the test sheet's web app URL (its Script Property BUDGET_SITE must be test)."
      : "This web app URL belongs to the test budget sheet (Script Property BUDGET_SITE is test). Use the real sheet's web app URL here, or open the test site.",
  );
}
