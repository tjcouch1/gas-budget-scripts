/**
 * Site guard: the real budget sheet and the test budget sheet each serve only their own web site.
 * The Script Property `BUDGET_SITE` (`prod` or `test`; unset means prod) says which sheet this is;
 * requests carry `site` (omitted means prod). A mismatch is refused before any handler runs, so a
 * test-site build can never read or write the real sheet, and the prod site never the test sheet.
 */
import type { BudgetSite } from "@budget/shared";
import { ApiError } from "./api-error";

/** Script Property naming which site this sheet serves */
export const BUDGET_SITE_PROPERTY = "BUDGET_SITE";

/** This sheet's site: `test` only when the Script Property says so exactly */
export function getSheetSite(): BudgetSite {
  const value =
    PropertiesService.getScriptProperties().getProperty(BUDGET_SITE_PROPERTY);
  return value?.trim() === "test" ? "test" : "prod";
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
