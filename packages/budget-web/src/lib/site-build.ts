/**
 * Build-time settings per site (used by vite.config.ts, never by the app). Prod lives at the Pages
 * root, the test site under /test/ on the same origin; they must install as two separate PWAs whose
 * service workers and storage never overlap (docs: README "Release process").
 */
import type { ManifestOptions } from "vite-plugin-pwa";
import { storageName, type Site } from "./site.ts";

const REPO_BASE = "/gas-budget-scripts/";

export interface SiteBuildConfig {
  base: string;
  manifest: Partial<ManifestOptions>;
  workbox: {
    cacheId?: string;
    cleanupOutdatedCaches?: boolean;
    navigateFallbackDenylist: RegExp[];
  };
  /** Adjusts index.html (title, theme color, icons) for the site. */
  transformHtml(html: string): string;
  define: Record<string, string>;
}

const escapeRegExp = (s: string) => s.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");

export function siteBuildConfig(options: {
  site: Site;
  command: "build" | "serve";
  /** Overrides the base path (the deploy workflow passes PAGES_BASE). */
  pagesBase?: string;
}): SiteBuildConfig {
  const { site, command } = options;
  const isTest = site === "test";
  const defaultBase =
    command === "serve" ? "/" : isTest ? `${REPO_BASE}test/` : REPO_BASE;
  const base = options.pagesBase || defaultBase;
  // The manifest id must stay equal to prod's old implicit id (its start_url) so installed apps
  // keep working; it is always the Pages path, also when the dev server serves from "/".
  const appPath = isTest ? `${REPO_BASE}test/` : REPO_BASE;
  const iconPrefix = isTest ? "icon-test-" : "icon-";
  const themeColor = isTest ? "#b45309" : "#0f766e";
  const navigateFallbackDenylist = [/licenses\.html$/];
  // Prod's scope (the Pages root) also covers /test/: never answer those navigations with prod's
  // index.html (the test site's own service worker has the longer scope once it is installed).
  if (!isTest)
    navigateFallbackDenylist.unshift(new RegExp(`^${escapeRegExp(base)}test/`));
  return {
    base,
    manifest: {
      id: appPath,
      name: isTest ? "Fast Budget (Test)" : "Fast Budget",
      short_name: isTest ? "Budget TEST" : "Budget",
      description: isTest
        ? "TEST SITE: fast categorizing and splitting for the test budget spreadsheet"
        : "Fast categorizing and splitting for the budget spreadsheet",
      start_url: ".",
      scope: ".",
      display: "standalone",
      background_color: "#f8fafc",
      theme_color: themeColor,
      icons: [
        { src: `${iconPrefix}192.png`, sizes: "192x192", type: "image/png" },
        { src: `${iconPrefix}512.png`, sizes: "512x512", type: "image/png" },
        {
          src: `${iconPrefix}512.png`,
          sizes: "512x512",
          type: "image/png",
          purpose: "maskable",
        },
      ],
    },
    workbox: {
      // Prod keeps Workbox's default cache names so existing installs keep their precache.
      cacheId: isTest ? storageName("budget-sw", "test") : undefined,
      // Workbox's cleanup deletes every "-precache-" cache whose name contains the worker's scope.
      // The test site's precache name contains prod's scope (/test/ is under it), so prod must not
      // run it. Prod's own precache name never changes (Workbox 7), so there is nothing to clean.
      cleanupOutdatedCaches: isTest,
      navigateFallbackDenylist,
    },
    transformHtml: (html) =>
      isTest
        ? html
            .replace(
              "<title>Fast Budget</title>",
              "<title>Fast Budget (Test)</title>",
            )
            .replace(
              /(<meta name="theme-color" content=")[^"]*(")/,
              `$1${themeColor}$2`,
            )
            .replace('href="./icon.svg"', 'href="./icon-test.svg"')
            .replace('href="./icon-192.png"', 'href="./icon-test-192.png"')
        : html,
    define: { "import.meta.env.VITE_SITE": JSON.stringify(site) },
  };
}
