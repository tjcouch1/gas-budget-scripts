import { describe, expect, it } from "vitest";
import { siteBuildConfig } from "./site-build.ts";

const denies = (patterns: RegExp[] | undefined, url: string) =>
  (patterns ?? []).some((p) => p.test(url));

describe("siteBuildConfig", () => {
  const prod = siteBuildConfig({ site: "prod", command: "build" });
  const test = siteBuildConfig({ site: "test", command: "build" });

  it("serves prod at the Pages root and the test site under /test/", () => {
    expect(prod.base).toBe("/gas-budget-scripts/");
    expect(test.base).toBe("/gas-budget-scripts/test/");
    expect(siteBuildConfig({ site: "prod", command: "serve" }).base).toBe("/");
    expect(
      siteBuildConfig({ site: "test", command: "build", pagesBase: "/x/" })
        .base,
    ).toBe("/x/");
  });

  it("keeps the prod manifest as it was, with an explicit id equal to the old start_url", () => {
    expect(prod.manifest).toMatchObject({
      id: "/gas-budget-scripts/",
      name: "Fast Budget",
      short_name: "Budget",
      start_url: ".",
      scope: ".",
      theme_color: "#0f766e",
    });
    expect(prod.manifest.icons?.map((i) => i.src)).toEqual([
      "icon-192.png",
      "icon-512.png",
      "icon-512.png",
    ]);
  });

  it("makes the test site a separate installable app", () => {
    expect(test.manifest.id).toBe("/gas-budget-scripts/test/");
    expect(test.manifest.name).toBe("Fast Budget (Test)");
    expect(test.manifest.short_name).toBe("Budget TEST");
    expect(test.manifest.start_url).toBe(".");
    expect(test.manifest.scope).toBe(".");
    expect(test.manifest.theme_color).not.toBe(prod.manifest.theme_color);
    for (const icon of test.manifest.icons ?? [])
      expect(icon.src).toMatch(/^icon-test-/);
    for (const key of ["id", "name", "short_name"] as const)
      expect(test.manifest[key]).not.toBe(prod.manifest[key]);
  });

  it("gives the test service worker its own cache names and keeps prod's", () => {
    expect(prod.workbox.cacheId).toBeUndefined();
    expect(test.workbox.cacheId).toBe("budget-test-sw");
  });

  it("prod's service worker never deletes the test site's precache", () => {
    // Workbox 7 (workbox-precaching deleteOutdatedCaches), run on activate unless
    // cleanupOutdatedCaches is false (vite-plugin-pwa turns it on by default): it deletes every
    // cache whose name contains "-precache-" and the worker's scope, except its own precache.
    const origin = "https://example.github.io";
    const precacheName = (cacheId: string | undefined, scope: string) =>
      `${cacheId ?? "workbox"}-precache-v2-${scope}`;
    const deletedOnActivate = (
      config: ReturnType<typeof siteBuildConfig>,
      scope: string,
      caches: string[],
    ) =>
      (config.workbox as { cleanupOutdatedCaches?: boolean })
        .cleanupOutdatedCaches === false
        ? []
        : caches.filter(
            (name) =>
              name.includes("-precache-") &&
              name.includes(scope) &&
              name !== precacheName(config.workbox.cacheId, scope),
          );
    const prodScope = `${origin}${prod.base}`;
    const testScope = `${origin}${test.base}`;
    const caches = [
      precacheName(prod.workbox.cacheId, prodScope),
      precacheName(test.workbox.cacheId, testScope),
    ];
    expect(deletedOnActivate(prod, prodScope, caches)).toEqual([]);
    expect(deletedOnActivate(test, testScope, caches)).toEqual([]);
  });

  it("stops prod's service worker from answering navigations under /test/", () => {
    const deny = prod.workbox.navigateFallbackDenylist;
    expect(denies(deny, "/gas-budget-scripts/test/")).toBe(true);
    expect(denies(deny, "/gas-budget-scripts/test/index.html")).toBe(true);
    expect(denies(deny, "/gas-budget-scripts/licenses.html")).toBe(true);
    expect(denies(deny, "/gas-budget-scripts/")).toBe(false);
    expect(denies(deny, "/gas-budget-scripts/testing")).toBe(false);
    const testDeny = test.workbox.navigateFallbackDenylist;
    expect(denies(testDeny, "/gas-budget-scripts/test/")).toBe(false);
    expect(denies(testDeny, "/gas-budget-scripts/test/licenses.html")).toBe(
      true,
    );
  });

  it("labels the test site's page title, theme color and icons", () => {
    const html = `<meta name="theme-color" content="#0f766e" />
<link rel="icon" type="image/svg+xml" href="./icon.svg" />
<link rel="apple-touch-icon" href="./icon-192.png" />
<title>Fast Budget</title>`;
    expect(prod.transformHtml(html)).toBe(html);
    const out = test.transformHtml(html);
    expect(out).toContain("<title>Fast Budget (Test)</title>");
    expect(out).toContain(`content="${test.manifest.theme_color}"`);
    expect(out).toContain('href="./icon-test.svg"');
    expect(out).toContain('href="./icon-test-192.png"');
  });

  it("defines the site for the app code", () => {
    expect(prod.define).toEqual({
      "import.meta.env.VITE_SITE": JSON.stringify("prod"),
    });
    expect(test.define).toEqual({
      "import.meta.env.VITE_SITE": JSON.stringify("test"),
    });
  });
});
