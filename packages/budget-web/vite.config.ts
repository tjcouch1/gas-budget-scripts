import { defineConfig } from "vite";
import react from "@vitejs/plugin-react";
import tailwindcss from "@tailwindcss/vite";
import { VitePWA } from "vite-plugin-pwa";
import pkg from "./package.json" with { type: "json" };
import { resolveSite } from "./src/lib/site.ts";
import { siteBuildConfig } from "./src/lib/site-build.ts";

// Two sites share the GitHub Pages origin: prod at /gas-budget-scripts/ and the test site at
// /gas-budget-scripts/test/. VITE_SITE=prod|test picks the site (manifest, service worker caches,
// storage names); PAGES_BASE overrides the base path. The dev server (used by the local demo and
// the e2e tests) serves from the root.
export default defineConfig(({ command }) => {
  const site = siteBuildConfig({
    site: resolveSite(process.env.VITE_SITE),
    command,
    pagesBase: process.env.PAGES_BASE,
  });
  return {
    base: site.base,
    define: {
      __APP_VERSION__: JSON.stringify(pkg.version),
      ...site.define,
    },
    plugins: [
      react(),
      tailwindcss(),
      {
        name: "budget-site-html",
        transformIndexHtml: (html: string) => site.transformHtml(html),
      },
      VitePWA({
        registerType: "prompt",
        includeAssets: ["icon.svg", "icon-test.svg"],
        manifest: site.manifest,
        workbox: {
          // Precache the app shell only. Never cache Apps Script responses.
          globPatterns: ["**/*.{js,css,html,svg,png,webmanifest}"],
          globIgnores: ["licenses.html"],
          ...site.workbox,
          runtimeCaching: [],
        },
      }),
    ],
  };
});
