import { readdirSync, readFileSync, statSync } from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { afterEach, describe, expect, it, vi } from "vitest";

afterEach(() => {
  vi.unstubAllEnvs();
  vi.resetModules();
  vi.restoreAllMocks();
});

/** Every storage name the app uses, for the site the modules were loaded for. */
async function allStorageNames(): Promise<string[]> {
  const prefs = await import("./preferences.ts");
  const testing = await import("./testing-mode.ts");
  const services = await import("../services.ts");
  return [
    prefs.ENVELOPE_EXPANDED_KEY,
    prefs.DETAILS_OPEN_KEY,
    prefs.PAID_WITH_EXPANDED_KEY,
    prefs.RECENT_ENVELOPES_KEY,
    prefs.RECENT_ENVELOPES_BY_NAME_KEY,
    prefs.INLINE_ENVELOPE_CHIPS_KEY,
    prefs.EXPENSES_FILTER_KEY,
    prefs.ENVELOPE_CHIP_VALUES_KEY,
    testing.TESTING_MODE_KEY,
    services.VAULT_DB_NAME,
    services.CACHE_DB_NAME,
  ];
}

/** Today's names: existing installs keep their data, so these must never change. */
const PROD_NAMES = [
  "budget.envelopeExpanded",
  "budget.detailsOpen",
  "budget.paidWithExpanded",
  "budget.recentEnvelopes",
  "budget.recentEnvelopesByName",
  "budget.inlineEnvelopeChips",
  "budget.expensesFilter",
  "budget.envelopeChipValues",
  "budget.testingMode",
  "budget-vault",
  "budget-cache",
];

describe("site", () => {
  it("is prod unless the build says test", async () => {
    const { resolveSite } = await import("./site.ts");
    expect(resolveSite(undefined)).toBe("prod");
    expect(resolveSite("")).toBe("prod");
    expect(resolveSite("prod")).toBe("prod");
    expect(resolveSite("bogus")).toBe("prod");
    expect(resolveSite("test")).toBe("test");
  });

  it("reads VITE_SITE", async () => {
    vi.stubEnv("VITE_SITE", "test");
    expect((await import("./site.ts")).SITE).toBe("test");
    vi.unstubAllEnvs();
    vi.resetModules();
    expect((await import("./site.ts")).SITE).toBe("prod");
  });

  it("keeps prod storage names unchanged and namespaces the test site", async () => {
    const { storageName } = await import("./site.ts");
    expect(storageName("budget-vault", "prod")).toBe("budget-vault");
    expect(storageName("budget.testingMode", "prod")).toBe(
      "budget.testingMode",
    );
    expect(storageName("budget-vault", "test")).toBe("budget-test-vault");
    expect(storageName("budget.testingMode", "test")).toBe(
      "budget-test.testingMode",
    );
    expect(() => storageName("other", "test")).toThrow();
  });
});

describe("storage names per site", () => {
  it("prod uses exactly today's names", async () => {
    expect(await allStorageNames()).toEqual(PROD_NAMES);
  });

  it("the test site shares no name with prod", async () => {
    vi.stubEnv("VITE_SITE", "test");
    const names = await allStorageNames();
    expect(names).toHaveLength(PROD_NAMES.length);
    expect(new Set(names).size).toBe(names.length);
    for (const name of names) {
      expect(PROD_NAMES).not.toContain(name);
      expect(name).toMatch(/^budget-test[.-]/);
    }
  });

  it("the test site writes its preferences only under its own keys", async () => {
    vi.stubEnv("VITE_SITE", "test");
    const prefs = await import("./preferences.ts");
    const testing = await import("./testing-mode.ts");
    prefs.setEnvelopeExpanded(true);
    prefs.setDetailsOpen(true);
    prefs.setPaidWithExpanded(true);
    prefs.recordRecentEnvelope("Gas", "Shop");
    prefs.setInlineEnvelopeChips(false);
    prefs.setExpensesFilterSettings({ search: "x" });
    prefs.setEnvelopeChipValues("both");
    testing.setTestingMode(false);
    const keys = Object.keys(localStorage);
    expect(keys.length).toBeGreaterThan(0);
    for (const key of keys) expect(key).toMatch(/^budget-test\./);
  });

  it("the test site opens its own IndexedDB databases", async () => {
    vi.stubEnv("VITE_SITE", "test");
    const { createServices } = await import("../services.ts");
    const services = createServices();
    await services.vault.hasCredentials();
    await services.clearLocalData();
    const names = (await indexedDB.databases()).map((d) => d.name);
    expect(names).toContain("budget-test-vault");
    expect(names).toContain("budget-test-cache");
    expect(names).not.toContain("budget-vault");
    expect(names).not.toContain("budget-cache");
  });
});

describe("no storage access outside the namespaced modules", () => {
  const srcDir = path.dirname(path.dirname(fileURLToPath(import.meta.url)));
  const files = (dir: string): string[] =>
    readdirSync(dir).flatMap((f) => {
      const p = path.join(dir, f);
      if (statSync(p).isDirectory()) return f === "test" ? [] : files(p);
      return /\.tsx?$/.test(f) && !/\.test\.tsx?$/.test(f) ? [p] : [];
    });
  const rel = (p: string) => path.relative(srcDir, p).replaceAll("\\", "/");

  it("only preferences, testing mode, services and the kv store touch storage", () => {
    const allowed = new Set([
      "lib/site.ts",
      "lib/preferences.ts",
      "lib/testing-mode.ts",
      "services.ts",
      "crypto/kv-store.ts",
    ]);
    const offenders = files(srcDir)
      .filter((p) =>
        /\b(localStorage|sessionStorage|indexedDB)\b|new IdbKeyValueStore\(|openDB\(/.test(
          readFileSync(p, "utf8"),
        ),
      )
      .map(rel)
      .filter((f) => !allowed.has(f));
    expect(offenders).toEqual([]);
  });

  it("every storage name literal goes through storageName", () => {
    const bad: string[] = [];
    for (const p of files(srcDir)) {
      if (rel(p) === "lib/site.ts") continue;
      const lines = readFileSync(p, "utf8").split("\n");
      lines.forEach((line, i) => {
        const wrapped = `${lines[i - 1] ?? ""}${line}`;
        if (
          /["'`]budget[.-]\w/.test(line) &&
          !/storageName\(\s*["'`]budget[.-]\w/.test(wrapped)
        )
          bad.push(`${rel(p)}:${i + 1}`);
      });
    }
    expect(bad).toEqual([]);
  });
});
