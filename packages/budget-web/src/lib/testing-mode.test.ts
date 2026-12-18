import { afterEach, describe, expect, it, vi } from "vitest";

import { getTestingMode, setTestingMode } from "./testing-mode.ts";

afterEach(() => {
  vi.restoreAllMocks();
  vi.unstubAllEnvs();
  vi.resetModules();
  localStorage.clear();
});

describe("testing mode preference", () => {
  it("defaults off and persists", () => {
    expect(getTestingMode()).toBe(false);
    setTestingMode(true);
    expect(localStorage.getItem("budget.testingMode")).toBe("1");
    expect(getTestingMode()).toBe(true);
    setTestingMode(false);
    expect(getTestingMode()).toBe(false);
  });

  it("does not throw when storage is unavailable", () => {
    vi.spyOn(Storage.prototype, "getItem").mockImplementation(() => {
      throw new Error("blocked");
    });
    vi.spyOn(Storage.prototype, "setItem").mockImplementation(() => {
      throw new Error("blocked");
    });
    expect(getTestingMode()).toBe(false);
    expect(() => setTestingMode(true)).not.toThrow();
  });
});

describe("testing mode on the test site", () => {
  it("defaults on, and an explicit off sticks", async () => {
    vi.stubEnv("VITE_SITE", "test");
    const m = await import("./testing-mode.ts");
    expect(m.TESTING_MODE_KEY).toBe("budget-test.testingMode");
    expect(m.getTestingMode()).toBe(true);
    m.setTestingMode(false);
    expect(localStorage.getItem("budget-test.testingMode")).toBe("0");
    expect(m.getTestingMode()).toBe(false);
    m.setTestingMode(true);
    expect(m.getTestingMode()).toBe(true);
  });

  it("ignores the prod site's setting", async () => {
    localStorage.setItem("budget.testingMode", "0");
    vi.stubEnv("VITE_SITE", "test");
    const m = await import("./testing-mode.ts");
    expect(m.getTestingMode()).toBe(true);
  });

  it("stays on when storage is unavailable", async () => {
    vi.stubEnv("VITE_SITE", "test");
    const m = await import("./testing-mode.ts");
    vi.spyOn(Storage.prototype, "getItem").mockImplementation(() => {
      throw new Error("blocked");
    });
    expect(m.getTestingMode()).toBe(true);
  });
});

describe("testing mode on prod", () => {
  it("still defaults off and an explicit off reads as off", async () => {
    const m = await import("./testing-mode.ts");
    expect(m.TESTING_MODE_KEY).toBe("budget.testingMode");
    expect(m.getTestingMode()).toBe(false);
    m.setTestingMode(true);
    m.setTestingMode(false);
    expect(m.getTestingMode()).toBe(false);
  });
});
