import "@testing-library/jest-dom/vitest";
import "fake-indexeddb/auto";
import { webcrypto } from "node:crypto";
import { afterEach, beforeEach } from "vitest";
import { cleanup } from "@testing-library/react";

// jsdom may not expose SubtleCrypto; Node's WebCrypto is spec-compatible.
if (!globalThis.crypto?.subtle) {
  Object.defineProperty(globalThis, "crypto", {
    value: webcrypto,
    configurable: true,
  });
}

// Preferences (filter, chips, ...) persist in localStorage: start every test clean.
beforeEach(() => localStorage.clear());
afterEach(() => cleanup());
