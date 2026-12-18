import { useSyncExternalStore } from "react";
import { SITE, storageName } from "./site.ts";

/**
 * Per-device preference (not a secret): import receipts without marking them in Gmail.
 * Defaults off on prod and on on the test site; an explicit choice is stored ("1"/"0").
 */
export const TESTING_MODE_KEY = storageName("budget.testingMode");
const DEFAULT_TESTING_MODE = SITE === "test";

const listeners = new Set<() => void>();

export function getTestingMode(): boolean {
  try {
    const stored = localStorage.getItem(TESTING_MODE_KEY);
    return stored === null ? DEFAULT_TESTING_MODE : stored === "1";
  } catch {
    return DEFAULT_TESTING_MODE;
  }
}

export function setTestingMode(on: boolean): void {
  try {
    localStorage.setItem(TESTING_MODE_KEY, on ? "1" : "0");
  } catch {
    // storage unavailable: the preference just does not persist
  }
  listeners.forEach((l) => l());
}

function subscribe(listener: () => void): () => void {
  listeners.add(listener);
  window.addEventListener("storage", listener);
  return () => {
    listeners.delete(listener);
    window.removeEventListener("storage", listener);
  };
}

export function useTestingMode(): [boolean, (on: boolean) => void] {
  return [useSyncExternalStore(subscribe, getTestingMode), setTestingMode];
}
