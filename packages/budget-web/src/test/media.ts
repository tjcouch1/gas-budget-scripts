import { vi } from "vitest";

export const TOUCH_QUERY = "(hover: none) and (pointer: coarse)";

/**
 * jsdom has no matchMedia: stubs one where only the touch-device query can match. Returns a
 * function that changes the answer and tells subscribers. Undo with `vi.unstubAllGlobals()`.
 */
export function stubTouchDevice(touch = true): (next: boolean) => void {
  let current = touch;
  const listeners = new Set<() => void>();
  vi.stubGlobal("matchMedia", (query: string) => ({
    media: query,
    get matches() {
      return query === TOUCH_QUERY && current;
    },
    addEventListener: (_type: string, listener: () => void) =>
      listeners.add(listener),
    removeEventListener: (_type: string, listener: () => void) =>
      listeners.delete(listener),
  }));
  return (next) => {
    current = next;
    listeners.forEach((l) => l());
  };
}
