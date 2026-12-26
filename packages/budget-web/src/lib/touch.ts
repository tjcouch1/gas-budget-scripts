import { useSyncExternalStore } from "react";

/** A device whose main input is a finger: the only kind with an on-screen keyboard to switch. */
const TOUCH_QUERY = "(hover: none) and (pointer: coarse)";

const query = () => window.matchMedia?.(TOUCH_QUERY);

function subscribe(listener: () => void): () => void {
  const media = query();
  media?.addEventListener("change", listener);
  return () => media?.removeEventListener("change", listener);
}

/** False when matchMedia is unavailable. Follows changes (e.g. a tablet getting a mouse). */
export function useTouchDevice(): boolean {
  return useSyncExternalStore(subscribe, () => query()?.matches ?? false);
}
