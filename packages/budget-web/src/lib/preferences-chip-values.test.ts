import { beforeEach, describe, expect, it, vi } from "vitest";
import { act, renderHook } from "@testing-library/react";
import {
  ENVELOPE_CHIP_VALUES_KEY,
  getEnvelopeChipValues,
  setEnvelopeChipValues,
  useEnvelopeChipValues,
} from "./preferences.ts";

describe("envelope chip values preference", () => {
  beforeEach(() => localStorage.clear());

  it("defaults to the cumulative remaining value and round-trips", () => {
    expect(getEnvelopeChipValues()).toBe("cumulative");
    setEnvelopeChipValues("remaining");
    expect(localStorage.getItem(ENVELOPE_CHIP_VALUES_KEY)).toBe("remaining");
    expect(getEnvelopeChipValues()).toBe("remaining");
    setEnvelopeChipValues("both");
    expect(getEnvelopeChipValues()).toBe("both");
  });

  it("ignores an unknown stored value and unavailable storage", () => {
    localStorage.setItem(ENVELOPE_CHIP_VALUES_KEY, "bogus");
    expect(getEnvelopeChipValues()).toBe("cumulative");
    vi.spyOn(Storage.prototype, "getItem").mockImplementation(() => {
      throw new Error("blocked");
    });
    vi.spyOn(Storage.prototype, "setItem").mockImplementation(() => {
      throw new Error("blocked");
    });
    expect(getEnvelopeChipValues()).toBe("cumulative");
    expect(() => setEnvelopeChipValues("both")).not.toThrow();
    vi.restoreAllMocks();
  });

  it("updates every hook user when it changes", () => {
    const { result } = renderHook(() => useEnvelopeChipValues());
    expect(result.current[0]).toBe("cumulative");
    act(() => result.current[1]("both"));
    expect(result.current[0]).toBe("both");
  });
});
