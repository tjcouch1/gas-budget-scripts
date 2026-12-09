import { describe, expect, it } from "vitest";
import { formatCost } from "./format.ts";

describe("formatCost", () => {
  it("formats a numeric cost as currency whatever the sheet's display text is", () => {
    expect(formatCost({ cost: 23, costDisplay: "23" })).toBe("$23.00");
    expect(formatCost({ cost: -6.5, costDisplay: "(6.5)" })).toBe("-$6.50");
    expect(formatCost({ cost: 1234.5, costDisplay: "" })).toBe("$1,234.50");
  });

  it("falls back to the display text when the cost is not a number", () => {
    expect(formatCost({ cost: null, costDisplay: "#REF!" })).toBe("#REF!");
    expect(formatCost({ cost: null, costDisplay: "" })).toBe("");
  });
});
