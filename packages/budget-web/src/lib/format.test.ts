import { describe, expect, it } from "vitest";
import { formatCost, formatFullDate } from "./format.ts";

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

describe("formatFullDate", () => {
  it("shows weekday, date and 12-hour time when the row has a time", () => {
    expect(formatFullDate("2026-12-09", "15:42")).toBe(
      "Wed, Dec 9, 2026, 3:42 PM",
    );
    expect(formatFullDate("2026-03-05", "00:07")).toBe(
      "Thu, Mar 5, 2026, 12:07 AM",
    );
  });
  it("says no time is recorded for a date-only value", () => {
    expect(formatFullDate("2026-12-09")).toBe(
      "Wed, Dec 9, 2026 (no time recorded)",
    );
  });
  it("leaves an unparsable date as it is", () => {
    expect(formatFullDate("soon", "15:42")).toBe("soon");
  });
});
