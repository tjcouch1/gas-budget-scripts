import { describe, expect, it } from "vitest";
import { buildFeedbackUrl, FEEDBACK_ISSUES_URL } from "./feedback.ts";

describe("buildFeedbackUrl", () => {
  const url = new URL(
    buildFeedbackUrl({
      version: "1.2.3",
      mode: "production",
      userAgent: "TestAgent/1.0",
    }),
  );

  it("opens a new issue on the project's GitHub issues", () => {
    expect(`${url.origin}${url.pathname}`).toBe(FEEDBACK_ISSUES_URL);
    expect(FEEDBACK_ISSUES_URL).toBe(
      "https://github.com/tjcouch1/gas-budget-scripts/issues/new",
    );
  });
  it("prefills a title and a body with the version and user agent", () => {
    expect(url.searchParams.get("title")).toBeTruthy();
    const body = url.searchParams.get("body")!;
    expect(body).toContain("1.2.3");
    expect(body).toContain("production");
    expect(body).toContain("TestAgent/1.0");
  });
  it("carries nothing but the template and the app/browser info", () => {
    const all = decodeURIComponent(url.search);
    expect(all).not.toMatch(/script\.google\.com|apiKey|@/);
  });
});
