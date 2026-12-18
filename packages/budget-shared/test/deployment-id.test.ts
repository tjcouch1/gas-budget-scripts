import { describe, expect, it } from "vitest";
import {
  APP_LINK_WARNING,
  deploymentIdOf,
  describeExecTarget,
  shortDeploymentId,
} from "../src/deployment-id.ts";

const URL_A = "https://script.google.com/macros/s/AKfycbxDEPLOYMENTabc123/exec";

describe("deployment identifiers", () => {
  it("reads the deployment ID from a web app URL", () => {
    expect(deploymentIdOf(URL_A)).toBe("AKfycbxDEPLOYMENTabc123");
    expect(deploymentIdOf(` ${URL_A}/ `)).toBe("AKfycbxDEPLOYMENTabc123");
    expect(deploymentIdOf("http://127.0.0.1:8788/macros/s/demo/exec")).toBe(
      "demo",
    );
    expect(deploymentIdOf("https://example.com/")).toBeNull();
    expect(deploymentIdOf("not a url")).toBeNull();
  });

  it("shortens it to its last 6 characters, shown as …abc123", () => {
    expect(shortDeploymentId(URL_A)).toBe("…abc123");
    // Shorter IDs are shown whole
    expect(shortDeploymentId("http://127.0.0.1:8788/macros/s/demo/exec")).toBe(
      "…demo",
    );
    expect(shortDeploymentId("https://example.com/")).toBeNull();
  });

  it("describes the target as host + path with the ID suffix", () => {
    expect(describeExecTarget(URL_A)).toBe(
      "script.google.com/macros/s/…abc123/exec",
    );
    expect(describeExecTarget("https://example.com/x")).toBe("example.com/x");
  });

  it("has one link safety warning for the app and the sheet", () => {
    expect(APP_LINK_WARNING).toBe(
      "Only use the sign-in link from your own budget sheet. A bad link could let someone act on your behalf.",
    );
  });
});
