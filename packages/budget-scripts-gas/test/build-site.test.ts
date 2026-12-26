/** The GAS build's site (scripts/build-site.ts): `BUDGET_SITE` or `--site=` when building */
import { describe, expect, it } from "vitest";
import {
  buildDeploymentIdDefine,
  buildSiteDefine,
  resolveBuildDeploymentId,
  resolveBuildSite,
} from "../scripts/build-site";

describe("resolveBuildSite", () => {
  it("is empty (prod unless the Script Property says otherwise) with nothing set", () => {
    expect(resolveBuildSite({}, [])).toBe("");
    expect(resolveBuildSite({ BUDGET_SITE: " " }, [])).toBe("");
  });

  it("reads BUDGET_SITE from the environment", () => {
    expect(resolveBuildSite({ BUDGET_SITE: "test" }, [])).toBe("test");
    expect(resolveBuildSite({ BUDGET_SITE: " prod " }, [])).toBe("prod");
  });

  it("reads --site= (works the same on Windows shells), which wins over the environment", () => {
    expect(resolveBuildSite({}, ["--site=test"])).toBe("test");
    expect(resolveBuildSite({ BUDGET_SITE: "prod" }, ["--site=test"])).toBe(
      "test",
    );
  });

  it("fails the build on anything else, so a typo never deploys the wrong site", () => {
    expect(() => resolveBuildSite({ BUDGET_SITE: "Test" }, [])).toThrow(
      /BUDGET_SITE must be prod or test/,
    );
    expect(() => resolveBuildSite({}, ["--site=staging"])).toThrow(
      /must be prod or test/,
    );
  });

  it("becomes an esbuild define for __BUDGET_SITE__", () => {
    expect(buildSiteDefine("test")).toEqual({ __BUDGET_SITE__: '"test"' });
    expect(buildSiteDefine("")).toEqual({ __BUDGET_SITE__: '""' });
  });
});

describe("resolveBuildDeploymentId", () => {
  const ID = "AKfycbTEST_deployment-0123456789";

  it("is empty when unset and trims the value", () => {
    expect(resolveBuildDeploymentId({})).toBe("");
    expect(resolveBuildDeploymentId({ GAS_DEPLOYMENT_ID: " " })).toBe("");
    expect(resolveBuildDeploymentId({ GAS_DEPLOYMENT_ID: ` ${ID}\n` })).toBe(
      ID,
    );
  });

  it.each([
    `https://script.google.com/macros/s/${ID}/exec`,
    `${ID}"; evil()`,
    "short",
    "a".repeat(201),
  ])("fails on a bad shape without printing the value (%#)", (value) => {
    let message = "";
    try {
      resolveBuildDeploymentId({ GAS_DEPLOYMENT_ID: value });
    } catch (e) {
      message = String(e);
    }
    expect(message).toMatch(/GAS_DEPLOYMENT_ID must be a deployment ID/);
    expect(message).not.toContain(value);
    expect(message).not.toContain(ID);
  });

  it("becomes an esbuild define", () => {
    expect(buildDeploymentIdDefine(ID)).toEqual({
      __GAS_DEPLOYMENT_ID__: JSON.stringify(ID),
    });
  });
});
