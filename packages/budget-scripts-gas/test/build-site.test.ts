/** The GAS build's site (scripts/build-site.ts): `BUDGET_SITE` or `--site=` when building */
import { describe, expect, it } from "vitest";
import { buildSiteDefine, resolveBuildSite } from "../scripts/build-site";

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
