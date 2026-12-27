import * as fs from "node:fs";
import * as os from "node:os";
import * as path from "node:path";
import { afterEach, beforeEach, describe, expect, it } from "vitest";

const load = () => import("../scripts/deploy-version-plan.ts");

let dir: string;
beforeEach(() => {
  dir = fs.mkdtempSync(path.join(os.tmpdir(), "dist-hash-"));
});
afterEach(() => {
  fs.rmSync(dir, { recursive: true, force: true });
});

function writeDist(files: Record<string, string>): string {
  const root = fs.mkdtempSync(path.join(dir, "d-"));
  for (const [name, text] of Object.entries(files)) {
    const file = path.join(root, name);
    fs.mkdirSync(path.dirname(file), { recursive: true });
    fs.writeFileSync(file, text);
  }
  return root;
}

const DIST = { "index.js": "var a = 1;\n", "appsscript.json": "{}\n" };

describe("hashDist", () => {
  const hash = async (files: Record<string, string>) =>
    (await load()).hashDist(writeDist(files));

  it("is a SHA-256, the same whatever the newline style or write order", async () => {
    const first = await hash(DIST);
    expect(first).toMatch(/^[0-9a-f]{64}$/);
    expect(
      await hash({ "appsscript.json": "{}\r\n", "index.js": "var a = 1;\r\n" }),
    ).toBe(first);
  });

  it("changes with a file's content, name, or the set of files", async () => {
    const hashes = [
      await hash(DIST),
      await hash({ ...DIST, "index.js": "var a = 2;\n" }),
      await hash({ ...DIST, "appsscript.json": '{"a":1}\n' }),
      await hash({ ...DIST, "lib/extra.js": "" }),
      await hash({ ...DIST, "lib/other.js": "" }),
    ];
    expect(new Set(hashes).size).toBe(hashes.length);
  });

  it("does not let content move from one file to the next", async () => {
    expect(await hash({ ...DIST, "a.js": "x", "b.js": "y" })).not.toBe(
      await hash({ ...DIST, "a.js": 'x"],["b.js","y' }),
    );
  });

  it("refuses a dist without index.js or appsscript.json", async () => {
    await expect(hash({ "index.js": "" })).rejects.toThrow("appsscript.json");
    await expect(hash({ "appsscript.json": "" })).rejects.toThrow("index.js");
  });
});

const HASH = "0123456789abcdef".repeat(4);
const OTHER = "fedcba9876543210".repeat(4);
const ID = "AKfycbDUMMY_deployment_id_000000000000";

const deployments = (versionNumber?: number, description = "") => [
  { deploymentId: "HEAD_dummy" },
  { deploymentId: ID, versionNumber, description },
];

describe("describeVersion", () => {
  it("records the commit and at least 16 hex characters of the hash", async () => {
    const { describeVersion } = await load();
    expect(describeVersion("abcdef0123456", HASH)).toBe(
      "ci abcdef0 dist:0123456789abcdef",
    );
  });
});

describe("unchangedVersion", () => {
  const run = async (list: unknown[], versions: unknown[]) =>
    (await load()).unchangedVersion({
      hash: HASH,
      deploymentId: ID,
      deployments: list,
      versions,
    });
  const version = (versionNumber: number, description?: string) => ({
    versionNumber,
    description,
  });
  const recorded = "ci abcdef0 dist:0123456789abcdef";

  it("is the deployed version when that version's description has this hash", async () => {
    expect(await run(deployments(7), [version(6), version(7, recorded)])).toBe(
      7,
    );
  });

  it("reads the version's description, not the deployment's (stale after a rollback)", async () => {
    expect(
      await run(deployments(6, recorded), [
        version(6, `ci abcdef0 dist:${OTHER.slice(0, 16)}`),
        version(7, recorded),
      ]),
    ).toBeUndefined();
  });

  it.each([
    ["another hash", [version(7, `ci a dist:${OTHER.slice(0, 16)}`)]],
    ["no hash (before this check)", [version(7, "ci abcdef0")]],
    ["no description", [version(7)]],
    ["too short a hash", [version(7, "ci a dist:0123456789abcde")]],
    ["a hash that is not hex", [version(7, "dist:0123456789abcdefzz")]],
    ["two hashes", [version(7, `${recorded} dist:0123456789abcdef`)]],
    ["no such version", [version(6, recorded)]],
    ["the version twice", [version(7, recorded), version(7, recorded)]],
    ["junk entries", [null, "x"]],
  ])("is undefined (deploy) with %s", async (_case, versions) => {
    expect(await run(deployments(7), versions)).toBeUndefined();
  });

  it.each([
    ["no such deployment", [{ deploymentId: "x", versionNumber: 7 }]],
    ["a deployment on HEAD", deployments(undefined)],
    ["the deployment twice", [...deployments(7), ...deployments(7)]],
    ["junk entries", [null, 3]],
  ])("is undefined (deploy) with %s", async (_case, list) => {
    expect(await run(list, [version(7, recorded)])).toBeUndefined();
  });
});

describe("deployIfChanged", () => {
  const SCRIPT = "1dummyScriptId_000000000000000000000000";

  /** A stateful stand-in for the clasp commands the deploy uses */
  function fakeScript(versions: string[] = ["ci 0000000"]) {
    const state = {
      versions: [...versions],
      deployed: versions.length,
      calls: [] as string[],
    };
    const clasp = (args: string[]): string => {
      state.calls.push(args[0]);
      if (args[0] === "list-versions") {
        return JSON.stringify(
          state.versions.map((description, i) => ({
            versionNumber: i + 1,
            description,
          })),
        );
      }
      if (args[0] === "list-deployments") {
        return JSON.stringify(deployments(state.deployed));
      }
      expect(args.slice(0, 3)).toEqual(["deploy", "--deploymentId", ID]);
      state.versions.push(args[args.indexOf("--description") + 1]);
      state.deployed = state.versions.length;
      return JSON.stringify({
        deploymentId: ID,
        versionNumber: state.deployed,
      });
    };
    return { state, clasp };
  }

  async function run(clasp: (args: string[]) => string, files = DIST) {
    const out = { log: [] as string[], summary: [] as string[] };
    const { deployIfChanged } = await load();
    const ok = deployIfChanged({
      distDir: writeDist(files),
      commit: "abcdef0123456",
      deploymentId: ID,
      secrets: [ID, SCRIPT],
      clasp,
      log: (line) => out.log.push(line),
      summary: (line) => out.summary.push(line),
    });
    const text = [...out.log, ...out.summary].join("\n");
    expect(text).not.toContain(ID);
    expect(text).not.toContain(SCRIPT);
    return { ok, text, ...out };
  }

  it("deploys once after this change, then keeps that version until the build changes", async () => {
    const { state, clasp } = fakeScript();
    expect((await run(clasp)).summary).toEqual([
      "Script changed: new version 2",
    ]);
    expect((await run(clasp)).summary).toEqual([
      "Script unchanged: kept version 2",
    ]);
    expect(state.versions).toHaveLength(2);
    await run(clasp, { ...DIST, "index.js": "var a = 2;\n" });
    expect(state.versions).toHaveLength(3);
  });

  it("deploys again after a rollback in the Apps Script UI", async () => {
    const { state, clasp } = fakeScript();
    await run(clasp);
    state.deployed = 1;
    expect((await run(clasp)).summary).toEqual([
      "Script changed: new version 3",
    ]);
  });

  const full = (count: number) =>
    Array.from({ length: count }, () => "ci 0000000");

  it("stops at 199 versions only when a new one is needed", async () => {
    const { state, clasp } = fakeScript(full(199));
    const stopped = await run(clasp);
    expect(stopped.ok).toBe(false);
    expect(stopped.text).toContain("::error::199 of 200");
    expect(state.calls).not.toContain("deploy");

    state.versions[198] = (await load()).describeVersion(
      "abc",
      (await load()).hashDist(writeDist(DIST)),
    );
    const kept = await run(clasp);
    expect(kept.ok).toBe(true);
    expect(kept.text).toContain("::warning::199 of 200");
    expect(kept.summary).toEqual(["Script unchanged: kept version 199"]);
  });

  it("warns above 180 versions", async () => {
    expect((await run(fakeScript(full(180)).clasp)).text).not.toContain(
      "::warning::",
    );
    expect((await run(fakeScript(full(181)).clasp)).text).toContain(
      "::warning::181 of 200",
    );
  });

  it.each(["list-versions", "list-deployments", "deploy"])(
    "fails visibly, without the IDs, when %s fails",
    async (command) => {
      const { state, clasp } = fakeScript();
      const result = await run((args) => {
        if (args[0] !== command) return clasp(args);
        throw Object.assign(new Error(`Command failed: ${ID}`), {
          stderr: `GET /v1/projects/${SCRIPT}/x/${ID}\n::add-mask::oops`,
        });
      });
      expect(result.ok).toBe(false);
      expect(result.text).toContain(`::error::clasp ${command} failed`);
      expect(result.text).not.toContain("\n::add-mask::");
      expect(result.summary).toHaveLength(1);
      expect(state.versions).toHaveLength(1);
    },
  );

  it.each(["not JSON " + ID, '{"a":1}', ""])(
    "fails visibly when a list is not a JSON array (%j)",
    async (output) => {
      const result = await run(() => output);
      expect(result.ok).toBe(false);
      expect(result.text).toContain("::error::clasp list-versions");
    },
  );
});
