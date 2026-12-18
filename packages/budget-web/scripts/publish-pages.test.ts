/**
 * Runs publish-pages.sh against a throwaway local "remote" (a bare git repo with a gh-pages branch)
 * to prove its safety rules: prod never touches test/, test touches only test/, refused builds
 * change nothing, and a push that loses a race is redone on the new tip (never forced).
 */
import { spawnSync } from "node:child_process";
import {
  chmodSync,
  existsSync,
  mkdirSync,
  mkdtempSync,
  readFileSync,
  rmSync,
  writeFileSync,
} from "node:fs";
import { tmpdir } from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { afterEach, beforeEach, describe, expect, it } from "vitest";

const SCRIPT = path
  .join(path.dirname(fileURLToPath(import.meta.url)), "publish-pages.sh")
  .replaceAll("\\", "/");

/**
 * The environment for git and the script. Git exports GIT_DIR, GIT_INDEX_FILE, ... to its hooks,
 * and the pre-commit hook runs these tests: inherited, they would aim every git call (and the
 * script's push to `origin`) at the host repository instead of the throwaway ones. Drop them all.
 */
const gitEnv = () => ({
  ...Object.fromEntries(
    Object.entries(process.env).filter(([k]) => !k.startsWith("GIT_")),
  ),
  GIT_AUTHOR_NAME: "Test",
  GIT_AUTHOR_EMAIL: "test@example.com",
  GIT_COMMITTER_NAME: "Test",
  GIT_COMMITTER_EMAIL: "test@example.com",
  GIT_CONFIG_NOSYSTEM: "1",
  GIT_TERMINAL_PROMPT: "0",
});

let root: string;
const p = (...parts: string[]) =>
  path.join(root, ...parts).replaceAll("\\", "/");

function git(cwd: string, ...args: string[]): string {
  const r = spawnSync("git", args, { cwd, env: gitEnv(), encoding: "utf8" });
  if (r.status !== 0)
    throw new Error(`git ${args.join(" ")} failed: ${r.stderr}`);
  return r.stdout.trim();
}

function writeFiles(dir: string, files: Record<string, string>) {
  for (const [name, content] of Object.entries(files)) {
    const file = path.join(dir, name);
    mkdirSync(path.dirname(file), { recursive: true });
    writeFileSync(file, content);
  }
}

/** Every file of the remote's gh-pages branch with its content */
function remoteFiles(): Record<string, string> {
  const out: Record<string, string> = {};
  const names = git(
    p("remote.git"),
    "ls-tree",
    "-r",
    "--name-only",
    "gh-pages",
  ).split("\n");
  for (const name of names.filter(Boolean))
    out[name] = git(p("remote.git"), "show", `gh-pages:${name}`);
  return out;
}

const pick = (files: Record<string, string>, test: (n: string) => boolean) =>
  Object.fromEntries(Object.entries(files).filter(([n]) => test(n)));
const inTest = (n: string) => n.startsWith("test/");

/** A fresh clone of gh-pages, like the workflow's checkout */
function clonePages(dir = "pages"): string {
  git(root, "clone", "-q", "--branch", "gh-pages", p("remote.git"), p(dir));
  return p(dir);
}

function build(name: string, files: Record<string, string>): string {
  writeFiles(p(name), files);
  return p(name);
}

function publish(site: string, buildDir: string, pagesDir: string) {
  return spawnSync("bash", [SCRIPT, site, buildDir, pagesDir], {
    env: { ...gitEnv(), PUBLISH_RETRY_DELAY: "0", GITHUB_SHA: "abc1234" },
    encoding: "utf8",
  });
}

const commitCount = () =>
  Number(git(p("remote.git"), "rev-list", "--count", "gh-pages"));

beforeEach(() => {
  root = mkdtempSync(path.join(tmpdir(), "publish-pages-"));
  git(root, "init", "-q", "--bare", p("remote.git"));
  const seed = p("seed");
  git(root, "init", "-q", seed);
  git(seed, "checkout", "-q", "--orphan", "gh-pages");
  writeFiles(seed, {
    ".nojekyll": "",
    "index.html": "old prod",
    "stale-prod.js": "old",
    "assets/a.js": "prod a",
    "test/index.html": "test site",
    "test/assets/t.js": "test t",
    "test/stale-test.js": "old test",
  });
  git(seed, "add", "-A");
  git(seed, "commit", "-q", "-m", "seed");
  git(seed, "push", "-q", p("remote.git"), "gh-pages");
});

afterEach(() => rmSync(root, { recursive: true, force: true }));

// Each test spawns many git processes, which is slow on Windows.
describe("publish-pages.sh", { timeout: 30_000 }, () => {
  it("prod replaces the root, removes stale root files, and keeps test/ and .nojekyll byte for byte", () => {
    const before = remoteFiles();
    const res = publish(
      "prod",
      build("dist", { "index.html": "new prod", "assets/b.js": "prod b" }),
      clonePages(),
    );
    expect(res.status, res.stderr).toBe(0);
    const after = remoteFiles();
    expect(pick(after, inTest)).toEqual(pick(before, inTest));
    expect(after[".nojekyll"]).toBe("");
    expect(pick(after, (n) => !inTest(n))).toEqual({
      ".nojekyll": "",
      "index.html": "new prod",
      "assets/b.js": "prod b",
    });
    expect(commitCount()).toBe(2);
    expect(git(p("remote.git"), "log", "-1", "--format=%s", "gh-pages")).toBe(
      "prod: abc1234",
    );
  });

  it("test replaces only test/ and keeps the root byte for byte", () => {
    const before = remoteFiles();
    const res = publish(
      "test",
      build("dist", { "index.html": "new test", "assets/n.js": "test n" }),
      clonePages(),
    );
    expect(res.status, res.stderr).toBe(0);
    const after = remoteFiles();
    expect(pick(after, (n) => !inTest(n))).toEqual(
      pick(before, (n) => !inTest(n)),
    );
    expect(pick(after, inTest)).toEqual({
      "test/index.html": "new test",
      "test/assets/n.js": "test n",
    });
  });

  it("refuses a prod build that contains test/ and changes nothing", () => {
    const before = remoteFiles();
    const res = publish(
      "prod",
      build("dist", { "index.html": "x", "test/index.html": "evil" }),
      clonePages(),
    );
    expect(res.status).not.toBe(0);
    expect(res.stderr).toMatch(/contains test\//);
    expect(remoteFiles()).toEqual(before);
    expect(commitCount()).toBe(1);
  });

  it("refuses a prod publish whose staged diff would touch .nojekyll", () => {
    const before = remoteFiles();
    const res = publish(
      "prod",
      build("dist", { "index.html": "x", ".nojekyll": "changed" }),
      clonePages(),
    );
    expect(res.status).not.toBe(0);
    expect(res.stderr).toMatch(/outside its own files/);
    expect(remoteFiles()).toEqual(before);
  });

  it("rejects bad arguments and empty builds", () => {
    const pages = clonePages();
    const dist = build("dist", { "index.html": "x" });
    expect(publish("staging", dist, pages).status).not.toBe(0);
    expect(publish("prod", p("missing"), pages).status).not.toBe(0);
    expect(
      publish("prod", build("empty", { "a.txt": "" }), pages).status,
    ).not.toBe(0);
    expect(commitCount()).toBe(1);
  });

  it("does nothing when the build matches what is published", () => {
    const res = publish(
      "test",
      build("dist", {
        "index.html": "test site",
        "assets/t.js": "test t",
        "stale-test.js": "old test",
      }),
      clonePages(),
    );
    expect(res.status, res.stderr).toBe(0);
    expect(commitCount()).toBe(1);
  });

  it("redoes the publish on the new tip when the other site pushed first (no force push)", () => {
    // The test site publishes while prod is about to push: prod's first push is rejected
    const pages = clonePages();
    const other = clonePages("other");
    writeFiles(other, { "test/index.html": "racing test" });
    git(other, "add", "-A");
    git(other, "commit", "-q", "-m", "test: race");
    const hook = path.join(pages, ".git", "hooks", "pre-push");
    const marker = p("raced").replace(/^([A-Za-z]):/, "/$1");
    writeFileSync(
      hook,
      `#!/bin/sh\nif [ ! -e "${marker}" ]; then touch "${marker}"; git -C "${other}" push -q origin HEAD:gh-pages; fi\n`,
    );
    chmodSync(hook, 0o755);
    const raceCommit = git(other, "rev-parse", "HEAD");

    const res = publish(
      "prod",
      build("dist", { "index.html": "new prod" }),
      pages,
    );
    expect(res.status, res.stderr).toBe(0);
    expect(existsSync(p("raced"))).toBe(true);
    expect(res.stderr + res.stdout).toMatch(/retry/i);
    const after = remoteFiles();
    expect(after["index.html"]).toBe("new prod");
    expect(after["test/index.html"]).toBe("racing test");
    // The racing commit is still in history: nothing was overwritten
    expect(
      spawnSync(
        "git",
        ["merge-base", "--is-ancestor", raceCommit, "gh-pages"],
        { cwd: p("remote.git"), env: gitEnv() },
      ).status,
    ).toBe(0);
    expect(commitCount()).toBe(3);
  });

  it("never force pushes", () => {
    const script = readFileSync(SCRIPT, "utf8");
    expect(script).not.toMatch(/push[^\n]*(--force|-f\b|\+HEAD|\+refs)/);
  });

  it("ignores the host repository's git variables (as git sets them for hooks)", () => {
    // A stand-in for the repository whose pre-commit hook runs this test; its origin is local.
    const host = p("host");
    git(root, "init", "-q", host);
    git(host, "remote", "add", "origin", p("host-origin.git"));
    git(root, "init", "-q", "--bare", p("host-origin.git"));
    git(host, "commit", "-q", "--allow-empty", "-m", "host");
    const hostState = () => [
      git(host, "for-each-ref"),
      git(host, "config", "core.bare"),
      git(p("host-origin.git"), "for-each-ref"),
    ];
    const before = hostState();
    const vars = {
      GIT_DIR: `${host}/.git`,
      GIT_INDEX_FILE: `${host}/.git/index`,
      GIT_WORK_TREE: host,
    };
    let res;
    try {
      Object.assign(process.env, vars);
      res = publish(
        "prod",
        build("dist", { "index.html": "new prod" }),
        clonePages(),
      );
    } finally {
      for (const k of Object.keys(vars)) delete process.env[k];
    }
    expect(res.status, res.stderr).toBe(0);
    expect(remoteFiles()["index.html"]).toBe("new prod");
    expect(hostState()).toEqual(before);
  });
});
