/**
 * Whether a deploy needs a new Apps Script version (a script keeps at most 200). Used by
 * scripts/deploy-version.ts, which the deploy workflow runs after `clasp push`.
 */
import { createHash } from "node:crypto";
import * as fs from "node:fs";
import * as path from "node:path";

/**
 * SHA-256 over every file in dist (a superset of what .claspignore lets clasp push), names
 * included, CRLF read as LF, in a fixed order.
 */
export function hashDist(distDir: string): string {
  const names = fs
    .readdirSync(distDir, { recursive: true, withFileTypes: true })
    .filter((entry) => !entry.isDirectory())
    .map((entry) =>
      path
        .relative(distDir, path.join(entry.parentPath, entry.name))
        .replaceAll("\\", "/"),
    )
    .sort();
  for (const required of ["appsscript.json", "index.js"]) {
    if (!names.includes(required)) {
      throw new Error(`The build output has no ${required}`);
    }
  }
  const files = names.map((name) => [
    name,
    fs.readFileSync(path.join(distDir, name), "utf8").replaceAll("\r\n", "\n"),
  ]);
  // JSON keeps the boundaries between names and contents unambiguous
  return createHash("sha256").update(JSON.stringify(files)).digest("hex");
}

const HASH_CHARS = 16;

/** The description of a new version: the commit and the build's hash */
export function describeVersion(commit: string, hash: string): string {
  return `ci ${commit.slice(0, 7)} dist:${hash.slice(0, HASH_CHARS)}`;
}

/** The entry with this property value, only if there is exactly one */
function only(
  list: readonly unknown[],
  key: string,
  value: unknown,
): Record<string, unknown> | undefined {
  const found = list.filter(
    (entry): entry is Record<string, unknown> =>
      typeof entry === "object" &&
      entry !== null &&
      (entry as Record<string, unknown>)[key] === value,
  );
  return found.length === 1 ? found[0] : undefined;
}

/**
 * The version the deployment serves, if that version was made from this build; else undefined (make
 * a new one). The hash is read from the VERSION's description, which never changes. The deployment's
 * own description can be stale, e.g. after a rollback in the Apps Script UI.
 */
export function unchangedVersion(input: {
  hash: string;
  deploymentId: string;
  /** `clasp --json list-deployments` */
  deployments: readonly unknown[];
  /** `clasp --json list-versions` */
  versions: readonly unknown[];
}): number | undefined {
  const deployment = only(
    input.deployments,
    "deploymentId",
    input.deploymentId,
  );
  const number = deployment?.versionNumber;
  if (typeof number !== "number") return undefined;
  const description = only(
    input.versions,
    "versionNumber",
    number,
  )?.description;
  if (typeof description !== "string") return undefined;
  const recorded = [...description.matchAll(/(?<!\S)dist:(\S*)/g)];
  if (recorded.length !== 1) return undefined;
  const prefix = recorded[0][1];
  return /^[0-9a-f]{16,64}$/.test(prefix) && input.hash.startsWith(prefix)
    ? number
    : undefined;
}

export interface DeployInput {
  distDir: string;
  commit: string;
  deploymentId: string;
  /** Never to appear in output */
  secrets: readonly string[];
  /** Runs `clasp --json <args>` and returns its stdout; throws if it fails */
  clasp: (args: string[]) => string;
  log: (line: string) => void;
  /** The GitHub step summary */
  summary: (line: string) => void;
}

/** One line without IDs: clasp errors can quote request URLs */
function safeMessage(error: unknown, secrets: readonly string[]): string {
  const { stderr, message } = (error ?? {}) as Record<string, unknown>;
  let text = String(stderr || message || error);
  for (const secret of secrets.filter(Boolean)) {
    text = text.replaceAll(secret, "***");
  }
  return text
    .replace(/[A-Za-z0-9_-]{20,}/g, "***")
    .replace(/\s+/g, " ")
    .trim()
    .slice(0, 500);
}

/**
 * Points the deployment at a new version unless the one it serves was made from this build. Returns
 * false if the deploy failed or was refused. Anything unclear about the current version deploys.
 */
export function deployIfChanged(input: DeployInput): boolean {
  const { log, summary } = input;
  const fail = (message: string): false => {
    log(`::error::${message}`);
    summary(`Script deploy failed: ${message}`);
    return false;
  };
  const clasp = (args: string[]): string => {
    try {
      return input.clasp(args);
    } catch (error) {
      throw new Error(
        `clasp ${args[0]} failed: ${safeMessage(error, input.secrets)}`,
        // Never printed: only the message above is
        { cause: error },
      );
    }
  };
  const list = (command: string): unknown[] => {
    const output = clasp([command]);
    let value: unknown;
    try {
      value = JSON.parse(output);
    } catch {
      // Reported below, without the output (it holds IDs)
    }
    if (!Array.isArray(value)) {
      throw new Error(`clasp ${command} did not return a JSON list`);
    }
    return value;
  };

  try {
    const hash = hashDist(input.distDir);
    const versions = list("list-versions");
    const count = versions.length;
    log(`The script has ${count} versions.`);
    if (count > 180) {
      log(
        `::warning::${count} of 200 Apps Script versions used. Delete old versions soon (README: Release process).`,
      );
    }

    const kept = unchangedVersion({
      hash,
      deploymentId: input.deploymentId,
      deployments: list("list-deployments"),
      versions,
    });
    if (kept !== undefined) {
      const line = `Script unchanged: kept version ${kept}`;
      log(line);
      summary(line);
      return true;
    }

    if (count >= 199) {
      return fail(
        `${count} of 200 Apps Script versions used and the script changed. Delete old versions (README: Release process) and re-run.`,
      );
    }
    const output = clasp([
      "deploy",
      "--deploymentId",
      input.deploymentId,
      "--description",
      describeVersion(input.commit, hash),
    ]);
    // clasp succeeded; the number is only for the message
    const number = /"versionNumber":\s*(\d+)/.exec(output)?.[1] ?? "(unknown)";
    const line = `Script changed: new version ${number}`;
    log(line);
    summary(line);
    return true;
  } catch (error) {
    return fail(safeMessage(error, input.secrets));
  }
}
