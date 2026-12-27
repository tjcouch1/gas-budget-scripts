/**
 * Deploy workflow step, after `clasp push`: redeploys the web app only when the built script differs
 * from the version the deployment serves (deploy-version-plan.ts). Needs dist/ (the build),
 * .clasp.json, clasp credentials and GAS_DEPLOYMENT_ID. Never prints IDs or clasp's output.
 */
import { execFileSync } from "node:child_process";
import * as fs from "node:fs";
import * as path from "node:path";
import { deployIfChanged } from "./deploy-version-plan.ts";

const deploymentId = (process.env.GAS_DEPLOYMENT_ID ?? "").replace(/\s/g, "");
if (!deploymentId) {
  console.log("::error::GAS_DEPLOYMENT_ID is not set");
  process.exit(1);
}

/** Run with node, so no shell ever sees the arguments */
const claspBin = path.resolve("node_modules/@google/clasp/build/src/index.js");

const ok = deployIfChanged({
  distDir: path.resolve("dist"),
  commit: process.env.GITHUB_SHA ?? "local",
  deploymentId,
  secrets: [deploymentId, process.env.GAS_SCRIPT_ID?.trim() ?? ""],
  clasp: (args) =>
    execFileSync(process.execPath, [claspBin, "--json", ...args], {
      encoding: "utf8",
      // Captured, not inherited: clasp's output names the IDs
      stdio: ["ignore", "pipe", "pipe"],
    }),
  log: (line) => console.log(line),
  summary: (line) => {
    const file = process.env.GITHUB_STEP_SUMMARY;
    if (file) fs.appendFileSync(file, `${line}\n`);
  },
});
process.exit(ok ? 0 : 1);
