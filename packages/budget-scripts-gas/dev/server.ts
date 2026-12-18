/**
 * Node HTTP server that exposes the demo backend like a deployed GAS Web App, plus `/__debug/*`
 * endpoints for tests (these do not exist on real GAS). Permissive CORS, text/plain JSON bodies.
 */
import {
  createServer,
  type IncomingMessage,
  type Server,
  type ServerResponse,
} from "node:http";
import { DEMO_ACCOUNTS, DemoBackend } from "./backend.ts";

const CORS_HEADERS = {
  "Access-Control-Allow-Origin": "*",
  "Access-Control-Allow-Methods": "GET, POST, OPTIONS",
  "Access-Control-Allow-Headers": "Content-Type",
};

/** Path that stands in for the GAS deployment URL path (`/macros/s/<id>/exec`) */
export const EXEC_PATH = "/macros/s/demo/exec";

function readBody(req: IncomingMessage): Promise<string> {
  return new Promise((resolve, reject) => {
    const chunks: Buffer[] = [];
    req.on("data", (chunk: Buffer) => chunks.push(chunk));
    req.on("end", () => resolve(Buffer.concat(chunks).toString("utf8")));
    req.on("error", reject);
  });
}

function send(
  res: ServerResponse,
  status: number,
  body: string,
  contentType = "application/json; charset=utf-8",
) {
  res.writeHead(status, { ...CORS_HEADERS, "Content-Type": contentType });
  res.end(body);
}

export function createDemoServer(backend: DemoBackend): Server {
  return createServer((req, res) => {
    void handle(backend, req, res).catch((error: unknown) => {
      send(
        res,
        500,
        JSON.stringify({
          error: error instanceof Error ? error.message : String(error),
        }),
      );
    });
  });
}

async function handle(
  backend: DemoBackend,
  req: IncomingMessage,
  res: ServerResponse,
) {
  const url = new URL(req.url ?? "/", "http://localhost");
  const method = req.method ?? "GET";

  if (method === "OPTIONS") {
    res.writeHead(204, CORS_HEADERS);
    res.end();
    return;
  }

  if (url.pathname.endsWith("/exec")) {
    if (method === "POST") send(res, 200, backend.post(await readBody(req)));
    else send(res, 200, backend.get());
    return;
  }

  if (url.pathname.startsWith("/__debug/")) {
    const route = url.pathname.slice("/__debug/".length);
    const json = (data: unknown) => send(res, 200, JSON.stringify(data));
    const body = async () =>
      JSON.parse((await readBody(req)) || "{}") as Record<string, unknown>;
    switch (`${method} ${route}`) {
      case "GET health":
        return json({ ok: true });
      case "GET oauth/authorize":
        return send(
          res,
          200,
          fakeAccountPicker(url),
          "text/html; charset=utf-8",
        );
      case "GET oauth/approve": {
        const p = url.searchParams;
        const redirectUri = p.get("redirect_uri") ?? "";
        if (p.get("deny")) {
          const back = new URL(redirectUri);
          back.searchParams.set("error", "access_denied");
          back.searchParams.set("state", p.get("state") ?? "");
          res.writeHead(302, { Location: back.toString() });
          res.end();
          return;
        }
        const location = backend.approveAuthorization({
          email: p.get("email") ?? "",
          clientId: p.get("client_id") ?? "",
          redirectUri,
          state: p.get("state") ?? "",
          nonce: p.get("nonce") ?? "",
          codeChallenge: p.get("code_challenge") ?? "",
          codeChallengeMethod: p.get("code_challenge_method") ?? "",
        });
        res.writeHead(302, { Location: location });
        res.end();
        return;
      }
      case "POST reset":
        backend.reset();
        return json({ ok: true });
      case "GET sheets":
        return json(backend.listSheets());
      case "GET sheet":
        return json(backend.dumpSheet(url.searchParams.get("name") ?? ""));
      case "POST mutate":
        backend.mutateRow(await body());
        return json({ ok: true });
      case "POST receipts":
        backend.addThreads(
          ((await body()).threads as Record<string, unknown>[]) ?? [],
        );
        return json({ ok: true });
      case "GET variables":
        return json(backend.dumpVariables());
      case "POST variable": {
        const { key, value } = await body();
        backend.setVariable(String(key), String(value));
        return json({ ok: true });
      }
      case "POST property": {
        const { key, value } = await body();
        backend.setScriptProperty(String(key), String(value));
        return json({ ok: true });
      }
      case "GET threads":
        return json(backend.dumpThreads());
      case "POST lock":
        backend.setLockContended(Boolean((await body()).contended));
        return json({ ok: true });
    }
  }

  send(res, 404, JSON.stringify({ error: "Not found" }));
}

const escapeHtml = (text: string) =>
  text.replace(
    /[&<>"']/g,
    (c) =>
      ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[
        c
      ]!,
  );

/** The fake Google account picker: one link per demo account, plus a stranger and Cancel */
function fakeAccountPicker(url: URL): string {
  const approve = (extra: Record<string, string>) => {
    const target = new URL("/__debug/oauth/approve", url);
    url.searchParams.forEach((value, key) =>
      target.searchParams.set(key, value),
    );
    for (const [key, value] of Object.entries(extra))
      target.searchParams.set(key, value);
    return escapeHtml(`${target.pathname}${target.search}`);
  };
  const accounts = [...Object.values(DEMO_ACCOUNTS), "stranger@example.com"];
  return `<!doctype html><html><head><meta charset="utf-8"><title>Fake Google sign-in (demo)</title></head>
<body style="font-family:sans-serif"><h1>Fake Google sign-in (demo only)</h1>
<p>Scope: ${escapeHtml(url.searchParams.get("scope") ?? "")}</p>
<ul>${accounts
    .map(
      (email) =>
        `<li><a href="${approve({ email })}">Continue as ${escapeHtml(email)}</a></li>`,
    )
    .join("")}</ul>
<p><a href="${approve({ deny: "1" })}">Cancel</a></p></body></html>`;
}
