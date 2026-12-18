/**
 * Web App entry points (web-plan.md section 4.4). GAS cannot read request headers or set HTTP
 * status codes, so every response is JSON with `ok` and errors are reported in the body.
 */
import {
  API_VERSION,
  type AuthMode,
  type AuthRole,
  type ApiFailure,
  type ApiResponse,
  type ServiceInfoDto,
} from "@budget/shared";
import { Budgeting } from "../util/budgeting.util";
import { ApiError, getErrorMessage } from "./api-error";
import { isAuthorized } from "./auth";
import {
  getAuthConfig,
  getAuthMode,
  handleOAuthCallback,
  handleOAuthClaim,
} from "./google-auth";
import { revokeSession, verifySession } from "./sessions";
import { assertRequestSite, getSheetSite } from "./site";
import {
  handleAddTransaction,
  handleDeleteTransaction,
  handleGetAllTransactions,
  handleGetState,
  handleSplitTransaction,
  handleSyncReceipts,
  handleUpdateSplitGroup,
  handleUpdateTransaction,
  type HandlerResult,
} from "./handlers";
import {
  handleFetchReceiptEmails,
  handleGetReceiptRules,
  handleSaveReceiptRules,
} from "./receipt-rules-handlers";

/** Who is calling: a Google session, or the shared API key (full access, as before) */
type Caller =
  | { kind: "session"; role: AuthRole; sessionId: string }
  | { kind: "apiKey"; role: "owner" };

/** Actions a viewer (`AUTH_ALLOW_VIEWERS=true`) may call: reading only, no Gmail */
const VIEWER_ACTIONS = new Set([
  "getState",
  "getAllTransactions",
  "getReceiptRules",
  "signOut",
]);

/** Throws `unauthorized` unless the request carries a valid API key or session for `AUTH_MODE` */
function authenticate(req: Record<string, unknown>, mode: AuthMode): Caller {
  if (mode === "apikey") {
    if (isAuthorized(req.apiKey)) return { kind: "apiKey", role: "owner" };
    throw new ApiError("unauthorized", "Invalid or missing API key");
  }
  if (req.session !== undefined && req.session !== "") {
    const principal = verifySession(req.session);
    return {
      kind: "session",
      role: principal.role,
      sessionId: principal.sessionId,
    };
  }
  if (mode === "both" && isAuthorized(req.apiKey))
    return { kind: "apiKey", role: "owner" };
  throw new ApiError(
    "unauthorized",
    mode === "both"
      ? "Sign in with Google, or enter a valid API key."
      : "Sign in with Google to use this budget.",
  );
}

function assertVersion(req: Record<string, unknown>): void {
  if (req.apiVersion !== API_VERSION)
    throw new ApiError(
      "bad_request",
      `Unsupported apiVersion; expected ${API_VERSION}`,
    );
}

function toJsonOutput(response: ApiResponse<unknown>) {
  return ContentService.createTextOutput(JSON.stringify(response)).setMimeType(
    ContentService.MimeType.JSON,
  );
}

function toFailure(e: unknown): ApiFailure {
  if (e instanceof ApiError) {
    const failure: ApiFailure = {
      ok: false,
      error: { code: e.code, message: e.message },
    };
    if (e.conflict) failure.conflict = e.conflict;
    if (e.issues) failure.issues = e.issues;
    return failure;
  }
  // Unexpected error: report only the message, never a stack trace
  const message = getErrorMessage(e);
  Logger.log(`API server error: ${message}`);
  return { ok: false, error: { code: "server_error", message } };
}

/** Parses, authenticates, and dispatches a POST body. Never throws */
export function handleApiRequest(body: unknown): ApiResponse<unknown> {
  // Start from a fresh sheet list like a new GAS execution (matters for tests and the demo backend)
  Budgeting.bustSpreadsheetCaches();
  try {
    if (typeof body !== "string")
      throw new ApiError("bad_request", "Missing request body");
    let request: unknown;
    try {
      request = JSON.parse(body);
    } catch {
      throw new ApiError("bad_request", "Request body must be JSON");
    }
    if (
      typeof request !== "object" ||
      request === null ||
      Array.isArray(request)
    )
      throw new ApiError("bad_request", "Request body must be a JSON object");
    const req = request as Record<string, unknown>;

    const mode = getAuthMode();

    // The only unauthenticated actions: sign-in itself
    if (
      req.action === "getAuthConfig" ||
      req.action === "oauthCallback" ||
      req.action === "oauthClaim"
    ) {
      assertVersion(req);
      assertRequestSite(req.site);
      const data =
        req.action === "getAuthConfig"
          ? getAuthConfig(mode)
          : req.action === "oauthCallback"
            ? handleOAuthCallback(req, mode)
            : handleOAuthClaim(req, mode);
      return { ok: true, data };
    }

    // Authenticate before looking at anything else in the request
    const caller = authenticate(req, mode);

    assertVersion(req);

    // The test site only talks to the test sheet and prod only to the real one
    assertRequestSite(req.site);

    if (caller.role === "viewer" && !VIEWER_ACTIONS.has(String(req.action)))
      throw new ApiError(
        "forbidden",
        "You can only view this budget (the spreadsheet is shared with you as a viewer).",
      );

    let result: HandlerResult<unknown>;
    switch (req.action) {
      case "signOut":
        if (caller.kind !== "session")
          throw new ApiError(
            "bad_request",
            "signOut needs a Google session (there is nothing to sign out with an API key).",
          );
        revokeSession(caller.sessionId);
        result = { data: {} };
        break;
      case "getState":
        result = handleGetState(req);
        break;
      case "getAllTransactions":
        result = handleGetAllTransactions(req);
        break;
      case "updateTransaction":
        result = handleUpdateTransaction(req);
        break;
      case "splitTransaction":
        result = handleSplitTransaction(req);
        break;
      case "updateSplitGroup":
        result = handleUpdateSplitGroup(req);
        break;
      case "deleteTransaction":
        result = handleDeleteTransaction(req);
        break;
      case "addTransaction":
        result = handleAddTransaction(req);
        break;
      case "syncReceipts":
        result = handleSyncReceipts(req);
        break;
      case "fetchReceiptEmails":
        // Email bodies only for the owner, whose Gmail this is
        result = handleFetchReceiptEmails(req, {
          withholdBodies: caller.role !== "owner",
        });
        break;
      case "getReceiptRules":
        result = handleGetReceiptRules();
        break;
      case "saveReceiptRules":
        result = handleSaveReceiptRules(req);
        break;
      default:
        throw new ApiError("bad_request", "Unknown action");
    }

    return result.warnings && result.warnings.length > 0
      ? { ok: true, data: result.data, warnings: result.warnings }
      : { ok: true, data: result.data };
  } catch (e) {
    return toFailure(e);
  }
}

/** Web App POST entry point: every API call (body = JSON request, see `@budget/shared` ApiRequest) */
export function doPost(e: GoogleAppsScript.Events.DoPost) {
  return toJsonOutput(handleApiRequest(e?.postData?.contents));
}

/** Web App GET entry point: unauthenticated connectivity check only. Returns no data */
export function doGet(_e?: GoogleAppsScript.Events.DoGet) {
  const data: ServiceInfoDto = {
    service: "budget-api",
    apiVersion: API_VERSION,
    site: getSheetSite(),
  };
  return toJsonOutput({ ok: true, data });
}
