import {
  API_VERSION,
  type ApiErrorCode,
  type ApiRequest,
  type ApiResponse,
  type TransactionRowDto,
} from "@budget/shared";
import type { CredentialSource } from "../crypto/credential-vault.ts";
import { SITE } from "../lib/site.ts";

export type ApiErrorKind =
  ApiErrorCode | "network" | "timeout" | "bad_response" | "not_configured";

export class ApiError extends Error {
  constructor(
    readonly code: ApiErrorKind,
    message: string,
    /** The server's current row, present on `conflict`. */
    readonly conflictCurrent?: TransactionRowDto,
    /** Validation issues, present on `bad_request`/`invalid_config` for receipt rules. */
    readonly issues?: { path: string; message: string }[],
    /** For a split group save's `conflict`: the group's current rows. */
    readonly conflictRows?: TransactionRowDto[],
  ) {
    super(message);
    this.name = "ApiError";
  }
  /** Fixed by changing the connection in Settings (the queue keeps waiting meanwhile). */
  get needsSettings(): boolean {
    return (
      this.code === "unauthorized" ||
      this.code === "not_configured" ||
      this.code === "wrong_site"
    );
  }
  /** Worth retrying later without user action. */
  get isTransient(): boolean {
    return (
      this.code === "network" || this.code === "timeout" || this.code === "busy"
    );
  }
}

/** A request without the envelope fields, which the client adds from the vault. */
export type ApiRequestBody = ApiRequest extends infer R
  ? R extends ApiRequest
    ? Omit<R, "apiVersion" | "apiKey" | "session">
    : never
  : never;

export interface ApiResult<T> {
  data: T;
  warnings: string[];
}

export type CallApi = <T>(request: ApiRequestBody) => Promise<ApiResult<T>>;

/** Calls an action that needs no credentials (Google sign-in) on a given web app URL. */
export type CallPublicApi = <T>(
  gasWebAppUrl: string,
  request: ApiRequestBody,
) => Promise<ApiResult<T>>;

export interface ApiClientOptions {
  credentials: CredentialSource;
  fetchImpl?: typeof fetch;
  timeoutMs?: number;
}

/** POSTs one request body (text/plain JSON, AGENTS.md section 4.4) and parses the answer. */
async function post<T>(
  fetchFn: typeof fetch,
  url: string,
  body: Record<string, unknown>,
  timeoutMs: number,
): Promise<ApiResult<T>> {
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), timeoutMs);
  let text: string;
  try {
    const response = await fetchFn(url, {
      method: "POST",
      // text/plain avoids a CORS preflight, which script.google.com does not answer.
      headers: { "Content-Type": "text/plain;charset=utf-8" },
      // Credentials travel only in the body, never in the URL.
      body: JSON.stringify({
        ...body,
        apiVersion: API_VERSION,
        // The server refuses the other site's sheet. Prod sends nothing, as older clients did.
        ...(SITE === "test" ? { site: SITE } : {}),
      }),
      redirect: "follow",
      signal: controller.signal,
    });
    text = await response.text();
  } catch (error) {
    if (controller.signal.aborted) {
      throw new ApiError("timeout", "The request timed out.");
    }
    throw new ApiError(
      "network",
      error instanceof Error
        ? `Network error: ${error.message}`
        : "Network error.",
    );
  } finally {
    clearTimeout(timer);
  }
  let parsed: ApiResponse<T>;
  try {
    parsed = JSON.parse(text) as ApiResponse<T>;
  } catch {
    throw new ApiError(
      "bad_response",
      "The server did not return JSON. Check the URL, and that the web app is deployed with access set to Anyone.",
    );
  }
  if (
    typeof parsed !== "object" ||
    parsed === null ||
    typeof parsed.ok !== "boolean"
  ) {
    throw new ApiError("bad_response", "Unexpected response from the server.");
  }
  if (!parsed.ok) {
    throw new ApiError(
      parsed.error.code,
      parsed.error.message,
      parsed.conflict?.current,
      parsed.issues,
      parsed.conflict?.rows,
    );
  }
  return { data: parsed.data, warnings: parsed.warnings ?? [] };
}

export function createApiClient(options: ApiClientOptions): CallApi {
  const timeoutMs = options.timeoutMs ?? 60_000;
  return async function callApi<T>(request: ApiRequestBody) {
    // Credentials are decrypted only for the duration of this request.
    const credentials = await options.credentials.load();
    if (!credentials) {
      throw new ApiError(
        "not_configured",
        "Open Settings to connect to your budget (sign in with Google or enter the API key).",
      );
    }
    const fetchFn = options.fetchImpl ?? globalThis.fetch.bind(globalThis);
    // A Google session when signed in, else the shared API key
    const auth = credentials.session
      ? { session: credentials.session }
      : { apiKey: credentials.apiKey };
    try {
      return await post<T>(
        fetchFn,
        credentials.gasWebAppUrl,
        { ...request, ...auth },
        timeoutMs,
      );
    } catch (error) {
      if (
        credentials.session &&
        error instanceof ApiError &&
        error.code === "unauthorized"
      )
        throw new ApiError("unauthorized", `Sign in to sync. ${error.message}`);
      throw error;
    }
  };
}

/** Client for the unauthenticated sign-in actions (no credentials are ever added). */
export function createPublicApiClient(options: {
  fetchImpl?: typeof fetch;
  timeoutMs?: number;
}): CallPublicApi {
  const timeoutMs = options.timeoutMs ?? 60_000;
  return (gasWebAppUrl, request) =>
    post(
      options.fetchImpl ?? globalThis.fetch.bind(globalThis),
      gasWebAppUrl,
      { ...request },
      timeoutMs,
    );
}
