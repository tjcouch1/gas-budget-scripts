/**
 * Minimal in-memory mocks of PropertiesService, LockService, ContentService, Utilities,
 * CacheService, UrlFetchApp, Session, ScriptApp and HtmlService. Only what src/ calls is
 * implemented.
 */
import { createHash } from "node:crypto";

export class MockProperties {
  readonly store = new Map<string, string>();
  getProperty(key: string) {
    return this.store.get(key) ?? null;
  }
  setProperty(key: string, value: string) {
    this.store.set(key, String(value));
    return this;
  }
  deleteProperty(key: string) {
    this.store.delete(key);
    return this;
  }
  getKeys() {
    return [...this.store.keys()];
  }
}

export class MockPropertiesService {
  readonly scriptProperties = new MockProperties();
  getScriptProperties() {
    return this.scriptProperties;
  }
}

export class MockLock {
  /** Set true to simulate another execution holding the lock */
  contended = false;
  held = false;
  /** Log of lock calls, e.g. "tryLock:20000", "waitLock:30000", "release" */
  calls: string[] = [];
  tryLock(timeoutInMillis: number) {
    this.calls.push(`tryLock:${timeoutInMillis}`);
    if (this.contended) return false;
    this.held = true;
    return true;
  }
  waitLock(timeoutInMillis: number) {
    this.calls.push(`waitLock:${timeoutInMillis}`);
    if (this.contended)
      throw new Error(
        "Lock timeout: another process was holding the lock for too long.",
      );
    this.held = true;
  }
  releaseLock() {
    this.calls.push("release");
    this.held = false;
  }
  hasLock() {
    return this.held;
  }
}

export class MockLockService {
  readonly scriptLock = new MockLock();
  getScriptLock() {
    return this.scriptLock;
  }
}

export class MockCache {
  readonly store = new Map<string, string>();
  /** Expiration in seconds passed to the last `put` of each key (entries never expire in the mock) */
  readonly expirations = new Map<string, number | undefined>();
  get(key: string) {
    return this.store.get(key) ?? null;
  }
  put(key: string, value: string, expirationInSeconds?: number) {
    this.store.set(key, String(value));
    this.expirations.set(key, expirationInSeconds);
  }
  remove(key: string) {
    this.store.delete(key);
    this.expirations.delete(key);
  }
}

export class MockCacheService {
  readonly scriptCache = new MockCache();
  getScriptCache() {
    return this.scriptCache;
  }
}

export class MockTextOutput {
  mimeType: string | undefined;
  constructor(private readonly content: string) {}
  getContent() {
    return this.content;
  }
  setMimeType(mimeType: string) {
    this.mimeType = mimeType;
    return this;
  }
  getMimeType() {
    return this.mimeType;
  }
}

export class MockContentService {
  readonly MimeType = { JSON: "JSON", TEXT: "TEXT" } as const;
  createTextOutput(content = "") {
    return new MockTextOutput(content);
  }
}

let uuidCounter = 0;

/** Java-style signed bytes, like GAS `Byte[]` */
const toSignedBytes = (buffer: Buffer) =>
  [...buffer].map((b) => (b > 127 ? b - 256 : b));
const fromBytes = (bytes: number[] | string) =>
  typeof bytes === "string"
    ? Buffer.from(bytes, "utf8")
    : Buffer.from(bytes.map((b) => b & 255));

export class MockBlob {
  constructor(private readonly bytes: number[]) {}
  getDataAsString() {
    return fromBytes(this.bytes).toString("utf8");
  }
}

export class MockUtilities {
  readonly DigestAlgorithm = { SHA_256: "SHA_256" } as const;
  computeDigest(algorithm: string, value: string | number[]) {
    if (algorithm !== "SHA_256")
      throw new Error(`MockUtilities.computeDigest: unsupported ${algorithm}`);
    return toSignedBytes(
      createHash("sha256").update(fromBytes(value)).digest(),
    );
  }
  base64Encode(data: string | number[]) {
    return fromBytes(data).toString("base64");
  }
  /**
   * Like GAS, throws on characters outside the web-safe alphabet. Also throws on missing padding:
   * the real behavior there is undocumented, so src/ must not depend on it
   */
  base64DecodeWebSafe(encoded: string) {
    if (!/^[A-Za-z0-9_-]*={0,2}$/.test(encoded) || encoded.length % 4 !== 0)
      throw new Error("Could not decode string.");
    return toSignedBytes(Buffer.from(encoded, "base64url"));
  }
  newBlob(data: number[]) {
    return new MockBlob(data);
  }
  getUuid() {
    uuidCounter += 1;
    return `00000000-0000-4000-8000-${String(uuidCounter).padStart(12, "0")}`;
  }
  /** Supports only yyyy-MM-dd. Lenient like Java's parser: 2024-02-30 rolls over to March 1 */
  parseDate(text: string, timeZone: string, format: string) {
    if (format !== "yyyy-MM-dd")
      throw new Error(`MockUtilities.parseDate: unsupported format ${format}`);
    const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(text);
    if (!m) throw new Error(`Unparseable date: "${text}"`);
    const utcGuess = Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
    // Offset of the time zone at that instant: format it there and read it back as UTC
    const offsetAt = (time: number) => {
      const parts = Object.fromEntries(
        new Intl.DateTimeFormat("en-US", {
          timeZone,
          hourCycle: "h23",
          year: "numeric",
          month: "2-digit",
          day: "2-digit",
          hour: "2-digit",
          minute: "2-digit",
          second: "2-digit",
        })
          .formatToParts(new Date(time))
          .map((p) => [p.type, p.value]),
      );
      const local = Date.UTC(
        Number(parts.year),
        Number(parts.month) - 1,
        Number(parts.day),
        Number(parts.hour),
        Number(parts.minute),
        Number(parts.second),
      );
      return local - time;
    };
    const first = utcGuess - offsetAt(utcGuess);
    return new Date(utcGuess - offsetAt(first));
  }
  /** Supports only the patterns src/ uses */
  formatDate(date: Date, timeZone: string, format: string) {
    if (format === "HH:mm")
      // en-GB formats 24-hour time as HH:mm
      return new Intl.DateTimeFormat("en-GB", {
        timeZone,
        hour: "2-digit",
        minute: "2-digit",
        hourCycle: "h23",
      }).format(date);
    if (format !== "yyyy-MM-dd")
      throw new Error(`MockUtilities.formatDate: unsupported format ${format}`);
    // en-CA formats as yyyy-MM-dd
    return new Intl.DateTimeFormat("en-CA", {
      timeZone,
      year: "numeric",
      month: "2-digit",
      day: "2-digit",
    }).format(date);
  }
}

export interface MockFetchCall {
  url: string;
  params: {
    method?: string;
    payload?: Record<string, string> | string;
    muteHttpExceptions?: boolean;
  };
}

export class MockHttpResponse {
  constructor(
    private readonly code: number,
    private readonly text: string,
  ) {}
  getResponseCode() {
    return this.code;
  }
  getContentText() {
    return this.text;
  }
}

/** UrlFetchApp: `handler` answers each fetch (default: 404). Calls are logged in `calls` */
export class MockUrlFetchApp {
  calls: MockFetchCall[] = [];
  handler: (call: MockFetchCall) => { code: number; body: string } = () => ({
    code: 404,
    body: "Not found",
  });
  fetch(url: string, params: MockFetchCall["params"] = {}) {
    const call = { url, params };
    this.calls.push(call);
    const { code, body } = this.handler(call);
    if (code >= 400 && !params.muteHttpExceptions)
      throw new Error(`Request failed for ${url} returned code ${code}`);
    return new MockHttpResponse(code, body);
  }
}

/** Session: the account the script runs as (`getEffectiveUser`) */
export class MockSession {
  effectiveUserEmail = "owner@example.com";
  getEffectiveUser() {
    return { getEmail: () => this.effectiveUserEmail };
  }
}

/** ScriptApp: `getService().getUrl()` (src/ must not use it) and `requireAllScopes` */
export class MockScriptApp {
  readonly AuthMode = { FULL: "FULL" } as const;
  serviceUrl: string | null = null;
  requireAllScopesCalls: string[] = [];
  /** Real GAS ends the execution with an authorization prompt when a consent is missing */
  requireAllScopes(authMode: string) {
    this.requireAllScopesCalls.push(authMode);
  }
  getService() {
    return { getUrl: () => this.serviceUrl };
  }
}

export class MockHtmlOutput {
  width: number | undefined;
  height: number | undefined;
  constructor(private readonly content: string) {}
  getContent() {
    return this.content;
  }
  setWidth(width: number) {
    this.width = width;
    return this;
  }
  setHeight(height: number) {
    this.height = height;
    return this;
  }
}

export class MockHtmlService {
  createHtmlOutput(html = "") {
    return new MockHtmlOutput(html);
  }
}
