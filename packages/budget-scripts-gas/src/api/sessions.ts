/**
 * Server-issued sessions for Google sign-in (README "Google sign-in").
 *
 * A token is `s1.<sessionId>.<secret>`. Script Properties keep only `auth.session.<sessionId>` =
 * `{email, device, created, lastUsed, epoch, hash}` where `hash` is base64(SHA-256(secret)), so
 * reading the properties (sheet editors can) gives no usable token. Records are about 250 bytes;
 * at most `MAX_SESSIONS` are kept (well inside the 500 KB store, 9 KB per value).
 *
 * Expiry slides: a session dies after `AUTH_SESSION_IDLE_DAYS` (default 180) without use, and
 * optionally `AUTH_SESSION_MAX_DAYS` after sign-in (default 0 = no cap). Bumping `AUTH_EPOCH`
 * signs out every device.
 */
import type { AuthRole } from "@budget/shared";
import { ApiError } from "./api-error";
import { resolveRole } from "./access";
import { constantTimeEquals } from "./auth";
import { tryWithScriptLock, withScriptLock } from "../util/lock.util";

/** How long session writes wait for the script lock */
const SESSION_LOCK_TRY_MS = 10000;

const busy = () => {
  throw new ApiError("busy", "Sign-in is busy. Try again.");
};

export const SESSION_PREFIX = "auth.session.";
export const EPOCH_PROPERTY = "AUTH_EPOCH";
export const IDLE_DAYS_PROPERTY = "AUTH_SESSION_IDLE_DAYS";
export const MAX_DAYS_PROPERTY = "AUTH_SESSION_MAX_DAYS";

/** Most sessions kept; the least recently used are dropped beyond this */
export const MAX_SESSIONS = 100;
const DEFAULT_IDLE_DAYS = 180;
const DAY_MS = 24 * 60 * 60 * 1000;
/** `lastUsed` is written at most this often per session, to save property writes */
const TOUCH_INTERVAL_MS = 60 * 60 * 1000;
const DEVICE_MAX = 60;

const TOKEN_PATTERN = /^s1\.([0-9a-f-]{36})\.([0-9a-f]{64})$/;

interface SessionRecord {
  email: string;
  device: string;
  created: number;
  lastUsed: number;
  epoch: string;
  hash: string;
}

export interface Principal {
  email: string;
  role: AuthRole;
  sessionId: string;
}

const props = () => PropertiesService.getScriptProperties();

function numberProperty(name: string, fallback: number): number {
  const raw = props().getProperty(name);
  if (raw === null || raw.trim() === "") return fallback;
  const value = Number(raw);
  return Number.isFinite(value) && value >= 0 ? value : fallback;
}

export function getEpoch(): string {
  return props().getProperty(EPOCH_PROPERTY)?.trim() || "1";
}

function hashSecret(secret: string): string {
  return Utilities.base64Encode(
    Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, secret),
  );
}

function readRecord(key: string): SessionRecord | null {
  const raw = props().getProperty(key);
  if (!raw) return null;
  try {
    return JSON.parse(raw) as SessionRecord;
  } catch {
    return null;
  }
}

/** Why a record is dead now, or null while it is alive */
function deadReason(record: SessionRecord, now: number): string | null {
  if (record.epoch !== getEpoch())
    return "This device was signed out. Sign in again.";
  const idleDays = numberProperty(IDLE_DAYS_PROPERTY, DEFAULT_IDLE_DAYS);
  if (idleDays > 0 && now - record.lastUsed > idleDays * DAY_MS)
    return "Your sign-in expired. Sign in again.";
  const maxDays = numberProperty(MAX_DAYS_PROPERTY, 0);
  if (maxDays > 0 && now - record.created > maxDays * DAY_MS)
    return "Your sign-in expired. Sign in again.";
  return null;
}

function sessionKeys(): string[] {
  return props()
    .getKeys()
    .filter((key) => key.startsWith(SESSION_PREFIX));
}

/** Deletes dead records, then the least recently used ones beyond `keep` */
export function pruneSessions(keep = MAX_SESSIONS): void {
  const now = Date.now();
  const alive: { key: string; lastUsed: number }[] = [];
  for (const key of sessionKeys()) {
    const record = readRecord(key);
    if (!record || deadReason(record, now)) props().deleteProperty(key);
    else alive.push({ key, lastUsed: record.lastUsed });
  }
  alive.sort((a, b) => a.lastUsed - b.lastUsed);
  for (const { key } of alive.slice(0, Math.max(0, alive.length - keep)))
    props().deleteProperty(key);
}

/** Stores a new session and returns its token (shown to the client once) */
export function createSession(email: string, device: unknown): string {
  return tryWithScriptLock(
    () => createSessionLocked(email, device),
    busy,
    SESSION_LOCK_TRY_MS,
  );
}

function createSessionLocked(email: string, device: unknown): string {
  // Room for the new one
  pruneSessions(MAX_SESSIONS - 1);
  const id = Utilities.getUuid().toLowerCase();
  const secret = (Utilities.getUuid() + Utilities.getUuid())
    .replace(/-/g, "")
    .toLowerCase();
  const now = Date.now();
  const record: SessionRecord = {
    email,
    device:
      typeof device === "string" ? device.trim().slice(0, DEVICE_MAX) : "",
    created: now,
    lastUsed: now,
    epoch: getEpoch(),
    hash: hashSecret(secret),
  };
  props().setProperty(SESSION_PREFIX + id, JSON.stringify(record));
  return `s1.${id}.${secret}`;
}

const invalid = () =>
  new ApiError(
    "unauthorized",
    "Your sign-in is no longer valid. Sign in again.",
  );

/**
 * Checks a session token and the person's current access. Deletes dead records. Throws
 * `unauthorized` with a reason the app can show
 */
export function verifySession(token: unknown): Principal {
  if (typeof token !== "string") throw invalid();
  const match = TOKEN_PATTERN.exec(token);
  if (!match) throw invalid();
  const [, id, secret] = match;
  const key = SESSION_PREFIX + id;
  const record = readRecord(key);
  if (!record || typeof record.hash !== "string") throw invalid();
  if (!constantTimeEquals(hashSecret(secret), record.hash)) throw invalid();

  const now = Date.now();
  const reason = deadReason(record, now);
  if (reason) {
    props().deleteProperty(key);
    throw new ApiError("unauthorized", reason);
  }
  const role = resolveRole(record.email, false);
  if (!role) {
    props().deleteProperty(key);
    throw new ApiError(
      "unauthorized",
      `${record.email} is no longer shared on this budget. Sign in again with a shared account.`,
    );
  }
  if (now - record.lastUsed >= TOUCH_INTERVAL_MS)
    touchSession(key, record, now);
  return { email: record.email, role, sessionId: id };
}

/**
 * Writes `lastUsed` under the script lock after re-reading the record, so a sign-out that landed
 * since it was read is never undone. Throws `unauthorized` when the session is gone. Skips the
 * write (it is only bookkeeping) when the lock is busy
 */
function touchSession(key: string, read: SessionRecord, now: number): void {
  tryWithScriptLock(
    () => {
      const current = readRecord(key);
      if (
        !current ||
        current.hash !== read.hash ||
        current.epoch !== getEpoch()
      )
        throw invalid();
      current.lastUsed = now;
      props().setProperty(key, JSON.stringify(current));
    },
    () => undefined,
    SESSION_LOCK_TRY_MS,
  );
}

export function revokeSession(sessionId: string): void {
  tryWithScriptLock(
    () => props().deleteProperty(SESSION_PREFIX + sessionId),
    busy,
    SESSION_LOCK_TRY_MS,
  );
}

/** Signs out every device: bumps `AUTH_EPOCH` and deletes all session records */
export function revokeAllSessions(): void {
  withScriptLock(revokeAllSessionsLocked);
}

function revokeAllSessionsLocked(): void {
  const current = Number.parseInt(getEpoch(), 10);
  props().setProperty(
    EPOCH_PROPERTY,
    String(Number.isFinite(current) ? current + 1 : 2),
  );
  for (const key of sessionKeys()) props().deleteProperty(key);
}
