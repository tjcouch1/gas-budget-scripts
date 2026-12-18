import type { AuthRole } from "@budget/shared";
import type { KeyValueStore } from "./kv-store.ts";

/**
 * Credential vault (AGENTS.md section 1.2, web-plan.md section 4.3).
 *
 * The connection credentials are encrypted with a non-extractable AES-GCM-256
 * CryptoKey kept in IndexedDB. Only { iv, ciphertext } is persisted. Plaintext
 * exists only in the scope of whoever calls `load()` (the API client's request
 * function); it is never held in module state. This protects copied storage
 * dumps, not script running in the page.
 *
 * Exception: crypto.subtle exists only in secure contexts (HTTPS or localhost). Where it is
 * missing (e.g. plain http on a LAN IP) nothing can be encrypted, so the credentials are kept in
 * memory for the page session only and are never written to storage in plaintext.
 *
 * The same key also encrypts a pending Google sign-in (PKCE verifier, state, nonce) while the
 * browser is away at Google; it is deleted once used and ignored after 10 minutes.
 */

/**
 * The connection: the web app URL plus either the shared API key or a Google sign-in session
 * (with the signed-in email and role, for display).
 */
export interface Credentials {
  gasWebAppUrl: string;
  apiKey?: string;
  session?: string;
  email?: string;
  role?: AuthRole;
}

/** A Google sign-in that went to Google and has not come back yet */
export interface PendingSignIn {
  state: string;
  nonce: string;
  verifier: string;
  gasWebAppUrl: string;
  redirectUri: string;
  /** Date.now() when it started */
  createdAt: number;
}

/** Anything that can supply credentials for one request. */
export interface CredentialSource {
  load(): Promise<Credentials | null>;
}

interface EncryptedBlob {
  iv: Uint8Array<ArrayBuffer>;
  ciphertext: ArrayBuffer;
}

const KEY_ID = "credential-key";
const BLOB_ID = "credential-blob";
const PENDING_ID = "pending-sign-in";

export const GAS_URL_PATTERN =
  /^https:\/\/script\.google\.com\/macros\/s\/[A-Za-z0-9_-]+\/exec$/;

export function validateGasUrl(url: string): boolean {
  const trimmed = url.trim();
  if (GAS_URL_PATTERN.test(trimmed)) return true;
  // Local demo backend (packages/budget-scripts-gas/dev). `import.meta.env.DEV` is a build-time
  // constant: production builds drop this branch, so they accept only script.google.com URLs.
  if (import.meta.env.DEV)
    return /^http:\/\/(?:localhost|127\.0\.0\.1):\d+\/macros\/s\/[A-Za-z0-9_-]+\/exec$/.test(
      trimmed,
    );
  return false;
}

export function validateCredentials(credentials: Credentials): void {
  if (!validateGasUrl(credentials.gasWebAppUrl)) {
    throw new Error(
      "The URL must look like https://script.google.com/macros/s/<deployment-id>/exec",
    );
  }
  if (!credentials.session?.trim() && !credentials.apiKey?.trim())
    throw new Error("The API key is required (or sign in with Google).");
}

/** Only the known fields, trimmed; undefined ones are left out */
function cleanCredentials(credentials: Credentials): Credentials {
  const clean: Credentials = { gasWebAppUrl: credentials.gasWebAppUrl.trim() };
  if (credentials.apiKey?.trim()) clean.apiKey = credentials.apiKey.trim();
  if (credentials.session?.trim()) clean.session = credentials.session.trim();
  if (credentials.email) clean.email = credentials.email;
  if (credentials.role) clean.role = credentials.role;
  return clean;
}

/** Whether encrypted persistence is possible here (Web Crypto is secure-context only). */
export function canPersistCredentials(): boolean {
  return (
    typeof globalThis.crypto !== "undefined" &&
    typeof globalThis.crypto.subtle !== "undefined" &&
    typeof globalThis.crypto.subtle.generateKey === "function"
  );
}

export class CredentialVault implements CredentialSource {
  /** False in an insecure context: credentials then live in memory for this session only. */
  readonly persistent: boolean;
  private sessionCredentials: Credentials | null = null;
  private pendingSignIn: PendingSignIn | null = null;

  constructor(
    private readonly store: KeyValueStore,
    options?: { persistent?: boolean },
  ) {
    this.persistent = options?.persistent ?? canPersistCredentials();
  }

  private async getOrCreateKey(): Promise<CryptoKey> {
    const existing = await this.store.get<CryptoKey>(KEY_ID);
    if (existing) return existing;
    const key = await crypto.subtle.generateKey(
      { name: "AES-GCM", length: 256 },
      false, // non-extractable
      ["encrypt", "decrypt"],
    );
    await this.store.set(KEY_ID, key);
    return key;
  }

  private async encrypt(id: string, value: unknown): Promise<void> {
    const key = await this.getOrCreateKey();
    const iv = crypto.getRandomValues(new Uint8Array(12));
    const plaintext = new TextEncoder().encode(JSON.stringify(value));
    const ciphertext = await crypto.subtle.encrypt(
      { name: "AES-GCM", iv },
      key,
      plaintext,
    );
    const blob: EncryptedBlob = { iv, ciphertext };
    await this.store.set(id, blob);
  }

  /** Decrypts in memory; null when missing or unreadable */
  private async decrypt(id: string): Promise<unknown> {
    const blob = await this.store.get<EncryptedBlob>(id);
    const key = await this.store.get<CryptoKey>(KEY_ID);
    if (!blob || !key) return null;
    try {
      const plaintext = await crypto.subtle.decrypt(
        { name: "AES-GCM", iv: blob.iv },
        key,
        blob.ciphertext,
      );
      return JSON.parse(new TextDecoder().decode(plaintext)) as unknown;
    } catch {
      return null;
    }
  }

  async save(credentials: Credentials): Promise<void> {
    validateCredentials(credentials);
    const clean = cleanCredentials(credentials);
    if (!this.persistent) {
      this.sessionCredentials = clean;
      return;
    }
    await this.encrypt(BLOB_ID, clean);
  }

  async hasCredentials(): Promise<boolean> {
    if (!this.persistent) return this.sessionCredentials !== null;
    return (await this.store.get(BLOB_ID)) !== undefined;
  }

  /** Decrypts in memory. Callers must not retain the result beyond their request. */
  async load(): Promise<Credentials | null> {
    if (!this.persistent)
      return this.sessionCredentials && { ...this.sessionCredentials };
    const parsed = (await this.decrypt(BLOB_ID)) as Partial<Credentials> | null;
    if (
      !parsed ||
      typeof parsed.gasWebAppUrl !== "string" ||
      (typeof parsed.apiKey !== "string" && typeof parsed.session !== "string")
    )
      return null;
    return cleanCredentials(parsed as Credentials);
  }

  async savePending(pending: PendingSignIn): Promise<void> {
    if (!this.persistent) {
      this.pendingSignIn = { ...pending };
      return;
    }
    await this.encrypt(PENDING_ID, pending);
  }

  async loadPending(): Promise<PendingSignIn | null> {
    if (!this.persistent)
      return this.pendingSignIn && { ...this.pendingSignIn };
    const parsed = (await this.decrypt(PENDING_ID)) as PendingSignIn | null;
    return parsed && typeof parsed.verifier === "string" ? parsed : null;
  }

  async clearPending(): Promise<void> {
    this.pendingSignIn = null;
    if (this.persistent) await this.store.delete(PENDING_ID);
  }

  async forget(): Promise<void> {
    this.sessionCredentials = null;
    this.pendingSignIn = null;
    if (!this.persistent) return;
    await this.store.delete(BLOB_ID);
    await this.store.delete(PENDING_ID);
    await this.store.delete(KEY_ID);
  }
}
