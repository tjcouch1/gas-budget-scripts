import type {
  AuthConfigDto,
  AuthRole,
  PayPeriodStateDto,
} from "@budget/shared";
import {
  type CallApi,
  createApiClient,
  createPublicApiClient,
} from "./api/client.ts";
import {
  CredentialVault,
  type Credentials,
  validateCredentials,
} from "./crypto/credential-vault.ts";
import { IdbKeyValueStore, type KeyValueStore } from "./crypto/kv-store.ts";
import { GoogleSignIn } from "./auth/sign-in.ts";
import { SyncEngine } from "./sync/engine.ts";
import { storageName } from "./lib/site.ts";

/** IndexedDB database names (namespaced per site, see lib/site.ts). */
export const VAULT_DB_NAME = storageName("budget-vault");
export const CACHE_DB_NAME = storageName("budget-cache");

/** How this device is connected (never includes the key or the session itself). */
export type Account =
  { method: "google"; email?: string; role?: AuthRole } | { method: "apiKey" };

export interface Services {
  engine: SyncEngine;
  /** Authenticated API client (used by the Customize variables dialog). */
  api: CallApi;
  vault: CredentialVault;
  /** Google sign-in (redirect + PKCE). */
  signIn: GoogleSignIn;
  /** Calls getState with credentials that have not been saved yet. */
  testConnection(candidate: Credentials): Promise<PayPeriodStateDto>;
  /** Which sign-in methods a web app URL (default: the saved one) accepts; null when none is saved. */
  getAuthConfig(gasWebAppUrl?: string): Promise<AuthConfigDto | null>;
  getAccount(): Promise<Account | null>;
  /** Ends this device's Google session on the server (best effort) and forgets it here. */
  signOut(): Promise<void>;
  /** Sends the whole window to a URL (Google's sign-in page). */
  navigate(url: string): void;
  /** Called after credentials are saved or forgotten so the app can re-sync. */
  clearLocalData(): Promise<void>;
}

export function createServices(options?: {
  vaultStore?: KeyValueStore;
  cacheStore?: KeyValueStore;
  fetchImpl?: typeof fetch;
  navigate?: (url: string) => void;
}): Services {
  const vaultStore = options?.vaultStore ?? new IdbKeyValueStore(VAULT_DB_NAME);
  const cacheStore = options?.cacheStore ?? new IdbKeyValueStore(CACHE_DB_NAME);
  const vault = new CredentialVault(vaultStore);
  const callApi = createApiClient({
    credentials: vault,
    fetchImpl: options?.fetchImpl,
  });
  const callPublic = createPublicApiClient({ fetchImpl: options?.fetchImpl });
  const engine = new SyncEngine({ callApi, store: cacheStore });
  const signIn = new GoogleSignIn(vault, callPublic, () =>
    engine.clearLocalData(),
  );
  return {
    engine,
    api: callApi,
    vault,
    signIn,
    async testConnection(candidate) {
      validateCredentials(candidate);
      const trial = createApiClient({
        credentials: { load: () => Promise.resolve(candidate) },
        fetchImpl: options?.fetchImpl,
      });
      const { data } = await trial<PayPeriodStateDto>({ action: "getState" });
      return data;
    },
    async getAuthConfig(gasWebAppUrl) {
      const url =
        gasWebAppUrl ?? (await vault.load().catch(() => null))?.gasWebAppUrl;
      if (!url) return null;
      return signIn.getAuthConfig(url);
    },
    async getAccount() {
      const credentials = await vault.load().catch(() => null);
      if (!credentials) return null;
      if (credentials.session)
        return {
          method: "google",
          email: credentials.email,
          role: credentials.role,
        };
      return { method: "apiKey" };
    },
    async signOut() {
      const credentials = await vault.load().catch(() => null);
      if (credentials?.session) {
        try {
          await callApi({ action: "signOut" });
        } catch {
          // Offline or already invalid: forgetting it here is what matters for this device
        }
      }
      await vault.forget();
    },
    navigate: options?.navigate ?? ((url) => window.location.assign(url)),
    clearLocalData: () => engine.clearLocalData(),
  };
}
