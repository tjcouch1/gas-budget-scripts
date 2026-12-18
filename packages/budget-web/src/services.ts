import type { PayPeriodStateDto } from "@budget/shared";
import { type CallApi, createApiClient } from "./api/client.ts";
import {
  CredentialVault,
  type Credentials,
  validateCredentials,
} from "./crypto/credential-vault.ts";
import { IdbKeyValueStore, type KeyValueStore } from "./crypto/kv-store.ts";
import { SyncEngine } from "./sync/engine.ts";
import { storageName } from "./lib/site.ts";

/** IndexedDB database names (namespaced per site, see lib/site.ts). */
export const VAULT_DB_NAME = storageName("budget-vault");
export const CACHE_DB_NAME = storageName("budget-cache");

export interface Services {
  engine: SyncEngine;
  /** Authenticated API client (used by the Customize variables dialog). */
  api: CallApi;
  vault: CredentialVault;
  /** Calls getState with credentials that have not been saved yet. */
  testConnection(candidate: Credentials): Promise<PayPeriodStateDto>;
  /** Called after credentials are saved or forgotten so the app can re-sync. */
  clearLocalData(): Promise<void>;
}

export function createServices(options?: {
  vaultStore?: KeyValueStore;
  cacheStore?: KeyValueStore;
  fetchImpl?: typeof fetch;
}): Services {
  const vaultStore = options?.vaultStore ?? new IdbKeyValueStore(VAULT_DB_NAME);
  const cacheStore = options?.cacheStore ?? new IdbKeyValueStore(CACHE_DB_NAME);
  const vault = new CredentialVault(vaultStore);
  const callApi = createApiClient({
    credentials: vault,
    fetchImpl: options?.fetchImpl,
  });
  const engine = new SyncEngine({ callApi, store: cacheStore });
  return {
    engine,
    api: callApi,
    vault,
    async testConnection(candidate) {
      validateCredentials(candidate);
      const trial = createApiClient({
        credentials: { load: () => Promise.resolve(candidate) },
        fetchImpl: options?.fetchImpl,
      });
      const { data } = await trial<PayPeriodStateDto>({ action: "getState" });
      return data;
    },
    clearLocalData: () => engine.clearLocalData(),
  };
}
