import { describe, expect, it, vi } from "vitest";
import { CredentialVault, validateGasUrl } from "./credential-vault.ts";
import { MemoryKeyValueStore } from "./kv-store.ts";

const URL = "https://script.google.com/macros/s/TEST_DEPLOYMENT-id_1/exec";
const KEY = "super-secret-api-key-value";

interface Blob {
  iv: Uint8Array;
  ciphertext: ArrayBuffer;
}

describe("CredentialVault", () => {
  it("round-trips credentials", async () => {
    const vault = new CredentialVault(new MemoryKeyValueStore());
    expect(await vault.hasCredentials()).toBe(false);
    await vault.save({ gasWebAppUrl: URL, apiKey: KEY });
    expect(await vault.hasCredentials()).toBe(true);
    expect(await vault.load()).toEqual({ gasWebAppUrl: URL, apiKey: KEY });
  });

  it("persists only ciphertext and a non-extractable key", async () => {
    const store = new MemoryKeyValueStore();
    await new CredentialVault(store).save({ gasWebAppUrl: URL, apiKey: KEY });
    const blob = store.data.get("credential-blob") as Blob;
    const bytes = new TextDecoder("latin1").decode(blob.ciphertext);
    expect(bytes).not.toContain(KEY);
    expect(bytes).not.toContain("script.google.com");
    expect(Object.keys(blob).sort()).toEqual(["ciphertext", "iv"]);
    expect(blob.iv.byteLength).toBe(12);

    const key = store.data.get("credential-key") as CryptoKey;
    expect(key.extractable).toBe(false);
    expect(key.algorithm).toMatchObject({ name: "AES-GCM", length: 256 });
    await expect(crypto.subtle.exportKey("raw", key)).rejects.toThrow();
  });

  it("uses a fresh IV for each save", async () => {
    const store = new MemoryKeyValueStore();
    const vault = new CredentialVault(store);
    await vault.save({ gasWebAppUrl: URL, apiKey: KEY });
    const first = Array.from((store.data.get("credential-blob") as Blob).iv);
    await vault.save({ gasWebAppUrl: URL, apiKey: KEY });
    const second = Array.from((store.data.get("credential-blob") as Blob).iv);
    expect(first).not.toEqual(second);
  });

  it("rejects invalid URLs and empty keys", async () => {
    const vault = new CredentialVault(new MemoryKeyValueStore());
    await expect(
      vault.save({
        gasWebAppUrl: "http://script.google.com/macros/s/x/exec",
        apiKey: KEY,
      }),
    ).rejects.toThrow(/URL/);
    await expect(
      vault.save({
        gasWebAppUrl: "https://evil.example.com/macros/s/x/exec",
        apiKey: KEY,
      }),
    ).rejects.toThrow(/URL/);
    await expect(
      vault.save({ gasWebAppUrl: URL, apiKey: "  " }),
    ).rejects.toThrow(/key/);
    expect(await vault.hasCredentials()).toBe(false);
  });

  it("returns null when the ciphertext is tampered with", async () => {
    const store = new MemoryKeyValueStore();
    const vault = new CredentialVault(store);
    await vault.save({ gasWebAppUrl: URL, apiKey: KEY });
    const blob = store.data.get("credential-blob") as Blob;
    new Uint8Array(blob.ciphertext)[0] ^= 0xff;
    expect(await vault.load()).toBeNull();
  });

  it("forget removes both the key and the ciphertext", async () => {
    const store = new MemoryKeyValueStore();
    const vault = new CredentialVault(store);
    await vault.save({ gasWebAppUrl: URL, apiKey: KEY });
    await vault.forget();
    expect(store.data.size).toBe(0);
    expect(await vault.load()).toBeNull();
  });

  it("validates the deployment URL shape", () => {
    expect(validateGasUrl(URL)).toBe(true);
    expect(validateGasUrl(`${URL}?key=1`)).toBe(false);
    expect(validateGasUrl("https://script.google.com/macros/s/abc/dev")).toBe(
      false,
    );
  });

  it("accepts the local demo backend URL in dev builds only", () => {
    // Vitest runs with import.meta.env.DEV = true, like `vite`; `vite build` has it false
    expect(import.meta.env.DEV).toBe(true);
    expect(validateGasUrl("http://localhost:8787/macros/s/demo/exec")).toBe(
      true,
    );
    expect(validateGasUrl("http://127.0.0.1:8787/macros/s/demo/exec")).toBe(
      true,
    );
    expect(validateGasUrl("http://evil.example.com/macros/s/demo/exec")).toBe(
      false,
    );
    expect(validateGasUrl("http://localhost:8787/other/exec")).toBe(false);
  });
});

describe("CredentialVault in an insecure context (no crypto.subtle)", () => {
  it("keeps credentials in memory only and never writes them to storage", async () => {
    const store = new MemoryKeyValueStore();
    const vault = new CredentialVault(store, { persistent: false });
    expect(vault.persistent).toBe(false);
    expect(await vault.hasCredentials()).toBe(false);
    await vault.save({ gasWebAppUrl: URL, apiKey: KEY });
    expect(await vault.hasCredentials()).toBe(true);
    expect(await vault.load()).toEqual({ gasWebAppUrl: URL, apiKey: KEY });
    expect(store.data.size).toBe(0);
    // A new page load (new vault) starts empty
    const reloaded = new CredentialVault(store, { persistent: false });
    expect(await reloaded.hasCredentials()).toBe(false);
    expect(await reloaded.load()).toBeNull();
    await vault.forget();
    expect(await vault.load()).toBeNull();
  });

  it("still validates the credentials", async () => {
    const vault = new CredentialVault(new MemoryKeyValueStore(), {
      persistent: false,
    });
    await expect(
      vault.save({ gasWebAppUrl: "http://192.168.1.5/x", apiKey: KEY }),
    ).rejects.toThrow(/URL must look like/);
  });

  it("detects the missing Web Crypto API", async () => {
    const { canPersistCredentials } = await import("./credential-vault.ts");
    expect(canPersistCredentials()).toBe(true);
    vi.stubGlobal("crypto", { getRandomValues: crypto.getRandomValues });
    try {
      expect(canPersistCredentials()).toBe(false);
      expect(new CredentialVault(new MemoryKeyValueStore()).persistent).toBe(
        false,
      );
    } finally {
      vi.unstubAllGlobals();
    }
  });
});

describe("CredentialVault with a Google session", () => {
  const SESSION = "s1.00000000-0000-4000-8000-000000000001." + "ab".repeat(32);
  const signedIn = {
    gasWebAppUrl: URL,
    session: SESSION,
    email: "editor@example.com",
    role: "editor" as const,
  };

  it("round-trips a session credential and stores it only encrypted", async () => {
    const store = new MemoryKeyValueStore();
    const vault = new CredentialVault(store);
    await vault.save(signedIn);
    expect(await vault.load()).toEqual(signedIn);
    const blob = store.data.get("credential-blob") as Blob;
    const bytes = new TextDecoder("latin1").decode(blob.ciphertext);
    expect(bytes).not.toContain(SESSION);
    expect(bytes).not.toContain("editor@example.com");
  });

  it("still loads credentials saved before Google sign-in ({url, apiKey})", async () => {
    const vault = new CredentialVault(new MemoryKeyValueStore());
    await vault.save({ gasWebAppUrl: URL, apiKey: KEY });
    expect(await vault.load()).toEqual({ gasWebAppUrl: URL, apiKey: KEY });
  });

  it("requires an API key or a session", async () => {
    const vault = new CredentialVault(new MemoryKeyValueStore());
    await expect(vault.save({ gasWebAppUrl: URL })).rejects.toThrow(
      /API key is required/,
    );
  });

  it("keeps the pending sign-in encrypted until it is taken once", async () => {
    const store = new MemoryKeyValueStore();
    const vault = new CredentialVault(store);
    const pending = {
      state: "S".repeat(43),
      nonce: "N".repeat(43),
      verifier: "V".repeat(64),
      gasWebAppUrl: URL,
      redirectUri: "https://app.example.com/",
      createdAt: 1,
    };
    await vault.savePending(pending);
    const raw = JSON.stringify(
      [...store.data.values()].map((v) =>
        v && typeof v === "object" && "ciphertext" in v
          ? new TextDecoder("latin1").decode((v as Blob).ciphertext)
          : v,
      ),
    );
    expect(raw).not.toContain("V".repeat(64));
    expect(await vault.loadPending()).toEqual(pending);
    await vault.clearPending();
    expect(await vault.loadPending()).toBeNull();
  });

  it("forget also drops a pending sign-in", async () => {
    const vault = new CredentialVault(new MemoryKeyValueStore());
    await vault.save(signedIn);
    await vault.savePending({
      state: "S".repeat(43),
      nonce: "N".repeat(43),
      verifier: "V".repeat(64),
      gasWebAppUrl: URL,
      redirectUri: "https://app.example.com/",
      createdAt: 1,
    });
    await vault.forget();
    expect(await vault.load()).toBeNull();
    expect(await vault.loadPending()).toBeNull();
  });

  it("keeps sessions and pending sign-ins in memory only in an insecure context", async () => {
    const store = new MemoryKeyValueStore();
    const vault = new CredentialVault(store, { persistent: false });
    await vault.save(signedIn);
    await vault.savePending({
      state: "S".repeat(43),
      nonce: "N".repeat(43),
      verifier: "V".repeat(64),
      gasWebAppUrl: URL,
      redirectUri: "https://app.example.com/",
      createdAt: 1,
    });
    expect(store.data.size).toBe(0);
    expect(await vault.load()).toEqual(signedIn);
    expect((await vault.loadPending())?.verifier).toBe("V".repeat(64));
  });
});
