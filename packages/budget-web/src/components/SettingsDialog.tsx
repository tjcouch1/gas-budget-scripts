import {
  APP_LINK_WARNING,
  shortDeploymentId,
  type AuthConfigDto,
} from "@budget/shared";
import { ApiError } from "../api/client.ts";
import { gasUrlFromAppLink } from "../auth/google-sign-in.ts";
import { buildFeedbackUrl } from "../lib/feedback.ts";
import { useEffect, useRef, useState } from "react";
import { validateGasUrl } from "../crypto/credential-vault.ts";
import type { Account, Services } from "../services.ts";
import {
  useEnvelopeChipValues,
  useInlineEnvelopeChips,
  type EnvelopeChipValues,
} from "../lib/preferences.ts";
import { useTestingMode } from "../lib/testing-mode.ts";
import { AppLinkWarningDialog } from "./AppLinkWarningDialog.tsx";
import { Button, Dialog, inputClass } from "./ui.tsx";

const normalizeUrl = (url: string) => url.trim().replace(/\/+$/, "");

/** An error's text; one that never reached the script also gets its likely causes */
function connectionErrorText(error: unknown): string {
  const text = (error as Error).message;
  return error instanceof ApiError && error.code === "network"
    ? `Could not reach this web app URL. Likely causes: the URL is wrong or is not a current deployment (copy it from Deploy > Manage deployments in your sheet's Apps Script), the deployment's access is not "Anyone", or this device is offline. (${text})`
    : text;
}

type Message = { kind: "ok" | "error"; text: string } | null;

/**
 * Connection settings. The saved key or session is never shown or pre-filled: the inputs
 * start empty and plaintext only lives in this form while it is being typed. "Sign in with
 * Google" appears when the budget's script accepts it (`getAuthConfig`); the API key field is
 * hidden when it accepts only Google.
 */
export function SettingsDialog({
  services,
  onClose,
  onOpenVariables,
  onChanged,
  autoCloseOnConnect = false,
  initialUrl,
}: {
  services: Services;
  onClose: () => void;
  /** Opens the Customize variables dialog (the caller closes Settings). */
  onOpenVariables: () => void;
  /** May resolve to whether the saved connection works (true loads data). */
  onChanged: () => void | Promise<boolean>;
  /** Close the dialog ~2 seconds after a save that connects successfully. */
  autoCloseOnConnect?: boolean;
  /** Web app URL from an app link (`#gas=`), pre-filled. */
  initialUrl?: string;
}) {
  const closeTimer = useRef<ReturnType<typeof setTimeout> | undefined>(
    undefined,
  );
  useEffect(() => () => clearTimeout(closeTimer.current), []);
  const [url, setUrl] = useState(initialUrl ?? "");
  const [apiKey, setApiKey] = useState("");
  const [saved, setSaved] = useState(false);
  const [busy, setBusy] = useState(false);
  const [message, setMessage] = useState<Message>(null);
  const [testingMode, setTestingMode] = useTestingMode();
  const [inlineChips, setInlineChips] = useInlineEnvelopeChips();
  // Number of unsynced changes that switching sheets would discard (awaiting a second click).
  const [discardCount, setDiscardCount] = useState<number | null>(null);

  const [account, setAccount] = useState<Account | null>(null);
  // Sign-in methods of the typed URL's budget (or the saved one's); null while unknown
  const [authConfig, setAuthConfig] = useState<AuthConfigDto | null>(null);

  // Why the typed URL's budget did not answer (without it, a Google-only budget shows no button)
  const [urlProblem, setUrlProblem] = useState<string | null>(null);
  // A pasted app link names a different script than the saved one: waiting for a decision
  const [linkWarning, setLinkWarning] = useState<{
    current: string;
    proposedUrl: string;
  } | null>(null);

  // Short ID of the saved script (`…abc123`); the decrypted URL itself is not kept
  const [savedShortId, setSavedShortId] = useState<string | null>(null);

  useEffect(() => {
    void services.vault.hasCredentials().then(setSaved);
    void services.getAccount().then(setAccount);
    void services.vault
      .load()
      .catch(() => null)
      .then((saved) =>
        setSavedShortId(saved ? shortDeploymentId(saved.gasWebAppUrl) : null),
      );
  }, [services]);

  const typedUrl = validateGasUrl(url) ? url.trim() : null;
  // The script that Sign in and Save would use
  const shownShortId = typedUrl ? shortDeploymentId(typedUrl) : savedShortId;
  useEffect(() => {
    let cancelled = false;
    setAuthConfig(null);
    setUrlProblem(null);
    if (!typedUrl && !saved) return;
    services
      .getAuthConfig(typedUrl ?? undefined)
      .then((config) => {
        if (!cancelled) setAuthConfig(config);
      })
      .catch((e: unknown) => {
        // Unknown (offline, older server): show the API key form as before
        if (
          !cancelled &&
          typedUrl &&
          e instanceof ApiError &&
          (e.code === "network" || e.code === "bad_response")
        )
          setUrlProblem(connectionErrorText(e));
      });
    return () => {
      cancelled = true;
    };
  }, [services, typedUrl, saved]);
  const showApiKey = authConfig === null || authConfig.apiKey;

  const candidate = { gasWebAppUrl: url, apiKey };

  /** Typing or pasting in the URL field: a whole app link is replaced by the URL inside it. */
  async function changeUrl(text: string) {
    setUrl(text);
    setDiscardCount(null);
    const linked = gasUrlFromAppLink(text);
    if (!linked) return;
    // As when an app link is opened: replacing a saved script needs an explicit confirm, since a
    // crafted link could send the sign-in to someone else's script.
    const has = await services.vault.hasCredentials();
    const previous = has
      ? ((await services.vault.load().catch(() => null))?.gasWebAppUrl ?? null)
      : null;
    if (
      has &&
      (previous === null || normalizeUrl(previous) !== normalizeUrl(linked))
    ) {
      setUrl("");
      setLinkWarning({
        current:
          (previous && shortDeploymentId(previous)) ?? "your saved script",
        proposedUrl: linked,
      });
    } else setUrl(linked);
  }

  async function test() {
    setBusy(true);
    setMessage(null);
    try {
      const state = await services.testConnection(candidate);
      setMessage({
        kind: "ok",
        text: `Connected. ${state.sheets.length} pay-period sheet${state.sheets.length === 1 ? "" : "s"} found.`,
      });
    } catch (e) {
      setMessage({ kind: "error", text: connectionErrorText(e) });
    } finally {
      setBusy(false);
    }
  }

  /**
   * Switching to another sheet: cached rows, queued edits and conflicts belong to the old one.
   * Returns false when the person must confirm discarding unsynced changes first.
   */
  async function confirmSwitch(newUrl: string): Promise<boolean> {
    // Plaintext only lives in this function scope.
    const previous = await services.vault.load().catch(() => null);
    if (
      previous &&
      normalizeUrl(previous.gasWebAppUrl) !== normalizeUrl(newUrl)
    ) {
      const snap = services.engine.getSnapshot();
      const unsynced = snap.queue.length + snap.conflicts.length;
      if (unsynced > 0 && discardCount === null) {
        setDiscardCount(unsynced);
        return false;
      }
      await services.clearLocalData();
    }
    setDiscardCount(null);
    return true;
  }

  async function signInWithGoogle() {
    setBusy(true);
    setMessage(null);
    try {
      const target =
        typedUrl ??
        (await services.vault.load().catch(() => null))?.gasWebAppUrl;
      if (!target) throw new Error("Enter the web app URL first.");
      if (!(await confirmSwitch(target))) return;
      // Leaves the app: Google's page, then back to the app root
      services.navigate(await services.signIn.start(target));
    } catch (e) {
      setMessage({ kind: "error", text: connectionErrorText(e) });
    } finally {
      setBusy(false);
    }
  }

  async function signOut() {
    setBusy(true);
    try {
      await services.signOut();
      setAccount(null);
      setSaved(false);
      setSavedShortId(null);
      setMessage({ kind: "ok", text: "Signed out on this device." });
      onChanged();
    } finally {
      setBusy(false);
    }
  }

  async function save() {
    setBusy(true);
    setMessage(null);
    try {
      if (!(await confirmSwitch(url))) return;
      await services.vault.save(candidate);
      setSavedShortId(shortDeploymentId(url));
      // Ask the browser not to evict our storage (important on iOS Safari).
      if (services.vault.persistent) void navigator.storage?.persist?.();
      setUrl("");
      setApiKey("");
      setSaved(true);
      setAccount({ method: "apiKey" });
      setMessage({
        kind: "ok",
        text: services.vault.persistent
          ? "Saved (encrypted on this device)."
          : "Connected for this session only. Nothing was saved on this device.",
      });
      const connected = await onChanged();
      if (connected === true && autoCloseOnConnect) {
        setMessage({ kind: "ok", text: "Saved. Connected." });
        clearTimeout(closeTimer.current);
        closeTimer.current = setTimeout(onClose, 2000);
      }
    } catch (e) {
      setMessage({ kind: "error", text: connectionErrorText(e) });
    } finally {
      setBusy(false);
    }
  }

  async function forget() {
    await services.clearLocalData();
    await services.vault.forget();
    setDiscardCount(null);
    setSaved(false);
    setSavedShortId(null);
    setAccount(null);
    setMessage({
      kind: "ok",
      text: services.vault.persistent
        ? "Credentials removed from this device."
        : "Credentials removed from this session.",
    });
    onChanged();
  }

  async function clearData() {
    await services.clearLocalData();
    setMessage({ kind: "ok", text: "Cached budget data cleared." });
  }

  return (
    <>
      <Dialog
        title="Connection settings"
        // Escape on the warning closes only the warning
        onClose={linkWarning ? () => {} : onClose}
      >
        <form
          className="space-y-3"
          onSubmit={(e) => {
            e.preventDefault();
            void save();
          }}
        >
          {!services.vault.persistent && (
            <div
              role="alert"
              className="rounded-lg border border-amber-400 bg-amber-50 p-3 text-sm text-amber-900 dark:border-amber-600 dark:bg-amber-950 dark:text-amber-200"
            >
              <p className="font-semibold">This page is not a secure context</p>
              <p>
                Browsers only allow encryption on HTTPS pages and on localhost.
                Here your URL and API key are kept in memory for this session
                only: they are not saved and must be entered again each time the
                page reloads. Use the HTTPS (GitHub Pages) address or localhost
                instead to save them encrypted.
              </p>
            </div>
          )}
          {account?.method === "google" && (
            <div className="flex flex-wrap items-center justify-between gap-2 rounded-lg bg-slate-100 p-3 text-sm dark:bg-slate-800">
              <span>
                Signed in as {account.email ?? "a Google account"}
                {account.role ? ` (${account.role})` : ""}
              </span>
              <Button onClick={() => void signOut()} disabled={busy}>
                Sign out this device
              </Button>
            </div>
          )}
          <p className="text-sm text-slate-600 dark:text-slate-400">
            {saved
              ? services.vault.persistent
                ? "Credentials are saved on this device. Enter new values to replace them."
                : "Credentials are held in memory for this session. Enter new values to replace them."
              : 'Enter the web app URL from your Apps Script deployment (or paste the link from "Get app link"), then sign in with Google (or enter the API key).'}
          </p>
          <label className="block text-sm font-medium">
            Web app URL
            <input
              className={`${inputClass} mt-1`}
              type="url"
              autoComplete="off"
              spellCheck={false}
              placeholder="https://script.google.com/macros/s/<deployment-id>/exec"
              value={url}
              onChange={(e) => void changeUrl(e.target.value)}
            />
          </label>
          {shownShortId && (
            <p
              data-testid="script-id"
              className="text-xs text-slate-600 dark:text-slate-400"
            >
              Budget script ID: <strong>{shownShortId}</strong>. It must match
              the ID that &quot;Get app link&quot; shows in your own budget
              sheet.
            </p>
          )}
          {authConfig?.google && (
            <div data-testid="sign-in-area" className="space-y-2">
              <Button
                variant="primary"
                onClick={() => void signInWithGoogle()}
                disabled={busy}
              >
                Sign in with Google
              </Button>
              {shownShortId && (
                <p className="text-sm">
                  Signs in to budget script <strong>{shownShortId}</strong>.
                </p>
              )}
              <p className="rounded-lg border border-amber-400 bg-amber-50 p-2 text-sm font-semibold text-amber-900 dark:border-amber-600 dark:bg-amber-950 dark:text-amber-200">
                {APP_LINK_WARNING}
              </p>
            </div>
          )}
          {showApiKey && (
            <label className="block text-sm font-medium">
              API key
              <input
                className={`${inputClass} mt-1`}
                type="password"
                autoComplete="off"
                spellCheck={false}
                placeholder={saved ? "•••••••• (saved)" : ""}
                value={apiKey}
                onChange={(e) => setApiKey(e.target.value)}
              />
            </label>
          )}
          {discardCount !== null && (
            <p role="alert" className="text-sm text-red-600">
              {discardCount} unsynced change{discardCount === 1 ? "" : "s"} from
              the old sheet will be discarded.
            </p>
          )}
          {urlProblem && message?.kind !== "error" && (
            <p role="alert" className="text-sm wrap-anywhere text-red-600">
              {urlProblem}
            </p>
          )}
          {message && (
            <p
              role={message.kind === "error" ? "alert" : "status"}
              className={`text-sm wrap-anywhere ${message.kind === "error" ? "text-red-600" : "text-emerald-700 dark:text-emerald-400"}`}
            >
              {message.text}
            </p>
          )}
          {showApiKey && (
            <div className="flex flex-wrap gap-2">
              <Button variant="primary" type="submit" disabled={busy}>
                {discardCount !== null ? "Discard and switch" : "Save"}
              </Button>
              <Button
                onClick={() => void test()}
                disabled={busy || !url || !apiKey}
              >
                Test connection
              </Button>
            </div>
          )}
        </form>
        <label className="flex items-start gap-2 text-sm">
          <input
            type="checkbox"
            className="mt-1"
            checked={testingMode}
            onChange={(e) => setTestingMode(e.target.checked)}
          />
          <span>
            Testing mode: import receipts without marking them in Gmail
            <span className="block text-xs text-slate-500">
              Unmarked receipts are imported again on the next import, so rows
              may duplicate.
            </span>
          </span>
        </label>
        <label className="mt-3 flex items-start gap-2 text-sm">
          <input
            type="checkbox"
            className="mt-1"
            checked={inlineChips}
            onChange={(e) => setInlineChips(e.target.checked)}
          />
          <span>
            Choose envelopes with chips instead of the dropdown
            <span className="block text-xs text-slate-500">
              Rows missing an envelope in the list show a scrolling row of
              envelope chips under the transaction.
            </span>
          </span>
        </label>
        <EnvelopeChipValuesSetting />
        <hr className="my-4 border-slate-200 dark:border-slate-700" />
        <div className="mb-3">
          <Button
            onClick={onOpenVariables}
            disabled={!saved}
            title={
              saved
                ? undefined
                : "Save your connection first; the variables are loaded from the sheet."
            }
          >
            Customize variables
          </Button>
        </div>
        <div className="flex flex-wrap gap-2">
          <Button
            variant="danger"
            onClick={() => void forget()}
            disabled={!saved}
          >
            Forget credentials
          </Button>
          <Button onClick={() => void clearData()}>Clear local data</Button>
        </div>
        <p className="mt-4 flex gap-4 text-xs text-slate-500">
          <a
            className="underline"
            href={buildFeedbackUrl()}
            target="_blank"
            rel="noopener noreferrer"
          >
            Send feedback
          </a>
          <a
            className="underline"
            href="./licenses.html"
            target="_blank"
            rel="noreferrer"
          >
            Open source licenses
          </a>
        </p>
      </Dialog>
      {linkWarning && (
        <AppLinkWarningDialog
          current={linkWarning.current}
          proposed={
            shortDeploymentId(linkWarning.proposedUrl) ??
            linkWarning.proposedUrl
          }
          onKeep={() => setLinkWarning(null)}
          onReplace={() => {
            setUrl(linkWarning.proposedUrl);
            setLinkWarning(null);
          }}
        />
      )}
    </>
  );
}

const CHIP_VALUE_CHOICES: { value: EnvelopeChipValues; label: string }[] = [
  { value: "cumulative", label: "Cumulative remaining" },
  { value: "remaining", label: "Remaining (this sheet)" },
  { value: "both", label: "Both" },
];

/** Which balance the envelope chips show under each name (per device). */
function EnvelopeChipValuesSetting() {
  const [chipValues, setChipValues] = useEnvelopeChipValues();
  return (
    <fieldset
      role="radiogroup"
      aria-label="Envelope chip values"
      className="mt-3 text-sm"
    >
      <legend className="mb-1">Envelope chip values</legend>
      <div className="flex flex-wrap gap-x-4 gap-y-1">
        {CHIP_VALUE_CHOICES.map((choice) => (
          <label
            key={choice.value}
            className="flex min-h-11 items-center gap-2"
          >
            <input
              type="radio"
              name="envelope-chip-values"
              checked={chipValues === choice.value}
              onChange={() => setChipValues(choice.value)}
            />
            {choice.label}
          </label>
        ))}
      </div>
    </fieldset>
  );
}
