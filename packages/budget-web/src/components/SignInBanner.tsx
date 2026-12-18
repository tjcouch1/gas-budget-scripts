import type { ReactNode } from "react";
import type { SignInOutcome } from "../auth/sign-in.ts";
import { Button } from "./ui.tsx";

/** What Google sign-in is doing after a redirect (or a pending sign-in on start). */
export function SignInBanner({
  outcome,
  busy,
  onFinish,
  onCancel,
  onTryAgain,
  onDismiss,
}: {
  outcome: SignInOutcome;
  busy: boolean;
  onFinish: () => void;
  onCancel: () => void;
  onTryAgain: () => void;
  onDismiss: () => void;
}) {
  const box = (kind: "info" | "error", children: ReactNode) => (
    <div
      role={kind === "error" ? "alert" : "status"}
      className={`mb-3 flex flex-wrap items-center justify-between gap-2 rounded-xl p-3 text-sm ${
        kind === "error" ? "bg-red-100 text-red-900" : "bg-sky-100 text-sky-900"
      }`}
    >
      {children}
    </div>
  );
  switch (outcome.kind) {
    case "signed-in":
      return box(
        "info",
        <>
          <span>
            Signed in as {outcome.email} ({outcome.role}).
          </span>
          <button aria-label="Dismiss" onClick={onDismiss}>
            ×
          </button>
        </>,
      );
    case "waiting":
      return box(
        "info",
        <>
          <span>
            Finishing Google sign-in. If it finished in another window, come
            back here and tap Finish sign-in.
          </span>
          <span className="flex gap-2">
            <Button size="sm" onClick={onFinish} disabled={busy}>
              Finish sign-in
            </Button>
            <Button size="sm" variant="ghost" onClick={onCancel}>
              Cancel
            </Button>
          </span>
        </>,
      );
    case "confirm-handoff":
      return box(
        "info",
        <>
          <span>
            Finish signing in to the Budget app ({outcome.budget})? Continue
            only if you just started signing in from the Budget app.
          </span>
          <span className="flex gap-2">
            <Button
              size="sm"
              variant="primary"
              onClick={onFinish}
              disabled={busy}
            >
              Continue
            </Button>
            <Button size="sm" variant="ghost" onClick={onDismiss}>
              Cancel
            </Button>
          </span>
        </>,
      );
    case "handed-off":
      return box(
        "info",
        <span>Sign-in finished — return to the Budget app.</span>,
      );
    case "try-again":
    case "error":
      return box(
        "error",
        <>
          <span>{outcome.message}</span>
          <span className="flex gap-2">
            <Button size="sm" onClick={onTryAgain}>
              Try again
            </Button>
            <button aria-label="Dismiss" onClick={onDismiss}>
              ×
            </button>
          </span>
        </>,
      );
  }
}
