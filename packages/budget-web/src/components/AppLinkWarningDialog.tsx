import { Button, Dialog } from "./ui.tsx";

/**
 * An app link (`#gas=`) named a different budget script than the saved one. A crafted link could
 * send the sign-in to someone else's script, so keeping the current one is the default (focused,
 * Enter, Escape) and replacing needs an explicit click.
 */
export function AppLinkWarningDialog({
  current,
  proposed,
  onKeep,
  onReplace,
}: {
  /** Short ID of the saved script (`…abc123`) */
  current: string;
  /** Short ID of the script in the link */
  proposed: string;
  onKeep: () => void;
  onReplace: () => void;
}) {
  return (
    <Dialog
      title="This link points to a different budget script"
      role="alertdialog"
      onClose={onKeep}
    >
      <div className="space-y-3 text-sm">
        <p className="rounded-lg border border-red-400 bg-red-50 p-3 text-red-900 dark:border-red-700 dark:bg-red-950 dark:text-red-200">
          This link points to a <strong>DIFFERENT</strong> budget script than
          the one you use ({current} → {proposed}). Only continue if you got
          this link directly from your own budget sheet&apos;s &quot;Get app
          link&quot;. A wrong link can let someone act as you.
        </p>
        <div className="flex flex-wrap gap-2">
          <Button variant="primary" autoFocus onClick={onKeep}>
            Keep my current script
          </Button>
          <Button variant="danger" onClick={onReplace}>
            Replace with the new script
          </Button>
        </div>
      </div>
    </Dialog>
  );
}
