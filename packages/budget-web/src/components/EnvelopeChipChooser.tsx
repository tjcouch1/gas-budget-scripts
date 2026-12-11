import type { EnvelopeRowDto } from "@budget/shared";
import { REMAIN_INDEX } from "../lib/rows.ts";
import {
  getEnvelopeExpanded,
  getRecentEnvelopesForName,
  recordRecentEnvelope,
  setEnvelopeExpanded,
  useEnvelopeChipValues,
} from "../lib/preferences.ts";
import { ChipChooser } from "./ChipChooser.tsx";

/** `Remain Cumul` is column 5 of the envelope table, i.e. index 4 of `display`/`values`. */
export const REMAIN_CUMUL_INDEX = 4;

/** One balance line under an envelope chip's name. */
function Balance({
  envelope,
  index,
  selected,
}: {
  envelope: EnvelopeRowDto;
  index: number;
  selected: boolean;
}) {
  const display = envelope.display[index] ?? "";
  const value = envelope.values[index] ?? null;
  if (!display) return null;
  return (
    <span
      className={`text-right text-2xs ${
        value !== null && value < 0
          ? selected
            ? "text-red-200"
            : "text-red-600"
          : "opacity-70"
      }`}
    >
      {display}
    </span>
  );
}

/**
 * The Envelope chooser shared by the transaction sheet and the new-expense
 * sheet: each pill shows the envelope's balance under its name (the
 * cumulative remaining value, this sheet's remaining value, or both, per the
 * Settings preference), choices are recorded as recently used, and (with
 * `follow`) the expanded state is the saved per-device preference.
 */
export function EnvelopeChipChooser({
  value,
  options,
  layoutOptions,
  envelopes,
  onSelect,
  disabled,
  follow = false,
  inline = false,
  name,
}: {
  value: string;
  /** Recently-used order, shown while collapsed. */
  options: string[];
  /** The sheet's layout order, shown while expanded. */
  layoutOptions?: string[] | null;
  envelopes: EnvelopeRowDto[] | null;
  onSelect: (value: string) => void;
  disabled?: boolean;
  /** Start in, and write toggles to, the saved expanded preference. */
  follow?: boolean;
  /** Titleless and always collapsed (the expanded preference is ignored), for use inside a list row. */
  inline?: boolean;
  /**
   * The transaction's name: its recent envelopes (shared by names with the same part before
   * " | ") come first while collapsed, and choices are recorded under it.
   */
  name?: string;
}) {
  const [chipValues] = useEnvelopeChipValues();
  const indexes =
    chipValues === "both"
      ? [REMAIN_INDEX, REMAIN_CUMUL_INDEX]
      : chipValues === "remaining"
        ? [REMAIN_INDEX]
        : [REMAIN_CUMUL_INDEX];
  const ownRecents = name ? getRecentEnvelopesForName(name) : [];
  const ordered =
    ownRecents.length === 0
      ? options
      : [
          ...ownRecents.filter((r) => options.includes(r)),
          ...options.filter((o) => !ownRecents.includes(o)),
        ];
  return (
    <ChipChooser
      label="Envelope"
      options={ordered}
      expandedOptions={layoutOptions ?? undefined}
      value={value}
      onSelect={(v) => {
        recordRecentEnvelope(v, name);
        onSelect(v);
      }}
      disabled={disabled}
      hideHeader={inline}
      defaultExpanded={!inline && follow && getEnvelopeExpanded()}
      onExpandedChange={follow && !inline ? setEnvelopeExpanded : undefined}
      renderExtra={(option, selected) => {
        const envelope = envelopes?.find((e) => e.name === option);
        if (!envelope) return null;
        return indexes.map((index) => (
          <Balance
            key={index}
            envelope={envelope}
            index={index}
            selected={selected}
          />
        ));
      }}
    />
  );
}
