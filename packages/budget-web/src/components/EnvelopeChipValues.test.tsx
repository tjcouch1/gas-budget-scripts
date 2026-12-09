import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { render, screen, within } from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import type { EnvelopeRowDto } from "@budget/shared";
import { EnvelopeChipChooser } from "./EnvelopeChipChooser.tsx";
import { setEnvelopeChipValues } from "../lib/preferences.ts";
import { MemoryKeyValueStore } from "../crypto/kv-store.ts";
import { createServices } from "../services.ts";
import { SettingsDialog } from "./SettingsDialog.tsx";

/** Remain (this sheet) differs from Remain Cumul so the tests can tell them apart. */
const envelopes: EnvelopeRowDto[] = [
  {
    name: "Groceries",
    display: [
      "$0",
      "$400.00",
      "$120.00",
      "$280.00",
      "$305.50",
      "",
      "",
      "",
      "",
      "",
    ],
    values: [0, 400, 120, 280, 305.5, null, null, null, null, null],
  },
  {
    name: "Gas",
    display: [
      "$0",
      "$100.00",
      "$130.00",
      "-$30.00",
      "$3.00",
      "",
      "",
      "",
      "",
      "",
    ],
    values: [0, 100, 130, -30, 3, null, null, null, null, null],
  },
];

const chip = (name: string) =>
  screen.getByRole("button", { name: new RegExp(`^${name}`) });

function renderChooser() {
  return render(
    <EnvelopeChipChooser
      value=""
      options={["Groceries", "Gas"]}
      envelopes={envelopes}
      onSelect={() => {}}
    />,
  );
}

describe("envelope chip values", () => {
  beforeEach(() => localStorage.clear());
  afterEach(() => localStorage.clear());

  it("shows the cumulative remaining value by default", () => {
    renderChooser();
    expect(chip("Groceries")).toHaveTextContent("$305.50");
    expect(chip("Groceries")).not.toHaveTextContent("$280.00");
    expect(chip("Gas")).toHaveTextContent("$3.00");
  });

  it("shows this sheet's remaining value when chosen", () => {
    setEnvelopeChipValues("remaining");
    renderChooser();
    expect(chip("Groceries")).toHaveTextContent("$280.00");
    expect(chip("Groceries")).not.toHaveTextContent("$305.50");
    // A negative remaining value stays red
    expect(within(chip("Gas")).getByText("-$30.00")).toHaveClass(
      "text-red-600",
    );
  });

  it("shows both values on their own lines, styled alike", () => {
    setEnvelopeChipValues("both");
    renderChooser();
    const remain = within(chip("Groceries")).getByText("$280.00");
    const cumulative = within(chip("Groceries")).getByText("$305.50");
    expect(cumulative.className).toBe(remain.className);
    // The cumulative value is the third line
    expect(remain.compareDocumentPosition(cumulative)).toBe(
      Node.DOCUMENT_POSITION_FOLLOWING,
    );
  });

  it("left-aligns the envelope name and right-aligns the numbers", () => {
    setEnvelopeChipValues("both");
    renderChooser();
    const button = chip("Groceries");
    expect(within(button).getByText("Groceries")).toHaveClass("text-left");
    expect(within(button).getByText("$280.00")).toHaveClass("text-right");
    expect(within(button).getByText("$305.50")).toHaveClass("text-right");
  });
});

describe("Settings: envelope chip values", () => {
  beforeEach(() => localStorage.clear());

  it("offers the three choices and saves the one picked", async () => {
    const services = createServices({
      vaultStore: new MemoryKeyValueStore(),
      cacheStore: new MemoryKeyValueStore(),
    });
    render(
      <SettingsDialog
        services={services}
        onClose={() => {}}
        onChanged={() => {}}
        onOpenVariables={() => {}}
      />,
    );
    const group = screen.getByRole("radiogroup", {
      name: "Envelope chip values",
    });
    expect(
      within(group).getByRole("radio", { name: /Cumulative remaining/ }),
    ).toBeChecked();
    await userEvent
      .setup()
      .click(within(group).getByRole("radio", { name: /^Both/ }));
    expect(localStorage.getItem("budget.envelopeChipValues")).toBe("both");
    expect(
      within(group).getByRole("radio", { name: /Remaining \(this sheet\)/ }),
    ).not.toBeChecked();
  });
});
