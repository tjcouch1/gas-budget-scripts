import { beforeEach, describe, expect, it, vi } from "vitest";
import { render, screen, within } from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import { EnvelopeChipChooser } from "./EnvelopeChipChooser.tsx";
import {
  getRecentEnvelopes,
  getRecentEnvelopesForName,
  recordRecentEnvelope,
} from "../lib/preferences.ts";

const OPTIONS = ["Gas", "Groceries", "Household", "Fun"];
const shown = () =>
  within(screen.getByRole("group", { name: "Envelope" }))
    .getAllByRole("button", { pressed: false })
    .map((b) => b.textContent);

function setup(name?: string, onSelect = vi.fn()) {
  render(
    <EnvelopeChipChooser
      options={OPTIONS}
      envelopes={null}
      value=""
      name={name}
      onSelect={onSelect}
      inline
    />,
  );
  return userEvent.setup();
}

describe("EnvelopeChipChooser recents per name", () => {
  beforeEach(() => localStorage.clear());

  it("puts the name's recents first, then the given (global) order", () => {
    recordRecentEnvelope("Fun", "Walmart");
    recordRecentEnvelope("Household", "Walmart | soap");
    setup("walmart | bread");
    expect(shown()).toEqual(["Household", "Fun", "Gas", "Groceries"]);
  });

  it("uses the given order for an unknown name or none", () => {
    recordRecentEnvelope("Fun", "Walmart");
    setup("Somewhere else");
    expect(shown()).toEqual(OPTIONS);
  });

  it("records a choice under the name key and globally", async () => {
    const onSelect = vi.fn();
    const user = setup("Walmart | bread", onSelect);
    await user.click(screen.getByRole("button", { name: "Groceries" }));
    expect(onSelect).toHaveBeenCalledWith("Groceries");
    expect(getRecentEnvelopesForName("Walmart")).toEqual(["Groceries"]);
    expect(getRecentEnvelopes()).toEqual(["Groceries"]);
  });
});
