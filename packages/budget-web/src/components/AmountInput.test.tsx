import { useState } from "react";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { act, render, screen, waitFor } from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import { stubTouchDevice } from "../test/media.ts";
import { AmountInput, hasFormulaChars } from "./AmountInput.tsx";

function Harness({ initial = "" }: { initial?: string }) {
  const [value, setValue] = useState(initial);
  return (
    <AmountInput
      aria-label="Amount"
      value={value}
      onChange={(e) => setValue(e.target.value)}
    />
  );
}
const input = () => screen.getByLabelText("Amount") as HTMLInputElement;
const button = () =>
  screen.queryByRole("button", { name: "Use full keyboard" });

describe("hasFormulaChars", () => {
  it("allows digits, one dot and a leading minus only", () => {
    for (const v of ["", "12", "12.34", "-5", "-.5", " 7 "])
      expect(hasFormulaChars(v)).toBe(false);
    for (const v of ["1+2", "2*3", "4/2", "(3)", "5-3", "1.2.3", "--1", "a"])
      expect(hasFormulaChars(v)).toBe(true);
  });
});

describe("AmountInput", () => {
  beforeEach(() => void stubTouchDevice());
  afterEach(() => vi.unstubAllGlobals());

  it("uses the decimal keyboard with a full-keyboard button", () => {
    render(<Harness initial="12.34" />);
    expect(input()).toHaveAttribute("inputmode", "decimal");
    expect(button()).toHaveTextContent("ƒx");
  });

  it("opens in text mode, without the button, when it already holds a formula", async () => {
    const user = userEvent.setup();
    render(<Harness initial="4.23*2+3" />);
    expect(input()).toHaveAttribute("inputmode", "text");
    expect(button()).toBeNull();
    await user.click(input());
    expect(input()).toHaveAttribute("inputmode", "text");
    expect(button()).toBeNull();
  });

  it("a leading minus alone keeps decimal; a second minus means formula", () => {
    const { unmount } = render(<Harness initial="-5" />);
    expect(input()).toHaveAttribute("inputmode", "decimal");
    unmount();
    render(<Harness initial="5-3" />);
    expect(input()).toHaveAttribute("inputmode", "text");
  });

  it("the button switches to text, keeps focus and the cursor, and hides itself", async () => {
    const user = userEvent.setup();
    render(<Harness initial="12.34" />);
    await user.click(input());
    input().setSelectionRange(2, 2);
    await user.click(button()!);
    await waitFor(() => expect(input()).toHaveAttribute("inputmode", "text"));
    await waitFor(() => expect(input()).toHaveFocus());
    expect(input().selectionStart).toBe(2);
    expect(input().selectionEnd).toBe(2);
    expect(button()).toBeNull();
  });

  it("returns to decimal on blur when the content has no formula", async () => {
    const user = userEvent.setup();
    render(
      <>
        <Harness initial="12.34" />
        <button>elsewhere</button>
      </>,
    );
    await user.click(input());
    await user.click(button()!);
    await waitFor(() => expect(input()).toHaveFocus());
    await user.click(screen.getByText("elsewhere"));
    expect(input()).toHaveAttribute("inputmode", "decimal");
    expect(button()).not.toBeNull();
  });

  it("stays in text mode after blur when a formula was typed", async () => {
    const user = userEvent.setup();
    render(
      <>
        <Harness initial="12" />
        <button>elsewhere</button>
      </>,
    );
    await user.click(input());
    await user.click(button()!);
    await waitFor(() => expect(input()).toHaveFocus());
    await user.type(input(), "+3");
    await user.click(screen.getByText("elsewhere"));
    expect(input()).toHaveAttribute("inputmode", "text");
    expect(button()).toBeNull();
  });
});

describe("AmountInput without a touch keyboard", () => {
  afterEach(() => vi.unstubAllGlobals());

  it("has no button and reserves no room for it on a desktop", () => {
    stubTouchDevice(false);
    render(<Harness initial="12.34" />);
    expect(button()).toBeNull();
    expect(input()).not.toHaveClass("pr-12");
    expect(input()).toHaveAttribute("inputmode", "decimal");
  });

  it("has no button when matchMedia is unavailable", () => {
    vi.stubGlobal("matchMedia", undefined);
    render(<Harness initial="12.34" />);
    expect(button()).toBeNull();
    expect(input()).not.toHaveClass("pr-12");
  });

  it("follows changes of the pointer", () => {
    const setTouch = stubTouchDevice(false);
    render(<Harness initial="12.34" />);
    expect(button()).toBeNull();
    act(() => setTouch(true));
    expect(button()).not.toBeNull();
    expect(input()).toHaveClass("pr-12");
    act(() => setTouch(false));
    expect(button()).toBeNull();
  });
});
