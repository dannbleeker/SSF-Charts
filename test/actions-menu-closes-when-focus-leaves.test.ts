// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane } from "./helpers/pane-boot";

/**
 * The ⋯ menu closes when focus leaves it, and does not take focus back.
 *
 * Its items are tabindex -1, so a Tab from the focused item moves on to the next control in the page and left the
 * menu hanging open over it (WAI-ARIA menu button: Tab closes the menu). Focus moves inside the menu and button
 * stay open; Escape and a click are the other closers and keep their own rules.
 */
const open = async () => {
  installHost([makeSlide("s1")]);
  await bootPane();
  $("more-actions").click();
  expect($("actions-menu").hidden, "the menu opened").toBe(false);
};
const hidden = () => $("actions-menu").hidden;

describe("the ⋯ menu", () => {
  it("closes when focus moves to a control outside the menu and its button, and leaves focus where it went", async () => {
    await open();
    $("insert").focus();
    expect(hidden(), "menu still open with focus on Insert").toBe(true);
    expect(document.activeElement, "focus was not stolen back").toBe($("insert"));
  });

  it("closes when focus goes into the pane's other fields too", async () => {
    await open();
    $("chart-title").focus();
    expect(hidden()).toBe(true);
    expect(document.activeElement).toBe($("chart-title"));
  });

  it("stays open while focus moves between its own items and its button", async () => {
    await open();
    const items = [...$("actions-menu").querySelectorAll<HTMLButtonElement>("button")].filter(
      (b) => !b.disabled && b.style.display !== "none",
    );
    items[0].focus();
    items[items.length - 1].focus();
    expect(hidden(), "moving between items").toBe(false);
    $("more-actions").focus();
    expect(hidden(), "focus on the ⋯ button itself").toBe(false);
    items[0].focus();
    expect(hidden(), "back into the menu").toBe(false);
  });

  it("stays open when the item that holds focus is disabled out from under it (focus falls to the page)", async () => {
    await open();
    const first = document.activeElement as HTMLButtonElement;
    expect($("actions-menu").contains(first)).toBe(true);
    first.disabled = true; // no relatedTarget: nobody took focus
    first.dispatchEvent(new FocusEvent("focusout", { bubbles: true, relatedTarget: null }));
    expect(hidden(), "focus fell to nothing, which is not a move to another control").toBe(false);
  });

  it("still closes on Escape with focus back on the button, and on a click outside", async () => {
    await open();
    document.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
    expect(hidden()).toBe(true);
    expect(document.activeElement).toBe($("more-actions"));
    $("more-actions").click();
    expect(hidden()).toBe(false);
    document.body.click();
    expect(hidden()).toBe(true);
  });
});
