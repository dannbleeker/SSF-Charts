// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane } from "./helpers/pane-boot";

/**
 * Tab inside the ⋯ menu closes it even when focus leaves the pane.
 *
 * Reproduced in Chromium: the menu is the last tab stop, so Tab from an item takes focus out of the page and the
 * `focusout` that closes the menu has no `relatedTarget`; it stayed open. A Tab keydown inside the menu now closes it
 * on its own. The key is not cancelled and focus is not sent back to the button, so the browser decides where it goes.
 */
const open = async () => {
  installHost([makeSlide("s1")]);
  await bootPane();
  $("more-actions").click();
  expect($("actions-menu").hidden, "the menu opened").toBe(false);
  const item = [...$("actions-menu").querySelectorAll<HTMLButtonElement>("button")].find(
    (b) => !b.disabled && b.style.display !== "none",
  )!;
  item.focus();
  return item;
};
const press = (el: Element, key: string, init: KeyboardEventInit = {}) => {
  const ev = new KeyboardEvent("keydown", { key, bubbles: true, cancelable: true, ...init });
  el.dispatchEvent(ev);
  return ev;
};

describe("the ⋯ menu and Tab", () => {
  it("closes on Tab and on Shift+Tab, without cancelling the key or taking focus back", async () => {
    for (const shiftKey of [false, true]) {
      const item = await open();
      const ev = press(item, "Tab", { shiftKey });
      expect($("actions-menu").hidden, `closed on ${shiftKey ? "Shift+" : ""}Tab`).toBe(true);
      expect(ev.defaultPrevented, "the browser still moves focus").toBe(false);
      expect(document.activeElement, "focus not sent back to the button").not.toBe($("more-actions"));
    }
  });

  it("stays open for the keys that move inside it (controls)", async () => {
    const item = await open();
    for (const key of ["ArrowDown", "ArrowUp", "Home", "End", "a"]) {
      press(item, key);
      expect($("actions-menu").hidden, key).toBe(false);
    }
  });

  it("Escape still closes it and returns focus to the button (control)", async () => {
    const item = await open();
    press(item, "Escape");
    expect($("actions-menu").hidden).toBe(true);
    expect(document.activeElement).toBe($("more-actions"));
  });
});
