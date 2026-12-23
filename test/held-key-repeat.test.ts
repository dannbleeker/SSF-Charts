// @vitest-environment jsdom
import { describe, expect, it, vi } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane } from "./helpers/pane-boot";

/**
 * A held Enter or Space presses nothing a second time.
 *
 * A browser clicks a focused button on every auto-repeated Enter; the repeat of a press that opened the slow-insert
 * question answered it, on ⋯ it pressed the first menu item, on "Save as template" it saved under the prefilled
 * name. jsdom gives a key no default action, so the contract is asserted on the event: a repeated Enter or Space on a
 * pressable control, and a repeated Enter in a one-line box, is cancelled; everything that is typing is not.
 */
const key = (type: "keydown" | "keyup", k: string, el: Element, repeat = false) => {
  const ev = new KeyboardEvent(type, { key: k, repeat, bubbles: true, cancelable: true });
  el.dispatchEvent(ev);
  return ev.defaultPrevented;
};
const held = (k: string, el: Element) => key("keydown", k, el, true);
const cell = (r: number, c: number) =>
  document.querySelector<HTMLInputElement>(`#datasheet input[data-row="${r}"][data-col="${c}"]`)!;

describe("the pane", () => {
  it("cancels a repeated Enter or Space on a button, a link, a summary and a menu item", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    $("more-actions").click();
    const pressables = [
      $("insert"),
      $("more-actions"),
      $("template-save"),
      $("load-selection"),
      document.querySelector("summary")!,
    ];
    for (const el of pressables) {
      expect(held("Enter", el), `Enter held on #${el.id || el.tagName}`).toBe(true);
      expect(held(" ", el), `Space held on #${el.id || el.tagName}`).toBe(true);
    }
    const link = document.body.appendChild(document.createElement("a"));
    link.href = "https://example.com/";
    expect(held("Enter", link), "Enter held on a link").toBe(true);
  });

  it("cancels a repeated Enter in a one-line box, but lets a space be typed there", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    expect(held("Enter", $("chart-title")), "Enter held in the title box").toBe(true);
    $("template-save").click();
    expect(held("Enter", $("template-name")), "Enter held in the template-name box").toBe(true);
    expect(held(" ", $("template-name")), "a held Space keeps typing spaces").toBe(false);
    expect(held(" ", $("chart-title"))).toBe(false);
  });

  it("leaves typing, arrows, Backspace and Tab repeating", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    for (const k of ["a", "ArrowDown", "ArrowRight", "Backspace", "Tab", "Delete"]) {
      expect(held(k, $("chart-title")), `${k} held in a box`).toBe(false);
      // The datasheet answers some of these itself (and cancels them to move the cell): only the guard is in question.
      cell(1, 1).focus();
      held(k, cell(1, 1));
      if (k === "ArrowDown") expect(document.activeElement, "ArrowDown held in a cell walks down").toBe(cell(2, 1));
    }
  });

  it("lets a repeated Enter walk down the datasheet, and make new lines in a textarea", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    cell(1, 1).focus();
    held("Enter", cell(1, 1));
    expect(document.activeElement, "a held Enter in a cell walks down the column").toBe(cell(2, 1));
    expect(held(" ", cell(1, 1)), "Space held in a cell").toBe(false);
    expect(held("Enter", $("json-io")), "Enter held in a textarea").toBe(false);
    expect(held(" ", $("json-io")), "Space held in a textarea").toBe(false);
  });

  it("never touches the first press of a key", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    expect(key("keydown", "Enter", $("insert"))).toBe(false);
    expect(key("keyup", "Enter", $("insert"))).toBe(false);
    expect(key("keydown", " ", $("more-actions"))).toBe(false);
    expect(key("keyup", " ", $("more-actions"))).toBe(false);
  });

  it("cancels the release of a Space that went down on another control, not one that began and ended on a control", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    // Down on Insert, focus moved on, up lands on the template button: it never saw the press begin.
    key("keydown", " ", $("insert"));
    expect(key("keyup", " ", $("template-save")), "a release that began elsewhere").toBe(true);
    // A release with no press seen at all (the key went down before the pane had focus).
    expect(key("keyup", " ", $("template-save")), "a release with no press").toBe(true);
    // A text box takes its keyup untouched.
    key("keydown", " ", $("chart-title"));
    expect(key("keyup", " ", cell(1, 1))).toBe(false);
  });
});

describe("the Excel page", () => {
  it("cancels a repeated Enter or Space on its buttons, and leaves its textarea alone", async () => {
    document.body.innerHTML = `
      <select id="kind"><option value="stacked">stacked</option></select>
      <input id="title" value="">
      <button id="generate"></button>
      <button id="copy"></button>
      <textarea id="output">{}</textarea>
      <p id="note"></p>`;
    Object.defineProperty(navigator, "clipboard", { value: { writeText: vi.fn(async () => {}) }, configurable: true });
    vi.resetModules();
    await import("../src/excel/excel");
    for (const id of ["generate", "copy"]) {
      expect(held("Enter", $(id)), `Enter held on #${id}`).toBe(true);
      expect(held(" ", $(id)), `Space held on #${id}`).toBe(true);
    }
    expect(held("Enter", $("title")), "Enter held in the title box").toBe(true);
    expect(held("Enter", $("output")), "Enter held in the textarea").toBe(false);
    expect(held("a", $("title"))).toBe(false);
  });
});
