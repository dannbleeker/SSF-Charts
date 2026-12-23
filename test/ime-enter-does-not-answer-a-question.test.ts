// @vitest-environment jsdom
import { afterAll, describe, expect, it } from "vitest";
import { isImeKey } from "../src/taskpane/ime-key";
import { $, bootPane, sleep } from "./helpers/pane-boot";
import { installHost, makeSlide } from "./helpers/office-host";

/**
 * The Enter that confirms an IME conversion is the input method's, not an answer.
 *
 * Reproduced in Chromium with a Safari-shaped event (keydown Enter, keyCode 229, isComposing false, after
 * compositionend): the template-name box saved "収益" and closed. The datasheet already ignored such keys; this holds
 * the shared helper and every other Enter/Escape handler in the pane to the same rule.
 */
afterAll(async () => {
  await sleep(250);
});
const TKEY = "ssf-charts-templates";
const press = (el: Element, key: string, init: KeyboardEventInit = {}) => {
  const ev = new KeyboardEvent("keydown", { key, bubbles: true, cancelable: true, ...init });
  el.dispatchEvent(ev);
  return ev;
};
const stored = () => JSON.parse(window.localStorage.getItem(TKEY) ?? "{}") as Record<string, unknown>;

describe("isImeKey", () => {
  it("is true while composing and for keyCode 229, false for an ordinary key", () => {
    expect(isImeKey(new KeyboardEvent("keydown", { key: "Enter", isComposing: true }))).toBe(true);
    expect(isImeKey(new KeyboardEvent("keydown", { key: "Enter", keyCode: 229 }))).toBe(true);
    expect(isImeKey(new KeyboardEvent("keydown", { key: "Enter", keyCode: 13 }))).toBe(false);
    expect(isImeKey(new KeyboardEvent("keydown", { key: "a" }))).toBe(false);
  });
});

describe("the template-name box", () => {
  const open = async (name: string) => {
    installHost([makeSlide("s1")]);
    await bootPane();
    window.localStorage.removeItem(TKEY);
    $("template-save").click();
    const input = $<HTMLInputElement>("template-name");
    input.value = name;
    return input;
  };

  it("is not answered by the Enter that confirms a conversion (keyCode 229, or isComposing)", async () => {
    const input = await open("収益");
    const a = press(input, "Enter", { keyCode: 229 });
    const b = press(input, "Enter", { isComposing: true });
    await sleep(20);
    expect($("template-name-row").hidden, "the row stays open").toBe(false);
    expect(Object.keys(stored()), "nothing is saved").toEqual([]);
    expect(a.defaultPrevented || b.defaultPrevented, "the input method still gets its key").toBe(false);
  });

  it("is not cancelled by the Escape that cancels a composition", async () => {
    const input = await open("収益");
    press(input, "Escape", { isComposing: true });
    await sleep(20);
    expect($("template-name-row").hidden).toBe(false);
  });

  it("is still answered by a real Enter, and a real Escape backs out (controls)", async () => {
    const input = await open("Revenue");
    press(input, "Enter", { keyCode: 13 });
    await sleep(20);
    expect($("template-name-row").hidden).toBe(true);
    expect(Object.keys(stored())).toEqual(["Revenue"]);
    $("template-save").click();
    press($<HTMLInputElement>("template-name"), "Escape", { keyCode: 27 });
    await sleep(20);
    expect($("template-name-row").hidden).toBe(true);
    expect(Object.keys(stored())).toEqual(["Revenue"]);
  });
});

describe("the other Enter and Escape handlers", () => {
  it("the held-key guard leaves an input method's repeated Enter alone, and still cancels a real one", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const box = $("chart-title");
    expect(press(box, "Enter", { repeat: true, isComposing: true }).defaultPrevented).toBe(false);
    expect(press(box, "Enter", { repeat: true, keyCode: 229 }).defaultPrevented).toBe(false);
    expect(press(box, "Enter", { repeat: true }).defaultPrevented, "control").toBe(true);
  });

  it("the more-actions menu is not closed by the Escape that cancels a composition, and is by a real one", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    $("more-actions").click();
    expect($("actions-menu").hidden).toBe(false);
    press(document.body, "Escape", { isComposing: true });
    expect($("actions-menu").hidden).toBe(false);
    press(document.body, "Escape");
    expect($("actions-menu").hidden).toBe(true);
  });
});
