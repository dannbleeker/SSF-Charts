// @vitest-environment jsdom
import { afterAll, describe, expect, it, vi } from "vitest";
import { readFileSync } from "fs";
import type { ChartConfig } from "../src/core/types";

/**
 * THE IME GUARD IN THE PANE'S CTRL+Z HANDLER (nit 18).
 *
 * `wireDatasheet` (sheet-history.ts) answers Ctrl+Z / Ctrl+Y / Ctrl+Shift+Z for the sheet's own history, and returns first on an
 * input-method key (`isImeKey`: `isComposing`, or keyCode 229 where the composition has already ended when keydown fires). Ctrl+Z
 * inside a composition belongs to the input method (it cancels the conversion); undoing the sheet under it would lose an edit the
 * person did not mean to undo. Nothing tested the guard, so deleting it was green: this does, in both of its spellings, and with
 * redo, and shows the same key undoes once the composition is over (the control, so a handler that never ran cannot pass).
 */
afterAll(async () => {
  await new Promise((r) => setTimeout(r, 250));
});
const $ = <T extends HTMLElement>(id: string) => document.getElementById(id) as T;
async function bootPane() {
  try {
    window.localStorage.clear();
  } catch {
    /* */
  }
  window.history.replaceState({}, "", "/taskpane.html");
  const parsed = new DOMParser().parseFromString(readFileSync("src/taskpane/taskpane.html", "utf8"), "text/html");
  parsed.querySelectorAll("script").forEach((s) => s.remove());
  document.body.innerHTML = parsed.body.innerHTML;
  vi.resetModules();
  const app = await import("../src/taskpane/app");
  await app.harnessReady;
}
const base = {
  kind: "stacked",
  width: 400,
  height: 300,
  data: { categories: ["x", "y"], series: [{ name: "A", values: [1, 2] }] },
} as ChartConfig;
const first = (): number | null => {
  $("json-export").click();
  return (JSON.parse(($("json-io") as HTMLTextAreaElement).value) as ChartConfig).data.series[0].values[0];
};
const cell = () => document.querySelector<HTMLInputElement>('#datasheet input[data-row="1"][data-col="1"]')!;
const key = (k: string, init: KeyboardEventInit & { keyCode?: number } = {}) => {
  const e = new KeyboardEvent("keydown", { key: k, ctrlKey: true, bubbles: true, cancelable: true, ...init });
  if (init.keyCode !== undefined) Object.defineProperty(e, "keyCode", { value: init.keyCode });
  document.dispatchEvent(e);
  return e;
};
async function typed99() {
  await bootPane();
  ($("json-io") as HTMLTextAreaElement).value = JSON.stringify(base);
  $("json-import").click();
  cell().value = "99";
  cell().dispatchEvent(new Event("input", { bubbles: true }));
  expect(first()).toBe(99);
}

describe("Ctrl+Z during an input-method composition", () => {
  it("is left to the input method: isComposing does not undo, and the event is not cancelled", async () => {
    await typed99();
    const e = key("z", { isComposing: true });
    expect(first(), "the sheet was undone under a composition").toBe(99);
    expect(e.defaultPrevented, "the input method's key was taken").toBe(false);
  });

  it("is left to the input method: keyCode 229 (the composition already ended) does not undo either", async () => {
    await typed99();
    const e = key("z", { keyCode: 229 });
    expect(first()).toBe(99);
    expect(e.defaultPrevented).toBe(false);
  });

  it("does not redo under a composition", async () => {
    await typed99();
    key("z");
    expect(first()).toBe(1);
    key("y", { isComposing: true });
    key("z", { shiftKey: true, keyCode: 229 });
    expect(first(), "redone under a composition").toBe(1);
  });

  it("CONTROL: the same key outside a composition undoes, and the event is taken", async () => {
    await typed99();
    const e = key("z");
    expect(first()).toBe(1);
    expect(e.defaultPrevented).toBe(true);
  });
});
