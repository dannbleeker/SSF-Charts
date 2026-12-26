// @vitest-environment jsdom
import { afterAll, describe, expect, it, vi } from "vitest";
import { readFileSync } from "fs";
import type { ChartConfig } from "../src/core/types";

// "1 formula gave no number" speaks of the sheet as it is now: it ends when the formula is mended, cleared or undone, and the
// change event that posts it must not clear it. Driven through the booted pane.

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
  ($("json-io") as HTMLTextAreaElement).value = JSON.stringify({
    kind: "line",
    width: 480,
    height: 300,
    data: { categories: ["A", "B", "C"], series: [{ name: "S", values: [1, 2, 3] }] },
  } satisfies Partial<ChartConfig>);
  $("json-import").click();
}
const cell = (r: number, c: number) =>
  document.querySelector<HTMLInputElement>(`#datasheet input[data-row="${r}"][data-col="${c}"]`)!;
const type = (r: number, c: number, text: string, leave = false) => {
  const el = cell(r, c);
  el.dispatchEvent(new Event("focus"));
  el.value = text;
  el.dispatchEvent(new Event("input", { bubbles: true }));
  if (leave) el.dispatchEvent(new Event("change", { bubbles: true }));
};
const key = (k: string) =>
  document.dispatchEvent(new KeyboardEvent("keydown", { key: k, ctrlKey: true, bubbles: true, cancelable: true }));
const said = () => $("host-note").textContent ?? "";
const NOTE = /formula gave no number/;

describe("the note about a formula that gives no number", () => {
  it("is there after leaving the cell, and goes when the formula is mended", async () => {
    await bootPane();
    type(1, 1, "=ROUND(B2)", true);
    expect(said()).toMatch(NOTE);
    type(1, 1, "=B3*2");
    expect(said()).toBe("");
  });
  it("goes when the cell is cleared", async () => {
    await bootPane();
    type(1, 2, "=B2*1,05", true);
    expect(said()).toMatch(NOTE);
    type(1, 2, "");
    expect(said()).toBe("");
  });
  it("goes with an undo of the typed formula", async () => {
    await bootPane();
    type(1, 3, "=ROUND(B2)", true);
    expect(said()).toMatch(NOTE);
    key("z");
    expect(said()).toBe("");
  });
});

describe("a paste's formula note", () => {
  const pasteInto = (text: string) => {
    const ev = new Event("paste", { bubbles: true, cancelable: true }) as Event & { clipboardData: unknown };
    ev.clipboardData = { getData: (t: string) => (t === "text/plain" ? text : "") };
    cell(1, 1).dispatchEvent(ev);
  };
  it("alone ends at the next edit", async () => {
    await bootPane();
    pasteInto("=ROUND(B2)\t5\r\n");
    expect(said()).toMatch(NOTE);
    type(1, 3, "9");
    expect(said()).toBe("");
  });
  it("is there when removing a column leaves a formula with nothing to read", async () => {
    await bootPane();
    type(1, 3, "=B2*2", true);
    expect(said()).not.toMatch(NOTE);
    cell(1, 1).dispatchEvent(new Event("focus"));
    [...document.querySelectorAll<HTMLButtonElement>("#datasheet button")]
      .find((b) => b.textContent === "− Column")!
      .click();
    expect(cell(1, 2).value).toContain("#REF!");
    expect(said()).toMatch(NOTE);
  });
  it("is there when the row that goes held a broken formula of its own", async () => {
    await bootPane();
    type(1, 3, "=B2*2", true);
    cell(1, 1).dispatchEvent(new Event("focus"));
    const press = (label: string) =>
      [...document.querySelectorAll<HTMLButtonElement>("#datasheet button")]
        .find((b) => b.textContent === label)!
        .click();
    press("− Column"); // the formula reads "=#REF!*2" now, in column 2
    type(1, 1, " =C2+1", true);
    cell(1, 2).dispatchEvent(new Event("focus"));
    type(1, 1, " =C2+1");
    cell(1, 2).dispatchEvent(new Event("focus"));
    press("− Column");
    expect(cell(1, 1).value).toContain("#REF!");
    expect(said()).toMatch(NOTE);
  });
});
