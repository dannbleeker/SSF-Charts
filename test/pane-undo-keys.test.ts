// @vitest-environment jsdom
import { afterAll, describe, expect, it, vi } from "vitest";
import { readFileSync } from "fs";
import type { ChartConfig } from "../src/core/types";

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
const importConfig = (cfg: Partial<ChartConfig>) => {
  ($("json-io") as HTMLTextAreaElement).value = JSON.stringify(cfg);
  $("json-import").click();
};
const first = (): number | null => {
  $("json-export").click();
  return (JSON.parse(($("json-io") as HTMLTextAreaElement).value) as ChartConfig).data.series[0].values[0];
};
const cell = (r: number, c: number) =>
  document.querySelector<HTMLInputElement>(`#datasheet input[data-row="${r}"][data-col="${c}"]`)!;
const typeInto = (el: HTMLInputElement, value: string) => {
  el.value = value;
  el.dispatchEvent(new Event("input", { bubbles: true }));
};
const key = (k: string, init: KeyboardEventInit = {}) =>
  document.dispatchEvent(
    new KeyboardEvent("keydown", { key: k, ctrlKey: true, bubbles: true, cancelable: true, ...init }),
  );
const base = {
  kind: "stacked",
  width: 400,
  height: 300,
  data: { categories: ["x", "y"], series: [{ name: "A", values: [1, 2] }] },
} as const;

describe("undo and redo shortcuts", () => {
  it("Ctrl+Z with Caps Lock on (key 'Z', no Shift) undoes", async () => {
    await bootPane();
    importConfig(base as never);
    typeInto(cell(1, 1), "99");
    expect(first()).toBe(99);
    key("Z");
    expect(first()).toBe(1);
  });
  it("after an undo the row and column buttons still act on the cell that was clicked", async () => {
    await bootPane();
    importConfig({
      ...base,
      data: { categories: ["x", "y"], series: ["A", "B", "C"].map((name) => ({ name, values: [1, 2] })) },
    } as never);
    cell(3, 1).dispatchEvent(new Event("focus"));
    typeInto(cell(3, 1), "99");
    key("z");
    [...document.querySelectorAll<HTMLButtonElement>("#datasheet button")]
      .find((b) => b.textContent === "− Row")!
      .click();
    $("json-export").click();
    const left = JSON.parse(($("json-io") as HTMLTextAreaElement).value) as ChartConfig;
    expect(left.data.series.map((s) => s.name)).toEqual(["A", "B"]);
  });
  it("Ctrl+Shift+Z redoes, and is not an undo", async () => {
    await bootPane();
    importConfig(base as never);
    typeInto(cell(1, 1), "99");
    key("Z", { shiftKey: true });
    expect(first()).toBe(99); // nothing to redo yet: inert, not an undo
    key("z");
    expect(first()).toBe(1);
    key("Z", { shiftKey: true });
    expect(first()).toBe(99);
  });
  it("Ctrl+Y and Caps-Lock Ctrl+Y redo", async () => {
    await bootPane();
    importConfig(base as never);
    typeInto(cell(1, 1), "99");
    key("z");
    key("Y");
    expect(first()).toBe(99);
  });
});
