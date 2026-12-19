// @vitest-environment jsdom
import { afterAll, describe, expect, it, vi } from "vitest";
import { readFileSync } from "fs";
import { $, bootPane, sleep } from "./helpers/pane-boot";
import { installHost, makeSlide } from "./helpers/office-host";

afterAll(async () => {
  await sleep(250);
});
const TKEY = "ssf-charts-templates";
async function reopen() {
  const parsed = new DOMParser().parseFromString(readFileSync("src/taskpane/taskpane.html", "utf8"), "text/html");
  parsed.querySelectorAll("script").forEach((s) => s.remove());
  document.body.innerHTML = parsed.body.innerHTML;
  vi.resetModules();
  const app = await import("../src/taskpane/app");
  await app.harnessReady;
  await sleep(20);
}
const cell = (r: number, c: number) =>
  document.querySelector<HTMLInputElement>(`#datasheet input[data-row="${r}"][data-col="${c}"]`)!;

describe("a stored template the pane cannot open is refused the way the JSON box refuses it", () => {
  for (const [label, stored] of [
    ["data: null", { kind: "line", data: null }],
    ["no data", { kind: "pie" }],
    ["series that is a string", { kind: "line", data: { categories: "ab", series: "cd" } }],
    ["series without values", { kind: "line", data: { categories: ["a"], series: [{ name: "x" }] } }],
    ["not an object", 5],
  ] as const) {
    it(label, async () => {
      installHost([makeSlide("s1")]);
      await bootPane();
      const before = cell(1, 1).value;
      const kindBefore = document.querySelector<HTMLElement>("#gallery .thumb.active")?.dataset.kind;
      window.localStorage.setItem(TKEY, JSON.stringify({ broken: stored }));
      await reopen();
      let thrown: unknown = null;
      const onerr = (e: ErrorEvent) => {
        thrown = e.error ?? e.message;
        e.preventDefault();
      };
      window.addEventListener("error", onerr);
      const sel = $<HTMLSelectElement>("template-list");
      sel.value = "user:broken";
      sel.dispatchEvent(new Event("change"));
      await sleep(50);
      window.removeEventListener("error", onerr);
      expect(String(thrown), "picking the template threw out of the change handler").toBe("null");
      expect($("host-note").textContent).toMatch(/valid JSON, but not a chart/);
      expect($("host-note").className).toMatch(/status-err/);
      expect(cell(1, 1).value, "the pane was touched").toBe(before);
      expect(document.querySelector<HTMLElement>("#gallery .thumb.active")?.dataset.kind).toBe(kindBefore);
    });
  }
});
