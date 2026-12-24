// @vitest-environment jsdom
import { afterAll, describe, expect, it, vi } from "vitest";
import { readFileSync } from "fs";
import type { ChartConfig } from "../src/core/types";

// A label (row 0, column 0) is text: nothing evaluates it, so no row or column edit and no transpose may rewrite it as a formula.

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
const cell = (r: number, c: number) =>
  document.querySelector<HTMLInputElement>(`#datasheet input[data-row="${r}"][data-col="${c}"]`)!;
const press = (label: string, r: number, c: number) => {
  cell(r, c).dispatchEvent(new Event("focus"));
  [...document.querySelectorAll<HTMLButtonElement>("#datasheet button")].find((b) => b.textContent === label)!.click();
};
const start = async () => {
  await bootPane();
  importConfig({
    kind: "clustered",
    width: 480,
    height: 300,
    data: {
      categories: ["=Q1 2026", "Q2", "Q3"],
      series: [
        { name: "=C3 plan", values: [1, 2, 3] },
        { name: "B", values: [4, 5, 6] },
        { name: "C", values: [7, 8, 9] },
      ],
    },
  });
};

describe("a label that begins with = is text, and no edit shifts it", () => {
  for (const [label, r, c] of [
    ["+ Row", 1, 1],
    ["− Row", 3, 1],
    ["+ Column", 1, 1],
    ["− Column", 1, 3],
  ] as const) {
    it(`${label} leaves both labels as typed`, async () => {
      await start();
      press(label, r, c);
      expect(cell(0, 1).value).toBe("=Q1 2026");
      expect(cell(1, 0).value).toBe("=C3 plan");
    });
  }
  it("Transpose carries them as they are, and twice gives the start back", async () => {
    await start();
    press("⇄ Transpose", 1, 1);
    expect(cell(0, 1).value).toBe("=C3 plan");
    expect(cell(1, 0).value).toBe("=Q1 2026");
    press("+ Row", 1, 1);
    press("− Column", 1, 2);
    expect(cell(0, 1).value).toBe("=C3 plan");
    expect(cell(1, 0).value).toBe("=Q1 2026");
  });
  it("a formula in a data cell still moves", async () => {
    await start();
    cell(1, 3).value = "=B2+1";
    cell(1, 3).dispatchEvent(new Event("input"));
    press("+ Column", 1, 0);
    expect(cell(1, 4).value).toBe("=C2+1");
  });
});
