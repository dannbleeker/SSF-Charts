// @vitest-environment jsdom
import { afterAll, describe, expect, it, vi } from "vitest";
import { readFileSync } from "fs";
import type { ChartConfig } from "../src/core/types";

/**
 * A GANTT DATE ROW THAT HOLDS A FRACTIONAL EPOCH DAY SURVIVES THE PANE.
 *
 * The grid writes a calendar day as ISO text and reads it back as a whole day, so
 * `19723.5` came back as `19723` and merely opening a chart in the pane and
 * applying it moved its bars by half a day. The fix keeps the loaded fraction in
 * the pane state beside the other things the sheet cannot carry, and gives it
 * back only while the cell still shows the day it was written as.
 *
 * Booted the way `fix-k4-pane-data-in.test.ts` does: the real `app.ts` against
 * `taskpane.html`, a config in through the JSON box and out through it again.
 */

afterAll(async () => {
  await new Promise((r) => setTimeout(r, 250));
});

const $ = <T extends HTMLElement>(id: string) => document.getElementById(id) as T;

async function bootPane() {
  window.localStorage.clear();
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
const exportConfig = (): ChartConfig => {
  $("json-export").click();
  return JSON.parse(($("json-io") as HTMLTextAreaElement).value);
};
const cell = (r: number, c: number) =>
  document.querySelector<HTMLInputElement>(`#datasheet input[data-row="${r}"][data-col="${c}"]`)!;
const typeInto = (r: number, c: number, text: string) => {
  const el = cell(r, c);
  el.value = text;
  el.dispatchEvent(new Event("input", { bubbles: true }));
};

const gantt = (start: number[], end: number[]): Partial<ChartConfig> => ({
  kind: "gantt",
  data: {
    categories: ["Design", "Build", "Ship"],
    series: [
      { name: "Start", values: start },
      { name: "End", values: end },
    ],
    dates: true,
  },
});
const rows = (cfg: ChartConfig) => cfg.data.series.map((s) => s.values);

describe("a fractional epoch day in a Gantt date row", () => {
  it("comes back out of the pane as the same number, and the chart stays a calendar one", async () => {
    await bootPane();
    importConfig(gantt([19723.5, 19730.25, 19740], [19729.75, 19739, 19750.5]));
    const out = exportConfig();
    expect(rows(out)).toEqual([
      [19723.5, 19730.25, 19740],
      [19729.75, 19739, 19750.5],
    ]);
    expect(out.data.dates).toBe(true);
  });

  it("is shown as its ISO day, so the grid stays editable as dates", async () => {
    await bootPane();
    importConfig(gantt([19723.5, 19730.25, 19740], [19729.75, 19739, 19750.5]));
    expect(cell(1, 1).value).toBe("2024-01-01");
    expect(cell(1, 3).value).toBe("2024-01-18");
  });

  it("keeps a day that is ONLY fractional values, which is where dropping the ISO text loses `dates`", async () => {
    await bootPane();
    importConfig(gantt([19723.5, 19730.5, 19740.5], [19729.5, 19739.5, 19750.5]));
    const out = exportConfig();
    expect(rows(out)[0]).toEqual([19723.5, 19730.5, 19740.5]);
    expect(out.data.dates).toBe(true);
  });

  it("gives way to an edit: a retyped date is that date, not the old fraction", async () => {
    await bootPane();
    importConfig(gantt([19723.5, 19730.25, 19740], [19729.75, 19739, 19750.5]));
    typeInto(1, 1, "2024-01-05");
    const out = exportConfig();
    expect(rows(out)[0]).toEqual([19727, 19730.25, 19740]);
    expect(rows(out)[1]).toEqual([19729.75, 19739, 19750.5]);
  });

  it("follows its column when a category is removed", async () => {
    await bootPane();
    importConfig(gantt([19723.5, 19730.25, 19740], [19729.75, 19739, 19750.5]));
    cell(1, 1).focus();
    [...document.querySelectorAll<HTMLButtonElement>("#datasheet button")]
      .find((b) => b.textContent === "\u2212 Column")!
      .click();
    expect(rows(exportConfig())).toEqual([
      [19730.25, 19740],
      [19739, 19750.5],
    ]);
  });
});

describe("whole-day dates are untouched (control)", () => {
  it("round-trip as the same integers", async () => {
    await bootPane();
    importConfig(gantt([19723, 19730, 19740], [19729, 19739, 19750]));
    const out = exportConfig();
    expect(rows(out)).toEqual([
      [19723, 19730, 19740],
      [19729, 19739, 19750],
    ]);
    expect(out.data.dates).toBe(true);
    expect(cell(1, 2).value).toBe("2024-01-08");
  });

  it("a retyped whole day is still floored from a typed date-time", async () => {
    await bootPane();
    importConfig(gantt([19723, 19730, 19740], [19729, 19739, 19750]));
    typeInto(1, 1, "2024-01-03T18:00");
    expect(rows(exportConfig())[0][0]).toBe(19725);
  });
});
