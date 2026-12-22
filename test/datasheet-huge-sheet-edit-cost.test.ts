// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import type { ChartData } from "../src/core/types";
import { bootPane, exportCfg, importConfig, sleep } from "./helpers/pane-boot";
import { installHost, makeSlide } from "./helpers/office-host";

/**
 * A cell edit on the biggest chart (256 series x 4096 categories) re-derived the whole chart (sheetToData, 2 s and
 * more) on every debounced keystroke. Past a size the pane pauses the auto-preview and says so; the chart it
 * writes on Update stays exact.
 */
const huge = (categories: number, series: number): ChartData => ({
  categories: Array.from({ length: categories }, (_, i) => "c" + i),
  series: Array.from({ length: series }, (_, s) => ({
    name: "s" + s,
    values: Array.from({ length: categories }, (_, i) => (i + s) % 9),
  })),
});
const cell = (r: number, c: number) =>
  document.querySelector<HTMLInputElement>(`#datasheet input[data-row="${r}"][data-col="${c}"]`)!;

/** The longest stretch the event loop was held while `run` and the 400 ms after it went by. */
async function longestStall(run: () => void): Promise<{ sync: number; gap: number }> {
  let last = performance.now();
  let gap = 0;
  const tick = setInterval(() => {
    const now = performance.now();
    gap = Math.max(gap, now - last);
    last = now;
  }, 5);
  const t0 = performance.now();
  run();
  const sync = performance.now() - t0;
  last = performance.now();
  await sleep(400);
  clearInterval(tick);
  return { sync, gap };
}

describe("a cell edit on a huge sheet", () => {
  it("does not hold the main thread, and Update still gets the exact chart", async () => {
    installHost([makeSlide("s1")], []);
    await bootPane();
    await importConfig({ kind: "clustered", data: huge(4096, 256) });
    await sleep(500);
    const input = cell(1, 1);
    input.focus();
    const { sync, gap } = await longestStall(() => {
      input.value = "77";
      input.dispatchEvent(new Event("input", { bubbles: true }));
    });
    expect(sync, "synchronous work in the edit handler").toBeLessThan(300);
    expect(gap, "event-loop stall from the debounced preview").toBeLessThan(300);
    expect(document.getElementById("host-note")!.textContent).toContain("Preview paused");
    const cfg = exportCfg();
    expect(cfg.data.series.length).toBe(256);
    expect(cfg.data.series[0].values[0]).toBe(77);
  }, 120000);

  it("a sheet below the pause size still redraws the preview after an edit", async () => {
    await importConfig({ kind: "clustered", data: huge(10, 3) });
    const before = document.getElementById("preview")!.innerHTML;
    const input = cell(1, 1);
    input.value = "55";
    input.dispatchEvent(new Event("input", { bubbles: true }));
    await sleep(300);
    expect(document.getElementById("preview")!.innerHTML).not.toBe(before);
  }, 60000);
});
