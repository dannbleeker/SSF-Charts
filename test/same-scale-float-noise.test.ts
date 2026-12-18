// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { readFileSync } from "fs";
import { installHost, makeSlide } from "./helpers/office-host";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

const $ = <T extends HTMLElement>(id: string) => document.getElementById(id) as T;
const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms));
async function until(what: string, cond: () => boolean, ms = 8000) {
  const end = Date.now() + ms;
  while (!cond()) {
    if (Date.now() > end) throw new Error(`timed out: ${what}; note="${$("host-note")?.textContent}"`);
    await sleep(5);
  }
}
async function bootPane() {
  const O = (globalThis as any).Office;
  O.onReady = (cb: () => void) => cb();
  O.PlatformType = { OfficeOnline: "OfficeOnline", PC: "PC", Mac: "Mac" };
  O.context.displayLanguage = "en-US";
  O.context.diagnostics = { platform: "PC" };
  window.history.replaceState({}, "", "/taskpane.html");
  const parsed = new DOMParser().parseFromString(readFileSync("src/taskpane/taskpane.html", "utf8"), "text/html");
  parsed.querySelectorAll("script").forEach((s) => s.remove());
  document.body.innerHTML = parsed.body.innerHTML;
  vi.resetModules();
  const app = await import("../src/taskpane/app");
  await app.harnessReady;
  await sleep(20);
}
const cfgOf = (title: string, series: number[][]): ChartConfig => ({
  kind: "stacked",
  title,
  width: 400,
  height: 260,
  data: { categories: ["C0"], series: series.map((v, i) => ({ name: "S" + i, values: v })) },
});
beforeEach(() => {
  try {
    window.localStorage.clear();
  } catch {
    /* */
  }
});
afterEach(() => vi.unstubAllGlobals());

/**
 * A stacked column's extent is the SUM of its series, and 0.1 + 0.2 is 0.30000000000000004. The union
 * of the charts' extents was stored and printed as it came, so the note, the tag and the Axis-scale
 * box all carried float noise.
 */
describe("Same scale stores and prints a tidy union", () => {
  it("does not carry 0.30000000000000004 into the note, the tags or the scale box", async () => {
    const slides = [makeSlide("s1"), makeSlide("s2")];
    installHost(slides);
    const renderer = await import("../src/render/powerpoint");
    for (const [i, c] of [cfgOf("A", [[0.1], [0.2]]), cfgOf("B", [[0.1]])].entries())
      await renderer.insertSceneIntoSlide(buildChart(c), { tagData: JSON.stringify(c), slideId: "s" + (i + 1) });
    await bootPane();
    $("same-scale").click();
    await until("same scale to finish", () => /Same scale applied/.test($("host-note").textContent ?? ""));
    const tags = slides.flatMap((s) =>
      s.created
        .filter((x) => !x.deleted && x.tagStore?.get("POWERCHART_CONFIG"))
        .map((x) => JSON.parse(x.tagStore.get("POWERCHART_CONFIG")!)),
    );
    expect(tags.length).toBe(2);
    expect($("host-note").textContent).not.toMatch(/0\.3000000/);
    expect(JSON.stringify(tags.map((t) => t.scale))).not.toMatch(/0\.3000000/);
    expect(tags.map((t) => t.scale.max)).toEqual([0.3, 0.3]);
  });
});
