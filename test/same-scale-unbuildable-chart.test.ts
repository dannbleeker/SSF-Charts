// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { readFileSync } from "fs";
import { installHost, makeSlide } from "./helpers/office-host";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

/** The title the engine is made to throw on, once the pane is loaded. A deck can no longer hold a chart known to throw. */
const UNBUILDABLE = "this one throws";
vi.mock("../src/core/chart", async (original) => {
  const real = await original<typeof import("../src/core/chart")>();
  const build: typeof real.buildChart = (cfg, ...rest) => {
    if (cfg.title === UNBUILDABLE) throw new RangeError("the engine threw");
    return real.buildChart(cfg, ...rest);
  };
  return { ...real, buildChart: build };
});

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
 * A chart whose scene cannot be built used to throw out of the map that builds
 * every chart's scene, and one such chart aborted Same scale for the whole deck.
 */
describe("Same scale with one chart whose scene will not build", () => {
  it("skips that chart, says so, and rescales the rest", async () => {
    const slides = [makeSlide("s1"), makeSlide("s2"), makeSlide("s3")];
    installHost(slides);
    const renderer = await import("../src/render/powerpoint");
    const good = [cfgOf("A", [[0.1], [0.2]]), cfgOf("B", [[0.5]])];
    for (const [i, c] of good.entries())
      await renderer.insertSceneIntoSlide(buildChart(c), { tagData: JSON.stringify(c), slideId: "s" + (i + 1) });
    // Valid to read (its extent is fine) and impossible to build.
    const bad = cfgOf("X", [[0.3]]);
    const badJson = JSON.stringify({ ...bad, title: UNBUILDABLE });
    await renderer.insertSceneIntoSlide(buildChart(bad), { tagData: badJson, slideId: "s3" });
    await bootPane();
    $("same-scale").click();
    await until("same scale to finish", () =>
      /Same scale applied|Same scale needs/.test($("host-note").textContent ?? ""),
    );
    const note = $("host-note").textContent ?? "";
    expect(note).toMatch(/Same scale applied to 2 charts/);
    expect(note).toMatch(/Skipped 1 chart it could not draw/);
    const scales = slides
      .flatMap((s) => s.created.filter((x) => !x.deleted && x.tagStore?.get("POWERCHART_CONFIG")))
      .map((x) => JSON.parse(x.tagStore.get("POWERCHART_CONFIG")!))
      .filter((c) => c.title !== UNBUILDABLE)
      .map((c) => c.scale?.max);
    expect(scales).toEqual([0.3, 0.5].map(() => 0.5));
  });

  it("leaves out a chart with a stray field nested past any chart, which could be read and built and never written back", async () => {
    const slides = [makeSlide("s1"), makeSlide("s2"), makeSlide("s3")];
    installHost(slides);
    const renderer = await import("../src/render/powerpoint");
    for (const [i, c] of [cfgOf("A", [[0.1], [0.2]]), cfgOf("B", [[0.5]]), cfgOf("X", [[0.3]])].entries()) {
      const json = JSON.stringify(c);
      const deep = `,"labels":{"zzz":${"[".repeat(100000)}${"]".repeat(100000)}}}`;
      await renderer.insertSceneIntoSlide(buildChart(c), {
        tagData: i === 2 ? json.slice(0, -1) + deep : json,
        slideId: "s" + (i + 1),
      });
    }
    await bootPane();
    $("same-scale").click();
    await until("same scale to finish", () => /Same scale applied|Failed/.test($("host-note").textContent ?? ""));
    expect($("host-note").textContent).toMatch(/Same scale applied to 2 charts.*Skipped 1 .*an unreadable chart/s);
  });

  it("names at most five of the charts it skipped and counts the rest, as the other lists do", async () => {
    const slides = Array.from({ length: 8 }, (_, i) => makeSlide("s" + (i + 1)));
    installHost(slides);
    const renderer = await import("../src/render/powerpoint");
    const good = cfgOf("A", [[0.1], [0.2]]);
    await renderer.insertSceneIntoSlide(buildChart(good), { tagData: JSON.stringify(good), slideId: "s1" });
    for (let i = 1; i < 8; i++) {
      const bad = cfgOf("X", [[0.3]]);
      await renderer.insertSceneIntoSlide(buildChart(bad), {
        tagData: JSON.stringify({ ...bad, title: UNBUILDABLE }),
        slideId: "s" + (i + 1),
      });
    }
    await bootPane();
    $("same-scale").click();
    await until("same scale to finish", () => /Skipped/.test($("host-note").textContent ?? ""));
    const note = $("host-note").textContent ?? "";
    expect(note).toMatch(/Skipped 7 charts it could not draw — (this one throws, ){4}this one throws, and 2 more\./);
    expect(note).not.toContain("…");
  });
});
