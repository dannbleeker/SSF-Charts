// @vitest-environment jsdom
import { afterAll, beforeEach, describe, expect, it, vi } from "vitest";
import type { ChartConfig } from "../src/core/types";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * ONE FORGED TAG DOES NOT DOUBLE SAME SCALE'S BUILD.
 *
 * A chart `buildStoredScene` refuses alone (4096 x 256) cost nothing in the budget but stayed in the list of charts to
 * rescale, so every scene was built, the forged one failed, and every scene was built again without it. It is now left
 * out where the tags are read: never walked for its extent, never built, named in the "could not draw" note.
 */
// Only builds of the scanned charts count: the pane also builds its own preview, on a timer that can land inside a
// run, which made a plain count of every build flaky (4 against 3 under load).
const SCANNED = new Set(["A", "BB", "CCC", "HUGE"]);
const host = { scan: null as unknown, redraws: [] as unknown[][], builds: 0, extents: 0 };

vi.mock("../src/render/powerpoint", async (importOriginal) => {
  const real = await importOriginal<typeof import("../src/render/powerpoint")>();
  return {
    ...real,
    updateChartsInSlides: async (items: unknown[]) => {
      // CHANGED: Same scale hands the renderer ONE CHART PER CALL (each in a context of its own), so the calls are gathered into the one list
      // this test reads: what it asserts is which charts were handed over, not how many calls it took.
      if (host.redraws.length) host.redraws[0].push(...items);
      else host.redraws.push([...items]);
      throw new Error("stop here");
    },
    listChartsInDeck: async () => host.scan,
  };
});
vi.mock("../src/core/chart", async (importOriginal) => {
  const real = await importOriginal<typeof import("../src/core/chart")>();
  return {
    ...real,
    buildChart: (...args: Parameters<typeof real.buildChart>) => {
      if (SCANNED.has(String(args[0]?.title))) host.builds++;
      return real.buildChart(...args);
    },
    valueExtent: (...args: Parameters<typeof real.valueExtent>) => {
      host.extents++;
      return real.valueExtent(...args);
    },
  };
});
afterAll(async () => {
  await sleep(250);
});
beforeEach(() => {
  host.redraws = [];
  host.builds = 0;
  host.extents = 0;
});

const chart = (title: string, categories: number, series: number): ChartConfig => ({
  kind: "clustered",
  title,
  width: 400,
  height: 260,
  data: {
    categories: Array.from({ length: categories }, (_, i) => `c${i}`),
    series: Array.from({ length: series }, (_, k) => ({
      name: `s${k}`,
      values: Array.from({ length: categories }, (_, i) => (i + k) % 7),
    })),
  },
});
const scanOf = (cfgs: ChartConfig[]) => ({
  charts: cfgs.map((c, i) => ({
    configJson: JSON.stringify(c),
    target: { slideId: "s1", shapeId: `a${i}`, left: 0, top: 0 },
  })),
  unread: 0,
  short: 0,
  tagsUnread: 0,
  slides: 1,
  nested: [],
});

async function run(cfgs: ChartConfig[]) {
  host.scan = scanOf(cfgs);
  host.redraws = [];
  installHost([makeSlide("s1")]);
  await bootPane();
  host.builds = 0;
  host.extents = 0;
  $("same-scale").click();
  for (
    let i = 0;
    i < 600 && (host.redraws[0]?.length ?? 0) < cfgs.length - (cfgs.some((c) => c.title === "HUGE") ? 1 : 0);
    i++
  )
    await sleep(10);
  return { builds: host.builds, extents: host.extents, redrawn: host.redraws[0]?.length ?? 0 };
}

describe("an unbuildable chart among ordinary ones", () => {
  it("is neither walked nor built, and the others are built once each", async () => {
    const good = [chart("A", 3, 1), chart("BB", 3, 1), chart("CCC", 3, 1)];
    const base = await run(good);
    expect(base.redrawn, "precondition: the ordinary charts are redrawn").toBe(3);
    const forged = await run([...good, chart("HUGE", 4096, 256)]);
    expect(forged.redrawn).toBe(3);
    expect(base.builds, "precondition: each ordinary chart built once").toBe(good.length);
    expect(forged.builds, "each scene built once, as without the forged tag").toBe(good.length);
    expect(forged.extents, "the forged chart's values were not walked").toBe(base.extents);
  }, 60000);

  it("is still named in the could-not-draw note", async () => {
    host.scan = scanOf([chart("A", 3, 1), chart("HUGE", 4096, 256)]);
    installHost([makeSlide("s1")]);
    await bootPane();
    $("same-scale").click();
    for (let i = 0; i < 600 && !/Skipped/.test($("host-note").textContent ?? ""); i++) await sleep(10);
    expect($("host-note").textContent).toMatch(/Skipped 1 chart it could not draw — HUGE/);
    expect(host.redraws, "one chart is not a scale to share").toHaveLength(0);
  }, 60000);
});
