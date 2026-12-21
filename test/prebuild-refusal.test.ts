// @vitest-environment jsdom
/**
 * A hostile 4096 x 256 config tag is refused BEFORE `buildChart` runs.
 *
 * `assertDrawable` counts a scene that exists, and a 4096 x 256 line chart is
 * ~3.1 million nodes by then. The render registers core's `estimateNodeCount`
 * (scaled by the kind's measured over-estimate, see `PREBUILD_SLACK`) so every
 * site that builds a stored config asks first. These tests spy on `buildChart`
 * itself: the hostile config must never reach it, at insert and at update.
 *
 * The spy is installed with `doMock` and the modules imported afterwards:
 * `test/setup.ts` has already loaded the engine, so a hoisted `vi.mock` would
 * leave `scene-limit` holding the real one and the spy would see nothing.
 */
import { afterEach, beforeAll, beforeEach, describe, expect, it, vi } from "vitest";
import type { ChartConfig } from "../src/core/types";

const built = vi.hoisted(() => [] as { categories: number; series: number }[]);

type Powerpoint = typeof import("../src/render/powerpoint");
type Limit = typeof import("../src/render/scene-limit");
type Host = typeof import("./helpers/office-host");
type Core = typeof import("../src/core/chart");
let pp: Powerpoint;
let limit: Limit;
let host: Host;
let core: Core;

beforeAll(async () => {
  vi.resetModules();
  vi.doMock("../src/core/chart", async (importOriginal) => {
    const real = await importOriginal<Core>();
    return {
      ...real,
      buildChart: (config: ChartConfig) => {
        built.push({ categories: config.data.categories.length, series: config.data.series.length });
        return real.buildChart(config);
      },
    };
  });
  pp = await import("../src/render/powerpoint");
  limit = await import("../src/render/scene-limit");
  host = await import("./helpers/office-host");
  core = await import("../src/core/chart");
});

beforeEach(() => {
  // Same dead-time cuts as test/setup.ts, on the instance this file loaded.
  pp._setReReadRetryDelayForTest(1);
  pp._setCountSettleDelayForTest(1);
  pp._setRasterGapForTest(0);
});

afterEach(() => {
  host.faults.refuseGroups = 0;
  built.length = 0;
  vi.unstubAllGlobals();
});

const grid = (kind: string, C: number, S: number): ChartConfig =>
  ({
    kind,
    width: 960,
    height: 540,
    data: {
      categories: Array.from({ length: C }, (_, i) => `C${i}`),
      series: Array.from({ length: S }, (_, s) => ({ name: `S${s}`, values: Array.from({ length: C }, () => 1) })),
    },
  }) as unknown as ChartConfig;

const legit = grid("clustered", 3, 2);
const hostile = grid("line", 4096, 256);
const sawHostile = () => built.filter((b) => b.categories * b.series > 100_000);

/** An original and a Ctrl+D copy of it, loose, the copy carrying the original's parts list. */
async function pair() {
  const slide = host.makeSlide("s1");
  host.installHost([slide], [], slide, (v) => v !== "1.8");
  const scene = core.buildChart(legit);
  host.faults.refuseGroups = 1000;
  await pp.insertSceneIntoSlide(scene, { tagData: JSON.stringify(legit), left: 20, top: 20 });
  const n = slide.created.length;
  await pp.insertSceneIntoSlide(scene, { tagData: JSON.stringify(legit), left: 330, top: 200 });
  host.faults.refuseGroups = 0;
  const original = slide.created.slice(0, n);
  const copy = slide.created.slice(n);
  const anchor = original.find((s) => s.tagStore.get(pp.CHART_TAG))!;
  const copyAnchor = copy.find((s) => s.tagStore.get(pp.CHART_TAG))!;
  copyAnchor.tagStore.set(pp.CHART_PARTS_TAG, anchor.tagStore.get(pp.CHART_PARTS_TAG)!);
  return { original, copy, anchor, copyAnchor, scene };
}

describe("a hostile config tag is refused before buildChart", () => {
  it("at update: the stored tag of the chart being updated is never built", async () => {
    const { original, copy, anchor, copyAnchor } = await pair();
    const found = (await pp.listChartsInDeck()).charts.filter((c) => c.target.shapeId === anchor.id);
    anchor.tagStore.set(pp.CHART_TAG, JSON.stringify(hostile));
    copyAnchor.tagStore.set(pp.CHART_TAG, JSON.stringify(hostile));
    built.length = 0;
    const t = performance.now();
    const next = { ...legit, kind: "stacked" } as ChartConfig;
    try {
      await pp.updateChartsInSlides([
        { scene: core.buildChart(next), target: found[0].target, opts: { tagData: JSON.stringify(next) } },
      ]);
    } catch {
      /* a refused update may refuse */
    }
    const ms = performance.now() - t;
    expect(sawHostile(), "buildChart was called with the 4096 x 256 config").toEqual([]);
    // Building it takes seconds; sizing it takes microseconds. Headroom well over 5x a loaded run.
    expect(ms, "refusing took as long as building").toBeLessThan(20_000);
    // What the update may delete is decided by each part's owner tag, and no stored scene is read for it. The
    // original's own parts are the original's to replace; the copy's shapes are nobody's to take.
    expect(
      copy.filter((s) => s.deleted).map((s) => s.name),
      "shapes of the other chart were deleted on the strength of a scene that was never built",
    ).toEqual([]);
    void original;
    void anchor;
  });

  it("at insert: a copy whose original's stored tag is hostile does not build it", async () => {
    const { copyAnchor, anchor, scene } = await pair();
    anchor.tagStore.set(pp.CHART_TAG, JSON.stringify(hostile));
    copyAnchor.tagStore.set(pp.CHART_TAG, JSON.stringify(hostile));
    built.length = 0;
    const t = performance.now();
    try {
      await pp.insertSceneIntoSlide(scene, { tagData: JSON.stringify(legit), left: 100, top: 100 });
    } catch {
      /* a refused insert may refuse */
    }
    const ms = performance.now() - t;
    expect(sawHostile(), "buildChart was called with the 4096 x 256 config").toEqual([]);
    expect(ms).toBeLessThan(20_000);
  });

  it("the one door every site uses refuses it at once, building nothing", () => {
    const t = performance.now();
    expect(() => limit.buildStoredScene(hostile)).toThrow(limit.SceneTooLargeError);
    expect(built).toEqual([]);
    // Building it takes seconds; a refusal is microseconds. 2 s is far over any loaded box and far under a build.
    expect(performance.now() - t).toBeLessThan(2000);
  });
  it("a 2048 x 128 line tag is refused before the build too", () => {
    expect(() => limit.buildStoredScene(grid("line", 2048, 128))).toThrow(limit.SceneTooLargeError);
    expect(built).toEqual([]);
  });
  it("a size inside the estimate's slack is started, then stopped at the bound and refused", () => {
    // 1024 x 64 lines draw 196,608 nodes: over the bound, under 6x the bound once estimated, so the estimate
    // admits it. The build runs under a node budget, so it is stopped on the way past the bound with the same
    // refusal `assertDrawable` would have made of the finished scene (test/build-stops-at-the-node-bound.test.ts).
    expect(() => limit.buildStoredScene(grid("line", 1024, 64))).toThrow(limit.SceneTooLargeError);
    expect(built).toHaveLength(1);
  });
  it("a realistic chart still builds through the same door", () => {
    expect(limit.buildStoredScene(grid("line", 1000, 20)).nodes.length).toBeGreaterThan(1000);
    expect(built).toHaveLength(1);
  });
});
