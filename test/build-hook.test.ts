// @vitest-environment jsdom
/**
 * A config read out of a deck is sized before it is built.
 *
 * `assertDrawable` counts a scene that already exists, and by then a hostile
 * 4096 x 256 config tag has cost ~3.1 million nodes. `assertBuildable` asks an
 * estimator about the CONFIG first, and every site that builds a stored config
 * goes through `buildStoredScene`. The default estimator is core's
 * `estimateNodeCount` (see `test/prebuild-refusal.test.ts`); these tests use stubs.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart, DEFAULT_SIZE } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import {
  assertBuildable,
  buildStoredScene,
  PLACEHOLDER_ESTIMATE,
  SceneTooLargeError,
  useNodeEstimator,
} from "../src/render/scene-limit";
import { MAX_PART_IDS } from "../src/render/chart-tags";
import {
  CHART_PARTS_TAG,
  CHART_TAG,
  insertSceneIntoSlide,
  listChartsInDeck,
  updateChartsInSlides,
} from "../src/render/powerpoint";
import { faults, installHost, makeSlide } from "./helpers/office-host";

afterEach(() => {
  useNodeEstimator();
  faults.refuseGroups = 0;
  vi.unstubAllGlobals();
});

const config = {
  kind: "stacked",
  ...DEFAULT_SIZE,
  data: {
    categories: ["A", "B", "C"],
    series: [
      { name: "S1", values: [3, 4, 5] },
      { name: "S2", values: [1, 2, 3] },
    ],
  },
} as ChartConfig;

describe("assertBuildable", () => {
  it("refuses a config the estimator says is past the bound, and builds nothing", () => {
    expect(() => assertBuildable(config, () => MAX_PART_IDS + 1)).toThrow(SceneTooLargeError);
  });
  it("allows exactly the bound", () => {
    expect(() => assertBuildable(config, () => MAX_PART_IDS)).not.toThrow();
  });
  it("refuses an estimate that is not a number: what cannot be sized is not built", () => {
    expect(() => assertBuildable(config, () => NaN)).toThrow(SceneTooLargeError);
  });
  it("the placeholder refuses nothing", () => {
    expect(PLACEHOLDER_ESTIMATE(config)).toBe(0);
    expect(() => assertBuildable(config, PLACEHOLDER_ESTIMATE)).not.toThrow();
  });
  it("buildStoredScene builds what the estimator allows and refuses what it does not", () => {
    expect(buildStoredScene(config, () => 10).nodes.length).toBe(buildChart(config).nodes.length);
    expect(() => buildStoredScene(config, () => Infinity)).toThrow(SceneTooLargeError);
  });
});

describe("the sites that build a stored config ask the estimator", () => {
  /** An original and a Ctrl+D copy of it, loose, the copy carrying the original's parts list. */
  async function pair() {
    const slide = makeSlide("s1");
    installHost([slide], [], slide, (v) => v !== "1.8");
    const scene = buildChart(config);
    faults.refuseGroups = 1000;
    await insertSceneIntoSlide(scene, { tagData: JSON.stringify(config), left: 20, top: 20 });
    const n = slide.created.length;
    await insertSceneIntoSlide(scene, { tagData: JSON.stringify(config), left: 330, top: 200 });
    faults.refuseGroups = 0;
    const original = slide.created.slice(0, n);
    const copy = slide.created.slice(n);
    const anchor = original.find((s) => s.tagStore.get(CHART_TAG))!;
    const copyAnchor = copy.find((s) => s.tagStore.get(CHART_TAG))!;
    copyAnchor.tagStore.set(CHART_PARTS_TAG, anchor.tagStore.get(CHART_PARTS_TAG)!);
    return { original, copy, anchor };
  }

  it("an estimator that refuses is asked, and the update deletes none of the other chart's parts", async () => {
    const { original, copy, anchor } = await pair();
    const asked = vi.fn(() => MAX_PART_IDS + 1);
    useNodeEstimator(asked);
    const found = (await listChartsInDeck()).charts.filter((c) => c.target.shapeId === anchor.id);
    const next = { ...config, kind: "clustered" } as ChartConfig;
    try {
      await updateChartsInSlides([
        { scene: buildChart(next), target: found[0].target, opts: { tagData: JSON.stringify(next) } },
      ]);
    } catch {
      /* a refused update may refuse */
    }
    expect(asked, "no build site asked the estimator").toHaveBeenCalled();
    // What the update may delete is decided by each part's owner tag, and no stored scene is read for it. The
    // original's own parts are the original's to replace; the copy's shapes are nobody's to take.
    expect(
      copy.filter((s) => s.deleted).map((s) => s.name),
      "shapes of the other chart were deleted on the strength of a scene that was never built",
    ).toEqual([]);
    void original;
    void anchor;
  });

  it("an estimator that allows is asked too, and the update goes ahead as before", async () => {
    const { original, anchor } = await pair();
    const asked = vi.fn(() => 0);
    useNodeEstimator(asked);
    const found = (await listChartsInDeck()).charts.filter((c) => c.target.shapeId === anchor.id);
    const next = { ...config, data: { ...config.data, categories: ["Renamed", "B", "C"] } } as ChartConfig;
    await updateChartsInSlides([
      { scene: buildChart(next), target: found[0].target, opts: { tagData: JSON.stringify(next) } },
    ]);
    expect(asked).toHaveBeenCalled();
    expect(original.find((s) => s.tagStore.get(CHART_TAG))!.tagStore.get(CHART_TAG)).toContain("Renamed");
  });
});
