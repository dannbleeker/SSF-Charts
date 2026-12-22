/**
 * A chart's parts tag, origin tag and part names come from a deck the user may
 * not have written. Each is bounded or checked before it can delete or move
 * anything.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import {
  CHART_PARTS_TAG,
  CHART_TAG,
  insertSceneIntoSlide,
  listChartsInDeck,
  updateChartsInSlides,
} from "../src/render/powerpoint";
import { MAX_PART_IDS, originOf, partIdsOf } from "../src/render/chart-tags";
import { isEngineName } from "../src/render/part-evidence";
import { buildChart, DEFAULT_SIZE } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { installHost, makeSlide } from "./helpers/office-host";

afterEach(() => vi.unstubAllGlobals());

const config: ChartConfig = {
  kind: "stacked",
  ...DEFAULT_SIZE,
  data: {
    categories: ["A", "B"],
    series: [
      { name: "S1", values: [3, 4] },
      { name: "S2", values: [1, 2] },
    ],
  },
};
const tag = (v: unknown) => ({ value: JSON.stringify(v), isNullObject: false }) as never;

async function twoCharts() {
  const slide = makeSlide("s1");
  installHost([slide], [], slide, (v) => v !== "1.8");
  const scene = buildChart(config);
  await insertSceneIntoSlide(scene, { tagData: "cfgB" });
  const nB = slide.created.length;
  const B = slide.created.slice(0, nB);
  const bAnchor = B.find((s) => s.tagStore.get(CHART_TAG))!;
  await insertSceneIntoSlide(scene, { tagData: "cfgA" });
  const aAnchor = slide.created.slice(nB).find((s) => s.tagStore.get(CHART_TAG))!;
  return { scene, B, bAnchor, aAnchor };
}

describe("a parts tag listing another chart's anchor", () => {
  it.each([true, false])("never deletes that chart's anchor (B keeps its own parts tag: %s)", async (keep) => {
    const w = await twoCharts();
    if (!keep) w.bAnchor.tagStore.delete(CHART_PARTS_TAG);
    w.aAnchor.tagStore.set(CHART_PARTS_TAG, JSON.stringify([w.bAnchor.id]));
    const found = (await listChartsInDeck()).charts.filter((c) => c.target.shapeId === w.aAnchor.id);
    await updateChartsInSlides([{ scene: w.scene, target: found[0].target, opts: { tagData: "cfgA" } }]);
    expect(w.bAnchor.deleted, "another chart's anchor was deleted").toBeFalsy();
  });
});

describe("bounded tag reads", () => {
  it("caps the parts list and each id", () => {
    const ids = Array.from({ length: MAX_PART_IDS + 500 }, (_, i) => "s" + i);
    expect(partIdsOf(tag(ids))!.length).toBe(MAX_PART_IDS);
    expect(partIdsOf(tag(["x".repeat(65), "ok"]))).toEqual(["ok"]);
  });
  it("rejects an origin no slide can hold", () => {
    expect(originOf(tag([1e300, 1e300, 0, 0]))).toBeUndefined();
    expect(originOf(tag([-1e15, 5, 0, 0]))).toBeUndefined();
    expect(originOf(tag([10, 20, 10, 20]))).toEqual({ left: 10, top: 20, anchorLeft: 10, anchorTop: 20 });
  });
  it("does not own an over-long name, and tests a long one in linear time", () => {
    const t0 = Date.now();
    expect(isEngineName("a" + "-1".repeat(100000))).toBe(false);
    expect(Date.now() - t0).toBeLessThan(200);
    expect(isEngineName("seg-0-2")).toBe(true);
  });
});
