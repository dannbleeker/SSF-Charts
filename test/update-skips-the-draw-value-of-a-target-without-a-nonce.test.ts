// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart, DEFAULT_SIZE } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { CHART_DRAW_TAG } from "../src/render/chart-tags";
import { insertSceneIntoSlide, listChartsInDeck, updateChartsInSlides } from "../src/render/powerpoint";
import type { EditTarget } from "../src/render/powerpoint";
import { installHost, makeSlide, tagValueLoads } from "./helpers/office-host";

/**
 * AN UPDATE DOES NOT RE-TRANSFER A DRAW TAG THE SCAN ALREADY REFUSED.
 *
 * A hostile anchor can carry a draw-tag value of any size. The scan drops a nonce over the cap, so that chart's target has
 * none, and the update's resolve sync used to ask for the draw tag VALUE of every target regardless: the huge value was
 * transferred again on every update, auto-update and Same Scale, outside every budget. The value is only read where the
 * target remembers a nonce to compare it with.
 */
afterEach(() => vi.unstubAllGlobals());
const mk = (title: string) =>
  ({
    kind: "stacked",
    ...DEFAULT_SIZE,
    title,
    data: { categories: ["A", "B"], series: [{ name: "S1", values: [3, 4] }] },
  }) as ChartConfig;

async function oneChart() {
  const slide = makeSlide("s1");
  installHost([slide]);
  const a = mk("A");
  await insertSceneIntoSlide(buildChart(a), { tagData: JSON.stringify(a), left: 20, top: 20 });
  const [target] = (await listChartsInDeck()).charts.map((c) => c.target);
  return { slide, target, shape: slide.created.find((s) => s.id === target.shapeId)! };
}
const push = (c: ChartConfig, target: EditTarget) => [
  { scene: buildChart(c), target, opts: { tagData: JSON.stringify(c) } },
];

describe("the update resolve and the draw tag value", () => {
  it("does not ask for the draw tag value of a target whose scan refused it as too long", async () => {
    const { shape } = await oneChart();
    shape.tagStore.set(CHART_DRAW_TAG, "1".repeat(300));
    const [hostile] = (await listChartsInDeck()).charts.map((c) => c.target);
    expect(hostile.nonce, "the scan kept an over-cap nonce").toBeUndefined();
    tagValueLoads.length = 0;
    await updateChartsInSlides(push(mk("A edited"), hostile), () => undefined);
    expect(tagValueLoads.filter((k) => k === CHART_DRAW_TAG)).toEqual([]);
  }, 60000);

  it("still reads it where the target holds a nonce to compare", async () => {
    const { target } = await oneChart();
    expect(target.nonce).toBeTruthy();
    tagValueLoads.length = 0;
    await updateChartsInSlides(push(mk("A edited"), target), () => undefined);
    expect(tagValueLoads.filter((k) => k === CHART_DRAW_TAG).length).toBeGreaterThan(0);
  }, 60000);
});
