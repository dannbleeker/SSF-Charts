import { afterEach, describe, expect, it, vi } from "vitest";
import {
  CHART_PARTS_TAG,
  CHART_TAG,
  insertSceneIntoSlide,
  listChartsInDeck,
  updateChartsInSlides,
} from "../src/render/powerpoint";
import { CHART_OWNER_TAG, MAX_PART_IDS } from "../src/render/chart-tags";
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

async function slideOfCharts(charts: number) {
  const slide = makeSlide("s1");
  installHost([slide], [], slide, (v) => v !== "1.8");
  const scene = buildChart(config);
  for (let i = 0; i < charts; i++) await insertSceneIntoSlide(scene, { tagData: "cfg" + i });
  return { slide, scene };
}

async function updateAll(slide: Awaited<ReturnType<typeof slideOfCharts>>) {
  const found = (await listChartsInDeck()).charts;
  const t0 = Date.now();
  await updateChartsInSlides(
    found.map((c, i) => ({ scene: slide.scene, target: c.target, opts: { tagData: "cfg" + i } })),
  );
  return { ms: Date.now() - t0, charts: found.length };
}

/**
 * Who else names a chart's parts is asked of every chart against every shape's
 * parts tag. Every shape on the slide can carry a tag listing every id, so a
 * pairwise walk is shapes x charts x list length (25 s for 120 charts; 78 s
 * under load). One index per slide makes it a walk of each chart's own list.
 */
describe("the check for parts another chart names is not quadratic", () => {
  it("60 charts, every shape's tag listing every id, costs about what the same slide without them does", async () => {
    const calm = await slideOfCharts(60);
    const base = await updateAll(calm);
    const hostile = await slideOfCharts(60);
    const all = hostile.slide.created.map((s) => s.id);
    for (const s of hostile.slide.created) s.tagStore.set(CHART_PARTS_TAG, JSON.stringify(all));
    const got = await updateAll(hostile);
    expect(got.charts).toBe(60);
    expect(got.ms, `hostile ${got.ms} ms against ${base.ms} ms`).toBeLessThan(base.ms * 3 + 2000);
  }, 300000);

  async function overBudget(strip: boolean) {
    const w = await slideOfCharts(2);
    const anchors = w.slide.created.filter((s) => s.tagStore.get(CHART_TAG));
    const first = w.slide.created.filter((s) => !s.tagStore.has(CHART_TAG) && !s.tagStore.has(CHART_PARTS_TAG));
    // Three decoys, each listing a full-size parts list of ids that name nothing: 3 x 131,072 is past what one slide is read for
    const bogus = JSON.stringify(Array.from({ length: MAX_PART_IDS }, (_, i) => `x${i}`));
    for (const decoy of first.slice(0, 3)) decoy.tagStore.set(CHART_PARTS_TAG, bogus);
    // A chart from an older build carries no owner tags on its parts.
    if (strip) for (const sh of w.slide.created) sh.tagStore.delete(CHART_OWNER_TAG);
    const found = (await listChartsInDeck()).charts.filter((c) => c.target.shapeId === anchors[1].id);
    await updateChartsInSlides([{ scene: w.scene, target: found[0].target, opts: { tagData: "cfg1" } }]);
    return w;
  }

  it("a slide whose tags name more ids than the budget parses none of the rest, and deletes nothing it cannot rule on", async () => {
    // An older build's parts name no chart, so the index is all there is, and it ran out.
    const w = await overBudget(true);
    // The slide could not be ruled on, so the update drew the chart again and left its old parts where they were.
    expect(w.slide.created.filter((s) => s.deleted).length).toBeLessThanOrEqual(1);
  }, 300000);

  it("parts that name their chart are still its own to delete when the slide's tags ran the budget out", async () => {
    // The owner tag is the part's own, so nothing a decoy lists or an exhausted index fails to cover can take it away.
    const w = await overBudget(false);
    expect(w.slide.created.filter((s) => s.deleted).length).toBeGreaterThan(3);
  }, 300000);
});
