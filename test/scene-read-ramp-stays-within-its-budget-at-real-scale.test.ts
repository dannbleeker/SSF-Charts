// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { buildChart, DEFAULT_SIZE } from "../src/core/chart";
import { CHART_TAG } from "../src/render/chart-tags";
import {
  CHART_SCENE_TAG,
  insertSceneIntoSlide,
  listChartsInDeck,
  updateChartsInSlides,
} from "../src/render/powerpoint";
import { SCENE_BATCH_MAX, SCENE_READ_BUDGET } from "../src/render/scene-tags";
import { installHost, makeSlide, tagValueLoads } from "./helpers/office-host";

const MIB = 1024 * 1024;
const BIG = "1".repeat(32 * MIB); // the real tag cap

describe("the scene read's ramp ceiling and threshold follow its 64 KiB budget", () => {
  it("50 charts, 30 with a real 7-character fingerprint then 20 with a 32 MiB one: at most one ceiling-sized batch past the budget", async () => {
    const cfg = {
      kind: "stacked",
      ...DEFAULT_SIZE,
      data: { categories: ["A", "B"], series: [{ name: "S", values: [1, 2] }] },
    } as never;
    const slide = makeSlide("s1");
    installHost([slide], [], slide);
    const scene = buildChart(cfg);
    for (let i = 0; i < 50; i++)
      await insertSceneIntoSlide(scene, { tagData: JSON.stringify(cfg), left: 5 + i * 3, top: 5 + i * 3 });
    let n = 0;
    for (const s of slide.created) {
      if (!s.tagStore.get(CHART_TAG)) continue;
      s.tagStore.set(CHART_SCENE_TAG, n++ >= 30 ? BIG : "abcdefg");
    }
    const found = (await listChartsInDeck()).charts;
    expect(found.length).toBe(50);
    tagValueLoads.length = 0;
    try {
      await updateChartsInSlides(
        found.map((c) => ({ scene: buildChart(cfg), target: c.target, opts: { tagData: JSON.stringify(cfg) } })),
      );
    } catch {
      // the update's own outcome is not what is measured
    }
    // The first 30 charts are ordinary (7 characters); every value load past them is a 32 MiB tag.
    const loads = tagValueLoads.filter((k) => k === CHART_SCENE_TAG).length;
    const bytes = Math.min(loads, 30) * 7 + Math.max(0, loads - 30) * 32 * MIB;
    expect(bytes).toBeLessThanOrEqual(SCENE_READ_BUDGET + SCENE_BATCH_MAX * 32 * MIB);
  }, 120000);
});
