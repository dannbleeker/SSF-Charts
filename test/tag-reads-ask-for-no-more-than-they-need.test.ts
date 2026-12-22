// @vitest-environment jsdom
/**
 * An update asked for the scene fingerprint tag of EVERY chart it rewrites, in one sync. A fingerprint is seven
 * characters; at the real 32 MiB tag cap twenty charts were 640 MiB (a 32 MiB tag of repeated bytes is ~32 KB in a .pptx).
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart, DEFAULT_SIZE } from "../src/core/chart";
import {
  CHART_SCENE_TAG,
  insertSceneIntoSlide,
  listChartsInDeck,
  updateChartsInSlides,
} from "../src/render/powerpoint";
import { CHART_TAG } from "../src/render/chart-tags";
import { installHost, makeSlide, tagValueLoads } from "./helpers/office-host";

afterEach(() => vi.unstubAllGlobals());

const MIB = 1024 * 1024;
const BIG = "1".repeat(32 * MIB);

describe("an update does not ask for the scene tag text of every chart", () => {
  it("20 charts whose scene tag is 32 MiB: at most two are asked, and every chart is still updated", async () => {
    const cfg = {
      kind: "stacked",
      ...DEFAULT_SIZE,
      data: { categories: ["A", "B"], series: [{ name: "S", values: [1, 2] }] },
    } as never;
    const slide = makeSlide("s1");
    installHost([slide], [], slide);
    const scene = buildChart(cfg);
    for (let i = 0; i < 20; i++)
      await insertSceneIntoSlide(scene, { tagData: JSON.stringify(cfg), left: 5 + i * 3, top: 5 + i * 3 });
    for (const s of slide.created) if (s.tagStore.get(CHART_TAG)) s.tagStore.set(CHART_SCENE_TAG, BIG);
    const found = (await listChartsInDeck()).charts;
    tagValueLoads.length = 0;
    const done = await updateChartsInSlides(
      found.map((c) => ({ scene: buildChart(cfg), target: c.target, opts: { tagData: JSON.stringify(cfg) } })),
    );
    const sceneLoads = tagValueLoads.filter((k) => k === CHART_SCENE_TAG).length;
    expect(sceneLoads * 32 * MIB).toBeLessThanOrEqual(2 * 32 * MIB);
    expect(found).toHaveLength(20);
    // A chart whose fingerprint was not read is redrawn, not skipped.
    expect(done).toHaveLength(20);
  }, 120000);
});
