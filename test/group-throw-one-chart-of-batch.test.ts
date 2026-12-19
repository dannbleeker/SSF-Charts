import { afterEach, describe, expect, it, vi } from "vitest";
import {
  CHART_PARTS_TAG,
  CHART_SCENE_TAG,
  CHART_TAG,
  insertSceneIntoSlide,
  listChartsInDeck,
  updateChartsInSlides,
} from "../src/render/powerpoint";
import { buildChart, DEFAULT_SIZE } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { faults, installHost, makeSlide, type FakeSlide } from "./helpers/office-host";

const refuseKey = "refuseGroups" as const;
afterEach(() => {
  vi.unstubAllGlobals();
  Object.defineProperty(faults, refuseKey, { value: 0, writable: true, configurable: true, enumerable: true });
});

const cfgFor = (v: number): ChartConfig => ({
  kind: "stacked",
  ...DEFAULT_SIZE,
  data: { categories: ["A", "B"], series: [{ name: "S1", values: [v, v + 1] }] },
});

const live = (s: FakeSlide) => s.created.filter((x) => !x.deleted);

/**
 * One try wrapped every chart's addGroup AND the sync, so a synchronous addGroup
 * throw for the SECOND chart left the first chart grouped on the slide but
 * reported ungrouped: its config tag went on a member and the parts-tag fallback
 * ran, for a chart that had a group to carry both.
 */
describe("a batch whose second chart's addGroup throws", () => {
  it("still reports the first chart grouped, with its config tag on the group", async () => {
    const s1 = makeSlide("g1");
    const s2 = makeSlide("g2");
    installHost([s1, s2]);
    for (const [i, s] of [s1, s2].entries())
      await insertSceneIntoSlide(buildChart(cfgFor(i)), { tagData: JSON.stringify(cfgFor(i)), slideId: s.id });
    // Without a fingerprint the in-place route refuses, and the update redraws and regroups.
    for (const sl of [s1, s2])
      live(sl)
        .find((x) => x.tagStore.get(CHART_TAG))!
        .tagStore.delete(CHART_SCENE_TAG);
    const found = (await listChartsInDeck()).charts;
    expect(found.length).toBe(2);
    // The second addGroup call of the batch throws synchronously; every other one works.
    let calls = 0;
    Object.defineProperty(faults, refuseKey, {
      configurable: true,
      enumerable: true,
      get: () => (++calls === 2 ? 1 : 0),
      set: () => {},
    });
    // A different kind, so the update redraws rather than patching in place.
    const redrawn = (i: number): ChartConfig => ({ ...cfgFor(i + 5), kind: "clustered" });
    await updateChartsInSlides(
      found.map((c, i) => ({
        scene: buildChart(redrawn(i)),
        target: c.target,
        opts: { tagData: JSON.stringify(redrawn(i)) },
      })),
    );
    const first = live(s1).filter((x) => x.tagStore.get(CHART_TAG));
    expect(first.length, "one config tag on the first chart").toBe(1);
    expect(first[0].type, "the config tag is on the group, not on a member").toBe("group");
    expect(first[0].tagStore.get(CHART_PARTS_TAG), "no parts-tag fallback for a grouped chart").toBeUndefined();
  });
});
