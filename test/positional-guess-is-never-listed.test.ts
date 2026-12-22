// @vitest-environment jsdom
/**
 * A shape the re-read guessed at by position is never listed or owner-tagged as a chart's part.
 *
 * When the host will not read any id back (`withOwnId: 0`) the pre-grouping re-read falls back to
 * "the last N shapes of the slide". On a slide where a batch drew two charts, the last N of the
 * listing are the SECOND chart's shapes for both of them, and `wholeMatch` fed that guess to the
 * parts tag as the first chart's own list: two charts naming the same shapes, owner-tagged for
 * whichever wrote last, and deleted by the next Update of either. The guess may still be used to
 * group (which is tied to a group the host made, not a list of ids); it may at most leave strays.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import {
  CHART_OWNER_TAG,
  CHART_PARTS_TAG,
  CHART_TAG,
  insertSceneIntoSlide,
  listChartsInDeck,
  updateChartsInSlides,
} from "../src/render/powerpoint";
import { _setReReadRetryDelayForTest } from "../src/render/powerpoint";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";
import { faults, installHost, makeSlide } from "./helpers/office-host";
import { ownerValueOf } from "./helpers/owner-value";

afterEach(() => {
  vi.unstubAllGlobals();
  faults.refuseGroups = 0;
  faults.noIdInCreatingSync = false;
  _setReReadRetryDelayForTest(1_500);
});

describe("a host that reads no id back, and a batch that redraws two charts on one slide", () => {
  it("lists no shape the other chart drew, and owner-tags none", async () => {
    _setReReadRetryDelayForTest(0);
    const slide = makeSlide("s1");
    installHost([slide], [], slide, (v) => v !== "1.8");
    const cfg = sampleConfig("clustered");
    for (const left of [20, 400]) {
      faults.refuseGroups = 1000;
      await insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), left, top: 20 });
      faults.refuseGroups = 0;
    }
    const found = (await listChartsInDeck()).charts;
    expect(found).toHaveLength(2);
    const next = { ...cfg, kind: "pie" } as ChartConfig;
    faults.refuseGroups = 1000;
    faults.noIdInCreatingSync = true;
    await updateChartsInSlides(
      found.map((c) => ({ scene: buildChart(next), target: c.target, opts: { tagData: JSON.stringify(next) } })),
    );
    faults.refuseGroups = 0;
    const live = slide.created.filter((s) => !s.deleted);
    const anchors = live.filter((s) => s.tagStore.get(CHART_TAG));
    expect(anchors).toHaveLength(2);
    const lists = anchors.map((a) => JSON.parse(a.tagStore.get(CHART_PARTS_TAG) ?? "[]") as string[]);
    const shared = lists[0].filter((id) => lists[1].includes(id));
    expect(shared, "the two charts list the same shapes").toEqual([]);
    for (const [k, a] of anchors.entries())
      for (const id of lists[k]) {
        const part = live.find((s) => s.id === id)!;
        expect(part.tagStore.get(CHART_OWNER_TAG), `part ${id} of chart ${k}`).toBe(ownerValueOf(a));
      }
  });
});
