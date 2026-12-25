// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";
import { insertSceneIntoSlide, updateChartInSlide } from "../src/render/powerpoint";
import { shapesLeftIn, shapesLeftSentences } from "../src/taskpane/failed-draw";
import { faults, installHost, makeSlide } from "./helpers/office-host";

/**
 * A GROUP THAT HELD ONLY SOME OF THE CHART WAS REPORTED AS A WHOLE CHART.
 *
 * With `readsMissing = 3` the host's id listing hides three of the chart's shapes. The matcher groups the majority it
 * can name (the owner's call of 2026-08-19: a chart that is editable beats a chart that is whole and lost its
 * config) and the other three sit loose beside the group. The insert said nothing: `grouped`, no flag.
 *
 * Those shapes cannot be listed for a later Update to delete (the ids the host will not read back are the only ones
 * the draw holds, and a delete by an unconfirmed id is how a cleanup becomes a data loss), so the answer is to SAY
 * it: the target carries `looseShapes`, the pane words it, and the next Update of that target says the old chart's
 * loose shapes stayed. Nothing is deleted.
 */
afterEach(() => {
  vi.unstubAllGlobals();
  faults.readsMissing = 0;
  faults.faultShapeGetCount = false;
});

const cfg: ChartConfig = { ...sampleConfig("clustered"), title: "P", width: 480, height: 300 };
const live = (s: { deleted?: boolean; type?: string }) => !s.deleted && s.type !== "group";

describe("a chart grouped from a subset", () => {
  it("still names the loose shapes when the host cannot count the shapes of a slide", async () => {
    const slide = makeSlide("s1");
    installHost([slide], [], slide);
    faults.readsMissing = 3;
    faults.faultShapeGetCount = true;
    const t = await insertSceneIntoSlide(buildChart(cfg), {
      tagData: JSON.stringify(cfg),
      left: 20,
      top: 20,
      slideId: "s1",
    });
    expect(t?.looseShapes).toBe(3);
  });

  it("a whole group says nothing", async () => {
    const slide = makeSlide("s1");
    installHost([slide], [], slide);
    const t = await insertSceneIntoSlide(buildChart(cfg), {
      tagData: JSON.stringify(cfg),
      left: 20,
      top: 20,
      slideId: "s1",
    });
    expect(t?.looseShapes).toBeUndefined();
  });

  it("names how many shapes sit outside the group", async () => {
    const slide = makeSlide("s1");
    installHost([slide], [], slide);
    faults.readsMissing = 3;
    const t = await insertSceneIntoSlide(buildChart(cfg), {
      tagData: JSON.stringify(cfg),
      left: 20,
      top: 20,
      slideId: "s1",
    });
    faults.readsMissing = 0;
    const group = slide.created.find((s: any) => !s.deleted && s.type === "group") as any;
    const inside = new Set(((group?.grouped ?? []) as any[]).filter((k) => !k.deleted));
    const outside = slide.created.filter((s: any) => live(s) && !inside.has(s)).length;
    expect(outside, "the fault was meant to leave shapes outside the group").toBe(3);
    expect(t?.looseShapes).toBe(outside);
    expect(t?.lost).toBeUndefined();
  });

  it("says it for an Update's redraw too, and for the next Update's old chart nothing is guessed", async () => {
    const slide = makeSlide("s1");
    installHost([slide], [], slide);
    const first = await insertSceneIntoSlide(buildChart(cfg), {
      tagData: JSON.stringify(cfg),
      left: 20,
      top: 20,
      slideId: "s1",
    });
    // A different kind, so the update redraws the chart instead of editing it in place.
    const next: ChartConfig = { ...sampleConfig("stacked"), title: "Q", width: 480, height: 300 };
    faults.readsMissing = 3;
    const t = await updateChartInSlide(buildChart(next), first!, { tagData: JSON.stringify(next) });
    faults.readsMissing = 0;
    expect(t?.looseShapes).toBe(3);
  });

  it("is worded for one shape and for several, in the insert, the update and the deck-wide run", () => {
    expect(shapesLeftSentences({ looseShapes: 1 })).toEqual([
      "1 shape could not be grouped and sits loose on the slide — move or delete it along with the rest.",
    ]);
    expect(shapesLeftSentences({ looseShapes: 3 })).toEqual([
      "3 shapes could not be grouped and sit loose on the slide — move or delete them along with the rest.",
    ]);
    expect(shapesLeftIn([{ looseShapes: 1 }, { looseShapes: 2 }])).toContain("3 shapes could not be grouped");
  });
});
