// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { estimateOfficeShapes } from "../src/core/scene";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";
import {
  _resetSlideSizeCache,
  insertSceneIntoSlide,
  listChartsInDeck,
  updateChartInSlide,
} from "../src/render/powerpoint";
import { shapesLeftIn, shapesLeftSentences } from "../src/taskpane/failed-draw";
import { faults, installHost, makeSlide } from "./helpers/office-host";

/**
 * AN UPDATE THAT KEPT PART OF THE OLD CHART SAID "DONE".
 *
 * An ungrouped chart's old parts are deleted only on proof that they are its own (an owner tag, an engine-style
 * name). When the read that carries the proof comes back short or hollow (`readsMissingFirst`,
 * `hollowNameReads`) the parts that cannot be proven stay, which is the safe half and was said by nothing: 133
 * shapes for a 67-shape chart, and 39 to 44 for a 38-shape one, both reported as a plain success.
 *
 * The update now counts what it kept from the list it was asked about and reports it as `leftKept`, which the
 * pane words as "the old chart's other N shapes could not be identified and were left on the slide". Nothing extra is
 * deleted to make the count come out: the shapes stay, and the answer says so.
 */
afterEach(() => {
  vi.unstubAllGlobals();
  faults.refuseGroups = 0;
  faults.hollowNameReads = 0;
  faults.readsMissingFirst = 0;
  faults.readsMissing = 0;
});

const live = (s: { deleted?: boolean; type?: string }) => !s.deleted && s.type !== "group";
const cfgOf = (kind: string, title: string): ChartConfig => ({
  ...(JSON.parse(JSON.stringify(sampleConfig(kind as never))) as ChartConfig),
  title,
  width: 480,
  height: 300,
});

async function insertThenUpdate(kind: string, fault: () => void) {
  const slide = makeSlide("s1");
  installHost([slide], [], slide);
  _resetSlideSizeCache();
  const c1 = cfgOf(kind, "A");
  faults.refuseGroups = 100000;
  const t = await insertSceneIntoSlide(buildChart(c1), {
    tagData: JSON.stringify(c1),
    left: 20,
    top: 20,
    slideId: "s1",
  });
  faults.refuseGroups = 0;
  const found = (await listChartsInDeck()).charts.find((c) => c.target.shapeId === t!.shapeId)!;
  const c2 = cfgOf(kind, "B");
  const scene = buildChart(c2);
  fault();
  const next = await updateChartInSlide(scene, found.target, { tagData: JSON.stringify(c2) });
  faults.hollowNameReads = 0;
  faults.readsMissingFirst = 0;
  return { slide, next, want: estimateOfficeShapes(scene), before: slide.created.filter(live).length };
}

describe("an update that leaves old parts says how many", () => {
  it("words one kept shape and several, and adds them to the estimate's sentence", () => {
    expect(shapesLeftSentences({ leftKept: 1 })).toEqual([
      "The old chart's other shape could not be identified and was left on the slide.",
    ]);
    expect(shapesLeftSentences({ leftKept: 3 })).toEqual([
      "The old chart's other 3 shapes could not be identified and were left on the slide.",
    ]);
    expect(shapesLeftIn([{ leftKept: 2 }, { leftBehind: 1 }])).toBe(
      "The old chart's other 3 shapes could not be identified and were left on the slide.",
    );
  });

  it("a clean update leaves exactly the new chart and says nothing", async () => {
    const { slide, next, want } = await insertThenUpdate("heatmap", () => {});
    expect(slide.created.filter(live).length).toBe(want);
    expect(next?.leftKept).toBeUndefined();
    expect(next?.leftBehindUnknown).toBeUndefined();
  });

  for (const n of [1, 2, 3]) {
    it(`hollow name reads (${n}): every old shape still on the slide is counted`, async () => {
      const { slide, next, want } = await insertThenUpdate("heatmap", () => (faults.hollowNameReads = n));
      const extra = slide.created.filter(live).length - want;
      expect(extra, "the fault was meant to keep old parts").toBeGreaterThan(0);
      expect(next?.leftKept).toBe(extra);
      expect(shapesLeftSentences(next!).join(" ")).toContain("could not be identified and were left on the slide");
    });
  }

  for (const n of [1, 3, 6]) {
    it(`a short first id read (${n}): asked again, so the old chart goes and nothing is left`, async () => {
      const { slide, next, want } = await insertThenUpdate("boxplot", () => (faults.readsMissingFirst = n));
      // The first listing is the one a parts list is cut down by: the n shapes it hid were neither deleted nor said.
      expect(slide.created.filter(live).length).toBe(want);
      expect(next?.leftKept).toBeUndefined();
    });
  }

  it("a partial group's loose shapes are said again by the next update of the same session", async () => {
    const slide = makeSlide("s1");
    installHost([slide], [], slide);
    const c = cfgOf("clustered", "P");
    faults.readsMissing = 3;
    const t = await insertSceneIntoSlide(buildChart(c), {
      tagData: JSON.stringify(c),
      left: 20,
      top: 20,
      slideId: "s1",
    });
    faults.readsMissing = 0;
    expect(t?.looseShapes).toBe(3);
    const c2 = cfgOf("clustered", "Q");
    const next = await updateChartInSlide(buildChart(c2), t!, { tagData: JSON.stringify(c2) });
    expect(next?.leftKept, "the 3 loose shapes of the old chart are still on the slide").toBe(3);
  });
});
