// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import {
  CHART_PARTS_TAG,
  CHART_TAG,
  insertSceneIntoSlide,
  listChartsInDeck,
  updateChartInSlide,
} from "../src/render/powerpoint";
import { buildChart } from "../src/core/chart";
import { faults, installHost, makeSlide } from "./helpers/office-host";
import { LEFT_BEHIND_UNKNOWN, unlistedOldShapes } from "../src/render/parts-list-kept";
import { shapesLeftIn, shapesLeftSentences } from "../src/taskpane/failed-draw";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";

/**
 * THE "OLD CHART'S OTHER N SHAPES" COUNT IS BUILT FROM A TAG, SO IT IS BOUNDED.
 *
 * An Update of an ungrouped chart with no parts list says how many other shapes it left, counted by
 * building the scene of the anchor's stored config. That config is deck content: a hostile one built a
 * scene of 145,676 shapes (past the 131,072 a slide may hold) in about a second of CPU, for a number no
 * shape on the slide backed. A config whose grid estimates past `LEFT_BEHIND_ESTIMATE_LIMIT` is not built
 * and the pane says the shapes "could not be identified and were left", with no number.
 */
const base = sampleConfig("clustered");
const hostile = (C: number, S: number): string =>
  JSON.stringify({
    ...base,
    data: {
      ...base.data,
      categories: Array.from({ length: C }, (_, i) => "c" + i),
      series: Array.from({ length: S }, (_, s) => ({
        name: "s" + s,
        values: Array.from({ length: C }, (_, i) => (i + s) % 9),
      })),
    },
  } as ChartConfig);

afterEach(() => {
  vi.unstubAllGlobals();
  faults.refuseGroups = 0;
});

const ask = (config: string) =>
  unlistedOldShapes({
    target: { slideId: "s", shapeId: "a" } as never,
    old: { type: "GeometricShape", fill: { type: "Solid" } } as never,
    config: { value: config } as never,
  });

describe("the count of an unlisted chart's other shapes", () => {
  for (const [C, S] of [
    [1000, 20],
    [2000, 40],
    [4096, 40],
    [4096, 80],
  ]) {
    it(`a ${C} x ${S} stored config is not built, and answers "unknown" at once`, () => {
      const cfg = hostile(C, S);
      const t = performance.now();
      const n = ask(cfg);
      const ms = performance.now() - t;
      expect(n, "no number made up from a tag").toBe(LEFT_BEHIND_UNKNOWN);
      expect(ms, "no scene was built").toBeLessThan(150);
    });
  }

  it("an ordinary chart is still counted", () => {
    const n = ask(JSON.stringify(sampleConfig("heatmap")));
    expect(typeof n).toBe("number");
    expect(n as number).toBeGreaterThan(10);
  });

  it("the pane says the shapes were left without a number, and keeps the number when it has one", () => {
    const said = shapesLeftSentences({ leftBehindUnknown: true }).join(" ");
    expect(said).toContain(
      "The old chart's other shapes could not be counted, and some may still be on the slide beside the new chart — check the slide.",
    );
    expect(said).not.toMatch(/\d/);
    expect(shapesLeftSentences({ leftBehind: 12 }).join(" ")).toContain("other 12 shapes");
    expect(shapesLeftIn([{ leftBehind: 3 }, { leftBehindUnknown: true }])).toMatch(
      /other 3 shapes.*other shapes could not/,
    );
  });

  it("an Update of an unlisted chart whose stored config is hostile reports the shapes left, without a number", async () => {
    const heat: ChartConfig = { ...sampleConfig("heatmap"), title: "t0" };
    const slide = makeSlide("s1");
    installHost([slide], [], slide);
    faults.refuseGroups = 100000;
    await insertSceneIntoSlide(buildChart(heat), { tagData: JSON.stringify(heat), left: 43, top: 28 });
    faults.refuseGroups = 0;
    const anchor = slide.created.find((x) => !x.deleted && x.tagStore.has(CHART_TAG))!;
    anchor.tagStore.delete(CHART_PARTS_TAG);
    anchor.tagStore.set(CHART_TAG, hostile(4096, 40));
    const found = (await listChartsInDeck()).charts[0];
    const next = await updateChartInSlide(buildChart({ ...heat, title: "t1" }), found.target, {
      tagData: JSON.stringify({ ...heat, title: "t1" }),
    });
    expect(next?.leftBehind, "no number from a tag").toBeUndefined();
    expect(next?.leftBehindUnknown).toBe(true);
  });
});
