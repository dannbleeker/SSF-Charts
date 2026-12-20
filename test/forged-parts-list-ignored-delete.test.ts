// @vitest-environment jsdom
/**
 * A parts list is deck content: a forged one repeating an id the chart owns used to inflate the number of
 * shapes the delete was asked to remove, so `still >= of` failed and a host that ignored the delete was
 * read as having taken part of it ("partial") instead of none ("unchanged"). The ids are counted once.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart, DEFAULT_SIZE } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import {
  CHART_PARTS_TAG,
  insertSceneIntoSlide,
  listChartsInDeck,
  updateChartsInSlides,
  wreckageOf,
} from "../src/render/powerpoint";
import { faults, installHost, makeSlide } from "./helpers/office-host";

afterEach(() => {
  vi.unstubAllGlobals();
  faults.refuseGroups = 0;
  faults.refuseShapeDelete = false;
});

const cfg = {
  kind: "stacked",
  ...DEFAULT_SIZE,
  data: {
    categories: ["A", "B", "C"],
    series: [
      { name: "S1", values: [3, 4, 5] },
      { name: "S2", values: [1, 2, 3] },
    ],
  },
} as ChartConfig;
const second = { ...cfg, title: "Edited" } as ChartConfig;

describe("a parts list that repeats an owned id", () => {
  it("still reads an ignored delete followed by a failed redraw as 'none removed'", async () => {
    const slide = makeSlide("s1");
    installHost([slide], [], slide);
    faults.refuseGroups = 100000;
    await insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), left: 20, top: 20 });
    const found = (await listChartsInDeck()).charts[0];
    const anchor = slide.created.find((s) => s.id === found.target.shapeId)!;
    const listed = JSON.parse(anchor.tagStore.get(CHART_PARTS_TAG)!) as string[];
    expect(listed.length, "precondition: the chart has parts").toBeGreaterThan(2);
    const forged = [...listed, listed[0], listed[1], listed[1]];
    anchor.tagStore.set(CHART_PARTS_TAG, JSON.stringify(forged));
    const target = { ...found.target, partIds: forged };

    faults.refuseShapeDelete = true;
    let pushes = 0;
    const realPush = slide.created.push.bind(slide.created);
    (slide.created as unknown as { push: (...a: unknown[]) => number }).push = (...a) => {
      if (++pushes === 1) throw new Error("GeneralException: the host refused a queued command");
      return realPush(...(a as never[]));
    };
    const seen: unknown[] = [];
    await updateChartsInSlides(
      [{ scene: buildChart(second), target, opts: { tagData: JSON.stringify(second) } }],
      (_it, err) => seen.push(err),
    ).catch(() => undefined);

    const w = wreckageOf(seen[0]);
    expect(w, "precondition: the failed redraw carries wreckage").toBeTruthy();
    expect(w!.oldNotRemoved, "the old chart is all still there").toBeGreaterThan(0);
    expect(w!.oldNoneRemoved, "none of it was removed").toBe(true);
  }, 60000);
});
