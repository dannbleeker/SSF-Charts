// @vitest-environment jsdom
/**
 * A parts list is deck content: a forged one repeating an id the chart owns used to inflate the number of
 * shapes the delete was asked to remove, so `still >= of` failed and a host that ignored the delete was
 * read as having taken part of it ("partial") instead of none ("unchanged"). The ids are counted once. A redraw now draws the new
 * chart first and deletes the old one after it is whole, so the ignored delete is the one that follows a GOOD redraw, and what it
 * answers is how many of the old chart's shapes stay.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart, DEFAULT_SIZE } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import {
  CHART_PARTS_TAG,
  insertSceneIntoSlide,
  listChartsInDeck,
  updateChartsInSlides,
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
  it("reads an ignored delete after a good redraw as every owned shape kept, each counted once", async () => {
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

    const oldIds = new Set(slide.created.filter((x) => !x.deleted).map((x) => x.id));
    faults.refuseShapeDelete = true;
    const seen: unknown[] = [];
    const done = await updateChartsInSlides(
      [{ scene: buildChart(second), target, opts: { tagData: JSON.stringify(second) } }],
      (_it, err) => seen.push(err),
    );

    expect(seen, "the new chart was drawn whole, so the redraw did not fail").toHaveLength(0);
    const stillThere = slide.created.filter((x) => !x.deleted && oldIds.has(x.id)).length;
    expect(stillThere, "precondition: the host ignored the delete").toBeGreaterThan(2);
    const answer = done[0] as { oldNotRemoved?: number; oldUnconfirmed?: boolean };
    expect(answer.oldNotRemoved, "each owned id is counted once, whatever the forged list repeats").toBe(stillThere);
    expect(answer.oldNotRemoved).toBeLessThan(forged.length);
    expect(answer.oldUnconfirmed, "the listing named them all: nothing is unconfirmed").toBeUndefined();
  }, 60000);
});
