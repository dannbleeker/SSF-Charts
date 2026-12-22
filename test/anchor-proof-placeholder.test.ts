// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart, DEFAULT_SIZE } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { insertSceneIntoSlide, listChartsInDeck, updateChartsInSlides } from "../src/render/powerpoint";
import { faults, installHost, makeDatePlaceholder, makeSlide, type FakeShape } from "./helpers/office-host";

/**
 * A PLACEHOLDER UNDER A REUSED ID IS NOT A CHART, AND ASKING IT ABOUT ONE MUST NOT COST THE CHARTS BESIDE IT.
 *
 * A tag read addressed to a date placeholder rejects the whole sync on the web host (office-js#6237). `ownAnchors`
 * asked one of every shape it had no answer for, so a single placeholder that took a deleted chart's id sank the
 * confirmation sync of the batch, and Same Scale lost every legitimate chart it asked about with it.
 */
afterEach(() => {
  vi.unstubAllGlobals();
  faults.refuseGroups = 0;
});
const first = {
  kind: "stacked",
  ...DEFAULT_SIZE,
  data: { categories: ["A", "B"], series: [{ name: "S1", values: [3, 4] }] },
} as ChartConfig;
const second = { ...first, title: "Edited" } as ChartConfig;
const wasDeleted = (s: FakeShape): boolean => (s as unknown as { deleted?: boolean }).deleted === true;

describe("a placeholder that took a chart's id", () => {
  it("is left alone and does not stop the other charts of the batch being redrawn", async () => {
    const slide = makeSlide("s1");
    installHost([slide]);
    faults.refuseGroups = 100000;
    await insertSceneIntoSlide(buildChart(first), { tagData: JSON.stringify(first), left: 20, top: 20 });
    await insertSceneIntoSlide(buildChart(first), { tagData: JSON.stringify(first), left: 400, top: 20 });
    const charts = (await listChartsInDeck()).charts;
    expect(charts).toHaveLength(2);
    const a = slide.created.find((s) => s.id === charts[0].target.shapeId)!;
    const b = slide.created.find((s) => s.id === charts[1].target.shapeId)!;
    const ph = makeDatePlaceholder();
    ph.id = b.id;
    slide.created.splice(slide.created.indexOf(b), 1, ph as unknown as FakeShape);
    const next = await updateChartsInSlides(
      charts.map((c) => ({ scene: buildChart(second), target: c.target, opts: { tagData: JSON.stringify(second) } })),
      () => undefined,
    );
    expect(wasDeleted(ph as unknown as FakeShape), "the placeholder was deleted").toBe(false);
    expect(wasDeleted(a), "chart A, still a chart, was not redrawn because B's id belongs to a placeholder").toBe(true);
    expect(next.length).toBe(1);
    expect(next.unconfirmed, "a placeholder is not a chart that could not be confirmed").toEqual([]);
  }, 60000);
});
