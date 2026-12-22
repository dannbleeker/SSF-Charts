// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart, DEFAULT_SIZE } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { insertSceneIntoSlide, listChartsInDeck, updateChartsInSlides, CHART_TAG } from "../src/render/powerpoint";
import { faults, installHost, makeShape, makeSlide, type FakeShape, type FakeSlide } from "./helpers/office-host";

afterEach(() => {
  vi.unstubAllGlobals();
  faults.refuseGroups = 0;
  faults.refuseShapeById = false;
  faults.tagsUndefinedOn = 0;
});

const first = {
  kind: "stacked",
  ...DEFAULT_SIZE,
  data: { categories: ["A", "B"], series: [{ name: "S1", values: [3, 4] }] },
} as ChartConfig;
const second = { ...first, title: "Edited" } as ChartConfig;

const wasDeleted = (s: FakeShape): boolean => (s as unknown as { deleted?: boolean }).deleted === true;

/** A chart on a slide, found the way the pane finds it, and the shape that is its anchor. */
async function chartOn(slide: FakeSlide, ungrouped: boolean) {
  installHost([slide]);
  if (ungrouped) faults.refuseGroups = 100000;
  await insertSceneIntoSlide(buildChart(first), { tagData: JSON.stringify(first), left: 20, top: 20 });
  const found = (await listChartsInDeck()).charts[0];
  const anchor = slide.created.find((s) => s.id === found.target.shapeId)!;
  return { target: found.target, anchor };
}

/** The chart is deleted and the user's logo takes its shape id (no config tag, as nothing but a chart carries one). */
function logoTakesTheId(slide: FakeSlide, anchor: FakeShape): FakeShape {
  const logo = makeShape("geometricShape", "rectangle", { left: 20, top: 20, width: 100, height: 50 }) as FakeShape;
  logo.id = anchor.id;
  logo.name = "Customer logo";
  slide.created.splice(slide.created.indexOf(anchor), 1, logo);
  expect(logo.tagStore.has(CHART_TAG)).toBe(false);
  return logo;
}

const update = (target: Awaited<ReturnType<typeof chartOn>>["target"]) =>
  updateChartsInSlides(
    [{ scene: buildChart(second), target, opts: { tagData: JSON.stringify(second) } }],
    () => undefined,
  );

describe("Update never deletes a shape that took over a chart's remembered id", () => {
  for (const ungrouped of [false, true]) {
    const kind = ungrouped ? "ungrouped" : "grouped";

    it(`leaves the user's shape alone and answers for the chart as gone (${kind})`, async () => {
      const slide = makeSlide("s1");
      const { target, anchor } = await chartOn(slide, ungrouped);
      const logo = logoTakesTheId(slide, anchor);
      const next = await update(target);
      expect(wasDeleted(logo), "the user's logo was deleted by an update of a chart that is no longer there").toBe(
        false,
      );
      expect(next, "a chart that is gone has no new target").toHaveLength(0);
      expect(next.perItem).toEqual([null]);
      // And nothing was drawn in its place: an update that inserts is not an update.
      expect(slide.created.filter((s) => !wasDeleted(s) && s.tagStore.has(CHART_TAG))).toHaveLength(0);
    }, 60000);

    it(`still redraws a chart whose anchor is where it was left (${kind})`, async () => {
      const slide = makeSlide("s1");
      const { target, anchor } = await chartOn(slide, ungrouped);
      const next = await update(target);
      expect(wasDeleted(anchor)).toBe(true);
      expect(next).toHaveLength(1);
      const live = slide.created.filter((s) => !wasDeleted(s) && s.tagStore.get(CHART_TAG) === JSON.stringify(second));
      expect(live).toHaveLength(1);
    }, 60000);
  }

  it("also holds when the host refused the by-id lookup and the shape came back from the slide's own listing", async () => {
    const slide = makeSlide("s1");
    const { target, anchor } = await chartOn(slide, true);
    const logo = logoTakesTheId(slide, anchor);
    faults.refuseShapeById = true;
    const next = await update(target);
    expect(wasDeleted(logo), "the re-acquired shape was taken for the chart").toBe(false);
    expect(next).toHaveLength(0);
  }, 60000);

  it("still redraws a chart the slide's own listing gave back after a refused lookup", async () => {
    const slide = makeSlide("s1");
    const { target, anchor } = await chartOn(slide, true);
    faults.refuseShapeById = true;
    const next = await update(target);
    expect(wasDeleted(anchor)).toBe(true);
    expect(next).toHaveLength(1);
  }, 60000);

  it("asks the host again when its tags would not queue, instead of deleting on silence", async () => {
    const slide = makeSlide("s1");
    const { target, anchor } = await chartOn(slide, false);
    const logo = logoTakesTheId(slide, anchor);
    faults.tagsUndefinedOn = 1;
    const next = await update(target);
    expect(wasDeleted(logo)).toBe(false);
    expect(next).toHaveLength(0);
  }, 60000);
});
