// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart, DEFAULT_SIZE } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { CHART_DRAW_TAG } from "../src/render/chart-tags";
import {
  insertSceneIntoSlide,
  listChartsInDeck,
  updateChartsInSlides,
  type EditTarget,
} from "../src/render/powerpoint";
import { faults, installHost, makeSlide } from "./helpers/office-host";

/**
 * A TARGET AN UPDATE HANDS BACK CARRIES THE NONCE THE ANCHOR NOW HOLDS.
 *
 * Round 32 proves an update's anchor by its draw nonce (`ownAnchors`), but only where the target has one: a target
 * with none falls back to the config tag's presence, which another real chart that took the id carries too. The
 * target an update returns is what the pane keeps for the next update, so each route that builds one has to carry the
 * nonce of the anchor it names: a normal redraw, a redraw grouping was refused for (ungrouped), a picture, and an
 * in-place edit (which keeps the anchor and so its nonce). An ungrouped chart's nonce used to be written by a second,
 * by-id lookup of its anchor, so on a host that refuses by-id lookups (the web host's usual refusal) the redraw landed
 * with the nonce on the anchor and none on the target. It rides the config tag's own sync now.
 */
afterEach(() => {
  vi.unstubAllGlobals();
  faults.refuseGroups = 0;
  faults.refuseShapeById = false;
  faults.refuseGroupReadTimes = 0;
});
const PNG = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";
const mk = (title: string, v = 4, extra = false) =>
  ({
    kind: "stacked",
    ...DEFAULT_SIZE,
    title,
    data: {
      categories: extra ? ["A", "B", "C", "D"] : ["A", "B"],
      series: [{ name: "S1", values: extra ? [3, v, 5, 6] : [3, v] }],
    },
  }) as ChartConfig;
/** A change that cannot be written in place: the scene has other marks, so the chart is redrawn. */
const bigger = mk("A edited", 4, true);

async function drawn(opts: { picture?: boolean } = {}) {
  const slide = makeSlide("s1");
  installHost([slide]);
  const cfg = mk("A");
  await insertSceneIntoSlide(buildChart(cfg), {
    tagData: JSON.stringify(cfg),
    left: 20,
    top: 20,
    ...(opts.picture ? { pictureBase64: PNG } : {}),
  });
  const [{ target }] = (await listChartsInDeck()).charts;
  return { slide, target };
}
async function update(target: EditTarget, next: ChartConfig, picture = false): Promise<EditTarget> {
  const [got] = await updateChartsInSlides([
    {
      scene: buildChart(next),
      target,
      opts: { tagData: JSON.stringify(next), ...(picture ? { pictureBase64: PNG } : {}) },
    },
  ]);
  return got;
}
const heldBy = (slide: { created: { id: string; tagStore: Map<string, string> }[] }, t: EditTarget) =>
  slide.created.find((s) => s.id === t.shapeId)?.tagStore.get(CHART_DRAW_TAG);
const HEX = /^[0-9a-f]{32}$/;

describe("a target an update returns carries the draw nonce of the anchor it names", () => {
  it("a normal grouped redraw", async () => {
    const { slide, target } = await drawn();
    const got = await update(target, bigger);
    expect(got.shapeId, "redrawn: a new anchor").not.toBe(target.shapeId);
    expect(got.nonce).toMatch(HEX);
    expect(got.nonce).toBe(heldBy(slide, got));
  }, 60000);

  for (const byId of [false, true]) {
    it(`a redraw grouping was refused for${byId ? ", on a host that refuses by-id lookups too" : ""}`, async () => {
      const { slide, target } = await drawn();
      faults.refuseGroups = 100000;
      if (byId) faults.refuseShapeById = true;
      const got = await update(target, bigger);
      faults.refuseShapeById = false;
      expect(got.looseUngrouped, "ungrouped: the grouping was refused").toBe(true);
      expect(got.nonce).toMatch(HEX);
      expect(got.nonce).toBe(heldBy(slide, got));
    }, 60000);

    it(`a picture redraw${byId ? ", on a host that refuses by-id lookups" : ""}`, async () => {
      const { slide, target } = await drawn({ picture: true });
      if (byId) faults.refuseShapeById = true;
      const got = await update(target, bigger, true);
      faults.refuseShapeById = false;
      expect(got.shapeId, "redrawn: a new anchor").not.toBe(target.shapeId);
      expect(got.nonce).toMatch(HEX);
      expect(got.nonce).toBe(heldBy(slide, got));
    }, 60000);
  }

  it("an in-place edit keeps the anchor and its nonce", async () => {
    const { slide, target } = await drawn();
    const got = await update(target, mk("A", 9));
    expect(got.shapeId, "written in place: the same anchor").toBe(target.shapeId);
    expect(got.nonce).toBe(target.nonce);
    expect(got.nonce).toBe(heldBy(slide, got));
  }, 60000);

  it("a chart whose nonce was never written is handed back without one, never with a wrong one", async () => {
    const { slide, target } = await drawn();
    // The host refuses every tag write: neither the config nor a nonce lands, so there is nothing for a target to name.
    faults.refuseTagWrites = 1000;
    const got = await update(target, bigger);
    faults.refuseTagWrites = 0;
    expect(heldBy(slide, got)).toBeUndefined();
    expect(got.nonce).toBeUndefined();
  }, 60000);
});
