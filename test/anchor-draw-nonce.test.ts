// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart, DEFAULT_SIZE } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { CHART_DRAW_TAG } from "../src/render/chart-tags";
import { insertSceneIntoSlide, listChartsInDeck, updateChartsInSlides, CHART_TAG } from "../src/render/powerpoint";
import { faults, installHost, makeShape, makeSlide, type FakeShape } from "./helpers/office-host";

/**
 * An edit target remembers the draw nonce of the anchor it was read from, and `ownAnchors` requires the shape under
 * the remembered id to hold the same one. Round 31's proof was the config tag alone, which another REAL chart that
 * took the id (a paste, a Ctrl+D copy after the original was deleted) carries too: Update of the deleted chart then
 * deleted that chart's anchor (ungrouped: its parts orphaned) or rewrote its config in place (grouped).
 */
afterEach(() => {
  vi.unstubAllGlobals();
  faults.refuseGroups = 0;
});
const mk = (title: string) =>
  ({
    kind: "stacked",
    ...DEFAULT_SIZE,
    title,
    data: { categories: ["A", "B"], series: [{ name: "S1", values: [3, 4] }] },
  }) as ChartConfig;
const [A, B, A2, A3] = [mk("A"), mk("B"), mk("A edited"), mk("A again")];
const wasDeleted = (s: FakeShape): boolean => (s as unknown as { deleted?: boolean }).deleted === true;
const push = (c: ChartConfig, target: import("../src/render/powerpoint").EditTarget) => [
  { scene: buildChart(c), target, opts: { tagData: JSON.stringify(c) } },
];

async function twoCharts(ungrouped: boolean) {
  const slide = makeSlide("s1");
  installHost([slide]);
  if (ungrouped) faults.refuseGroups = 100000;
  await insertSceneIntoSlide(buildChart(A), { tagData: JSON.stringify(A), left: 20, top: 20 });
  await insertSceneIntoSlide(buildChart(B), { tagData: JSON.stringify(B), left: 300, top: 20 });
  const [aT, bT] = (await listChartsInDeck()).charts.map((c) => c.target);
  const at = (id: string) => slide.created.find((s) => s.id === id)!;
  return { slide, aT, bT, a: at(aT.shapeId), b: at(bT.shapeId) };
}

describe("an anchor is proved by its draw nonce", () => {
  for (const ungrouped of [false, true]) {
    const mode = ungrouped ? "ungrouped" : "grouped";
    it(`another real chart that took the deleted chart's id is left alone (${mode})`, async () => {
      const { slide, aT, a, b } = await twoCharts(ungrouped);
      slide.created.splice(slide.created.indexOf(a), 1);
      b.id = a.id;
      const bConfig = b.tagStore.get(CHART_TAG);
      const next = await updateChartsInSlides(push(A2, aT), () => undefined);
      expect(wasDeleted(b), "B's anchor was deleted").toBe(false);
      expect(b.tagStore.get(CHART_TAG), "B's config was overwritten").toBe(bConfig);
      expect(next).toHaveLength(0);
      expect(aT.nonce, "the scan hands the anchor's nonce on").toMatch(/^[0-9a-f]{32}$/);
    }, 60000);

    it(`an update hands back the new anchor's nonce, and the next update works from it (${mode})`, async () => {
      const { slide, aT, bT, b } = await twoCharts(ungrouped);
      const [first] = await updateChartsInSlides(push(A2, aT), () => undefined);
      // Whatever the route (in place keeps the anchor, a redraw makes a new one), the target names what is on the slide.
      const now = slide.created.find((x) => x.id === first.shapeId)!;
      expect(now, "the update's target names no shape on the slide").toBeDefined();
      expect(first.nonce).toBe(now.tagStore.get(CHART_DRAW_TAG));
      expect(first.nonce).toMatch(/^[0-9a-f]{32}$/);
      const [second] = await updateChartsInSlides(push(A3, first), () => undefined);
      expect(second, "the re-targeted chart was not updated").toBeDefined();
      expect(wasDeleted(b), "the other chart was touched").toBe(false);
      expect(bT.nonce).not.toBe(first.nonce);
    }, 60000);

    it(`a copy that holds the original's nonce under another id is never touched by the original's update (${mode})`, async () => {
      const { aT, b: copy } = await twoCharts(ungrouped);
      copy.tagStore.set(CHART_DRAW_TAG, aT.nonce ?? "the original's nonce");
      const copyConfig = copy.tagStore.get(CHART_TAG);
      const next = await updateChartsInSlides(push(A2, aT), () => undefined);
      expect(next).toHaveLength(1);
      expect(wasDeleted(copy), "the copy was touched").toBe(false);
      expect(copy.tagStore.get(CHART_TAG), "the copy's config was rewritten").toBe(copyConfig);
    }, 60000);
  }

  it("a user shape that copied the config tag but holds no nonce is left alone", async () => {
    const { slide, aT, a } = await twoCharts(false);
    const logo = makeShape("geometricShape", "rectangle", { left: 20, top: 20, width: 100, height: 50 }) as FakeShape;
    logo.tagStore.set(CHART_TAG, a.tagStore.get(CHART_TAG)!);
    slide.created.splice(slide.created.indexOf(a), 1);
    logo.id = a.id;
    slide.created.push(logo);
    const next = await updateChartsInSlides(push(A2, aT), () => undefined);
    expect(wasDeleted(logo), "the user's shape was deleted").toBe(false);
    expect(next).toHaveLength(0);
  }, 60000);

  it("a target with no nonce is proved by the config tag alone where the shape has no draw tag, as before (an older build's chart)", async () => {
    const { aT, a } = await twoCharts(false);
    a.tagStore.delete(CHART_DRAW_TAG);
    const { nonce: _nonce, ...bare } = aT;
    const next = await updateChartsInSlides(push(A2, bare), () => undefined);
    expect(next).toHaveLength(1);
  }, 60000);
});
