// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart, DEFAULT_SIZE } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { CHART_DRAW_TAG } from "../src/render/chart-tags";
import {
  CHART_TAG,
  insertSceneIntoSlide,
  listChartsInDeck,
  slideHoldsOnlyChart,
  updateChartsInSlides,
  type EditTarget,
} from "../src/render/powerpoint";
import { faults, installHost, makeSlide, type FakeShape } from "./helpers/office-host";

/**
 * A TARGET WITH NO NONCE MUST NOT PASS FOR A CHART THAT TOOK ITS ID (round 33).
 *
 * `ownAnchors` proves an anchor by its config tag and, where the target remembers one, the draw nonce. A target with no
 * nonce was proved by the config tag alone, which another real chart that took the freed id carries too, so a later
 * Update of the stale target overwrote that chart's config (grouped), or deleted one of its shapes (ungrouped, picture),
 * with no "gone" note. Two things made targets nonce-less on this build:
 *
 * - the SETTLE pass, which repairs a config tag the drawing context's write lost, wrote the config alone: the chart it
 *   made re-editable held no draw tag and its target named none (an Update whose tag write was refused twice);
 * - a chart from an older build, which never had one.
 *
 * The settle now writes a nonce with the config (same sync) and the target carries it. And a target that still has none
 * is the anchor only of a shape with no draw tag either: every chart this build draws has one, so a shape that holds one
 * is another chart.
 */
afterEach(() => {
  vi.unstubAllGlobals();
  faults.refuseGroups = 0;
  faults.refuseTagWrites = 0;
});
const PNG = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";
const HEX = /^[0-9a-f]{32}$/;
type Mode = "grouped" | "ungrouped" | "picture";
const MODES: Mode[] = ["grouped", "ungrouped", "picture"];
const mk = (title: string, many = false) =>
  ({
    kind: "stacked",
    ...DEFAULT_SIZE,
    title,
    data: {
      categories: many ? ["A", "B", "C", "D"] : ["A", "B"],
      series: [{ name: "S1", values: many ? [3, 4, 5, 6] : [3, 4] }],
    },
  }) as ChartConfig;
const wasDeleted = (s: FakeShape): boolean => (s as unknown as { deleted?: boolean }).deleted === true;
const pic = (m: Mode) => (m === "picture" ? { pictureBase64: PNG } : {});
const push = (c: ChartConfig, target: EditTarget, m: Mode) => [
  { scene: buildChart(c), target, opts: { tagData: JSON.stringify(c), ...pic(m) } },
];
const noNonce = (t: EditTarget): EditTarget => {
  const { nonce: _n, ...bare } = t;
  return bare;
};
const liveCount = (shapes: FakeShape[]) => shapes.filter((s) => !wasDeleted(s)).length;

/** One chart `A` on slide s1, drawn the way `mode` says (ungrouped: the host refuses grouping). */
async function drawA(mode: Mode) {
  const slide = makeSlide("s1");
  installHost([slide]);
  if (mode === "ungrouped") faults.refuseGroups = 100000;
  await insertSceneIntoSlide(buildChart(mk("A")), {
    tagData: JSON.stringify(mk("A")),
    left: 20,
    top: 20,
    ...pic(mode),
  });
  const [{ target }] = (await listChartsInDeck()).charts;
  return { slide, target };
}

/** The user deletes A; chart C is inserted and PowerPoint hands C's anchor A's freed id. Returns C's shapes. */
async function cTakesTheId(slide: ReturnType<typeof makeSlide>, aId: string, mode: Mode): Promise<FakeShape[]> {
  for (const s of slide.created) (s as unknown as { deleted: boolean }).deleted = true;
  const before = new Set(slide.created);
  await insertSceneIntoSlide(buildChart(mk("C")), {
    tagData: JSON.stringify(mk("C")),
    left: 300,
    top: 220,
    ...pic(mode),
  });
  const c = slide.created.filter((s) => !before.has(s));
  const anchor = c.find((s) => s.tagStore.has(CHART_TAG))!;
  anchor.id = aId;
  return c;
}

describe("a chart the settle repaired is proved by a nonce", () => {
  for (const mode of MODES) {
    it(`an Update whose tag write was refused twice hands back a target that names the anchor's nonce (${mode})`, async () => {
      const { slide, target } = await drawA(mode);
      faults.refuseTagWrites = 2;
      const [got] = await updateChartsInSlides(push(mk("A edited", true), target, mode));
      faults.refuseTagWrites = 0;
      expect(got.lost, "the settle repaired the config tag").toBeUndefined();
      const held = slide.created.find((s) => s.id === got.shapeId)?.tagStore.get(CHART_DRAW_TAG);
      expect(held ?? "none", "the settled anchor holds a draw tag").toMatch(HEX);
      expect(got.nonce, "the target names the nonce the settle wrote").toBe(held);
    }, 60000);

    it(`an Insert whose tag write was refused and settled hands back a target that names the anchor's nonce (${mode})`, async () => {
      const slide = makeSlide("s1");
      installHost([slide]);
      if (mode === "ungrouped") faults.refuseGroups = 100000;
      faults.refuseTagWrites = 1;
      const t = await insertSceneIntoSlide(buildChart(mk("A")), {
        tagData: JSON.stringify(mk("A")),
        left: 20,
        top: 20,
        ...pic(mode),
      });
      faults.refuseTagWrites = 0;
      expect(t?.lost, "the settle repaired the config tag").toBeUndefined();
      const held = slide.created.find((s) => s.id === t?.shapeId)?.tagStore.get(CHART_DRAW_TAG);
      expect(held ?? "none", "the settled anchor holds a draw tag").toMatch(HEX);
      expect(t?.nonce).toBe(held);
    }, 60000);

    it(`another chart that takes the settled chart's id is left alone by the next Update (${mode})`, async () => {
      const { slide, target } = await drawA(mode);
      faults.refuseTagWrites = 2;
      const [settled] = await updateChartsInSlides(push(mk("A edited", true), target, mode));
      faults.refuseTagWrites = 0;
      const c = await cTakesTheId(slide, settled.shapeId, mode);
      const live = liveCount(c);
      const anchor = c.find((s) => s.id === settled.shapeId)!;
      const config = anchor.tagStore.get(CHART_TAG);
      const next = await updateChartsInSlides(push(mk("A again"), settled, mode));
      expect(next, "the stale target was updated").toHaveLength(0);
      expect(liveCount(c), "a shape of the other chart was deleted").toBe(live);
      expect(anchor.tagStore.get(CHART_TAG), "the other chart's config was overwritten").toBe(config);
    }, 60000);
  }
});

describe("a target with no nonce is proved only by a shape that holds no draw tag", () => {
  for (const mode of MODES) {
    it(`a nonce-less target never passes for another chart that took its id (${mode})`, async () => {
      const { slide, target } = await drawA(mode);
      const c = await cTakesTheId(slide, target.shapeId, mode);
      const live = liveCount(c);
      const anchor = c.find((s) => s.id === target.shapeId)!;
      expect(anchor.tagStore.get(CHART_DRAW_TAG), "every chart this build draws holds a draw tag").toMatch(HEX);
      const config = anchor.tagStore.get(CHART_TAG);
      const next = await updateChartsInSlides(push(mk("A again"), noNonce(target), mode));
      expect(next, "the stale target was updated").toHaveLength(0);
      expect(liveCount(c), "a shape of the other chart was deleted").toBe(live);
      expect(anchor.tagStore.get(CHART_TAG), "the other chart's config was overwritten").toBe(config);
    }, 60000);

    it(`a nonce-less target still reaches a chart with no draw tag, an older build's (${mode})`, async () => {
      const { slide, target } = await drawA(mode);
      const anchor = slide.created.find((s) => s.id === target.shapeId)!;
      anchor.tagStore.delete(CHART_DRAW_TAG);
      const next = await updateChartsInSlides(push(mk("A again"), noNonce(target), mode));
      expect(next, "the older chart was not updated").toHaveLength(1);
      expect(next[0].lost).toBeUndefined();
    }, 60000);
  }
});

describe("the slide swap gate asks the same of a nonce-less target", () => {
  // Only a picture is one shape on the slide: the gate never offers the swap for an ungrouped chart, and the fake lists a
  // group's children beside it, which the web host does not (the slide-swap tests use pictures for the same reason).
  for (const mode of ["picture"] as Mode[]) {
    it(`a lone chart that took the nonce-less target's id is not the target (${mode})`, async () => {
      const { slide, target } = await drawA(mode);
      await cTakesTheId(slide, target.shapeId, mode);
      expect(await slideHoldsOnlyChart("s1", { shapeId: target.shapeId }), "C was taken for A").toBe(false);
    }, 60000);

    it(`a lone chart with no draw tag, an older build's, is the nonce-less target (${mode})`, async () => {
      const { slide, target } = await drawA(mode);
      slide.created.find((s) => s.id === target.shapeId)!.tagStore.delete(CHART_DRAW_TAG);
      expect(await slideHoldsOnlyChart("s1", { shapeId: target.shapeId })).toBe(true);
    }, 60000);
  }
});
