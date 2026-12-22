// @vitest-environment jsdom
/**
 * Update deletes a listed part only when the part says the updating chart drew it.
 *
 * The attacker controls its own shapes and tags and cannot write a tag on its
 * victim's shapes, so `POWERCHART_OWNER` (the id of the anchor that drew a part)
 * is evidence a forger cannot supply. Every attack on the earlier proofs (name
 * grammar, overlap, the geometry fit of an identical list) was a way to make a
 * forged list look like the victim's own; none of them can change what the
 * victim's shapes say.
 *
 * Repros of the last two rounds are here: a victim whose anchor was nudged (the
 * geometry proof found the victim no longer fitting and handed its list to the
 * forger), an honest original beside 17 or more identical lists (the peer cap
 * blocked it), and a bare pie (it never fitted its own scene).
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import {
  CHART_OWNER_TAG,
  CHART_PARTS_TAG,
  CHART_TAG,
  insertSceneIntoSlide,
  listChartsInDeck,
  updateChartsInSlides,
} from "../src/render/powerpoint";
import { buildChart, DEFAULT_SIZE } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";
import { ctrlD } from "./helpers/ctrl-d";
import { faults, installHost, makeSlide } from "./helpers/office-host";
import { ownerValueOf } from "./helpers/owner-value";

afterEach(() => {
  vi.unstubAllGlobals();
  faults.refuseGroups = 0;
});

type Slide = ReturnType<typeof makeSlide>;

const cfgB = {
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
const next = { ...cfgB, kind: "clustered", title: "Edited" } as ChartConfig;

async function drawLoose(slide: Slide, config: ChartConfig, at?: { left: number; top: number }) {
  const before = slide.created.length;
  faults.refuseGroups = 1000;
  await insertSceneIntoSlide(buildChart(config), { tagData: JSON.stringify(config), ...at });
  faults.refuseGroups = 0;
  const shapes = slide.created.slice(before);
  return { shapes, anchor: shapes.find((s) => s.tagStore.get(CHART_TAG))! };
}

async function update(anchorId: string, config: ChartConfig) {
  const found = (await listChartsInDeck()).charts.filter((c) => c.target.shapeId === anchorId);
  expect(found, "the chart was not found").toHaveLength(1);
  faults.refuseGroups = 1000;
  await updateChartsInSlides([
    { scene: buildChart(config), target: found[0].target, opts: { tagData: JSON.stringify(config) } },
  ]);
  faults.refuseGroups = 0;
}

describe("a forger lists a victim's parts", () => {
  for (const nudge of [0, 5, 12, 40]) {
    it(`B's anchor moved ${nudge}pt by the user; A (B's config, anchor at B's old spot, B's list) updates`, async () => {
      const slide = makeSlide("s1");
      installHost([slide], [], slide, (v) => v !== "1.8");
      const b = await drawLoose(slide, cfgB, { left: 20, top: 20 });
      const a = await drawLoose(slide, cfgB, { left: 400, top: 250 });
      const bParts = b.shapes.filter((s) => s !== b.anchor);
      const A = a.anchor as unknown as { left: number; top: number };
      const B = b.anchor as unknown as { left: number; top: number };
      A.left = B.left;
      A.top = B.top;
      B.left += nudge;
      B.top += nudge;
      a.anchor.tagStore.set(CHART_PARTS_TAG, b.anchor.tagStore.get(CHART_PARTS_TAG)!);
      await update(a.anchor.id, next);
      expect(bParts.filter((s) => s.deleted).length, "B's parts were deleted by an update of A").toBe(0);
    });
  }

  it("the victim's own update still deletes all of its parts, forger or not", async () => {
    const slide = makeSlide("s1");
    installHost([slide], [], slide, (v) => v !== "1.8");
    const b = await drawLoose(slide, cfgB, { left: 20, top: 20 });
    const a = await drawLoose(slide, cfgB, { left: 400, top: 250 });
    a.anchor.tagStore.set(CHART_PARTS_TAG, b.anchor.tagStore.get(CHART_PARTS_TAG)!);
    await update(b.anchor.id, next);
    expect(
      b.shapes.filter((s) => s !== b.anchor && !s.deleted).map((s) => s.name),
      "B's strays",
    ).toEqual([]);
    expect(a.shapes.filter((s) => s.deleted).length, "the forger's own shapes were touched").toBe(0);
  });

  it("a neighbour whose parts tag was stripped is not the forger's to delete", async () => {
    const slide = makeSlide("s1");
    installHost([slide], [], slide, (v) => v !== "1.8");
    const b = await drawLoose(slide, cfgB, { left: 20, top: 20 });
    const a = await drawLoose(slide, cfgB, { left: 400, top: 250 });
    a.anchor.tagStore.set(CHART_PARTS_TAG, b.anchor.tagStore.get(CHART_PARTS_TAG)!);
    b.anchor.tagStore.delete(CHART_PARTS_TAG);
    await update(a.anchor.id, next);
    expect(b.shapes.filter((s) => s.deleted).length, "B's parts were deleted by an update of A").toBe(0);
  });

  it("a list that overlaps the victim's in part is refused the part", async () => {
    const slide = makeSlide("s1");
    installHost([slide], [], slide, (v) => v !== "1.8");
    const b = await drawLoose(slide, cfgB, { left: 20, top: 20 });
    const a = await drawLoose(slide, cfgB, { left: 400, top: 250 });
    const bIds = JSON.parse(b.anchor.tagStore.get(CHART_PARTS_TAG)!) as string[];
    const aIds = JSON.parse(a.anchor.tagStore.get(CHART_PARTS_TAG)!) as string[];
    a.anchor.tagStore.set(CHART_PARTS_TAG, JSON.stringify([...aIds, ...bIds.slice(0, 5)]));
    await update(a.anchor.id, next);
    expect(b.shapes.filter((s) => s.deleted).length, "B's parts were deleted by an update of A").toBe(0);
    expect(a.shapes.filter((s) => s !== a.anchor && !s.deleted).length, "A's own old parts are gone").toBe(0);
  });

  it("a parts tag that names a part of a chart whose owner tag was forged onto the forger's own shape changes nothing for B", async () => {
    const slide = makeSlide("s1");
    installHost([slide], [], slide, (v) => v !== "1.8");
    const b = await drawLoose(slide, cfgB, { left: 20, top: 20 });
    const a = await drawLoose(slide, cfgB, { left: 400, top: 250 });
    // The forger can write owner tags on ITS shapes only: it points one of its own at B's anchor.
    const aPart = a.shapes.find((s) => s !== a.anchor)!;
    aPart.tagStore.set(CHART_OWNER_TAG, ownerValueOf(b.anchor));
    a.anchor.tagStore.set(CHART_PARTS_TAG, b.anchor.tagStore.get(CHART_PARTS_TAG)!);
    await update(a.anchor.id, next);
    expect(b.shapes.filter((s) => s.deleted).length).toBe(0);
  });
});

describe("an honest original beside many identical lists", () => {
  it.each([3, 16, 17, 25])(
    "with %s Ctrl+D copies it still updates cleanly, and no copy is touched",
    async (k) => {
      const cfg = { ...sampleConfig("clustered"), title: "T" };
      const slide = makeSlide("s1");
      installHost([slide], [], slide);
      const { shapes: original, anchor } = await drawLoose(slide, cfg, { left: 20, top: 20 });
      const copies = Array.from({ length: k }, (_, i) =>
        ctrlD(slide, original, 20 + 7 * (i + 1), 15 * (i + 1)).map((p) => p.copy),
      );
      const edited = { ...cfg, title: "Edited" };
      await update(anchor.id, edited);
      // The copies hold the original's draw nonce (`owner-nonce-duplicate.test.ts`), so the chart is not
      // taken in place and its old parts are left as strays: the new drawing plus the old parts, no anchor twice.
      const copied = new Set<unknown>(copies.flat());
      const mine = slide.created.filter((s) => !s.deleted && !copied.has(s));
      expect(mine.length, "the original's drawing and its strays").toBe(2 * original.length - 1);
      expect(copies.flat().filter((s) => (s as { deleted: boolean }).deleted).length, "a copy was touched").toBe(0);
    },
    60000,
  );
});

describe("an older build's chart, drawn without owner tags", () => {
  async function legacyPair() {
    const slide = makeSlide("s1");
    installHost([slide], [], slide, (v) => v !== "1.8");
    const b = await drawLoose(slide, cfgB, { left: 20, top: 20 });
    for (const s of b.shapes) s.tagStore.delete(CHART_OWNER_TAG);
    return { slide, b };
  }

  it("an identical list shared with a peer deletes nothing: strays, never a wrong delete", async () => {
    const { slide, b } = await legacyPair();
    const pairs = ctrlD(slide, b.shapes, 330, 180);
    await update(b.anchor.id, next);
    expect(b.shapes.filter((s) => s !== b.anchor && s.deleted).length, "parts deleted on a shared list").toBe(0);
    expect(pairs.filter((p) => (p.copy as { deleted: boolean }).deleted).length, "the copy was touched").toBe(0);
  });

  it("a list nobody else names is still deleted whole (the sole claimant)", async () => {
    const { b } = await legacyPair();
    await update(b.anchor.id, next);
    expect(b.shapes.filter((s) => !s.deleted).length, "strays after the first update").toBe(0);
  });

  it("a forger listing a legacy chart's parts from an anchor elsewhere deletes nothing: the parts sit off its anchor (round 48)", async () => {
    const { slide, b } = await legacyPair();
    const a = await drawLoose(slide, cfgB, { left: 400, top: 250 });
    a.anchor.tagStore.set(CHART_PARTS_TAG, b.anchor.tagStore.get(CHART_PARTS_TAG)!);
    b.anchor.tagStore.delete(CHART_PARTS_TAG);
    await update(a.anchor.id, next);
    // `list-fit.ts`: the listed parts sit one shift from this anchor on every part, so the list is not this chart's.
    expect(b.shapes.filter((s) => s !== b.anchor && s.deleted).length).toBe(0);
  });

  it("a forger whose anchor sits where the old config puts the parts can still delete engine-named ones (the stated residual)", async () => {
    const { slide, b } = await legacyPair();
    const a = await drawLoose(slide, cfgB, { left: 400, top: 250 });
    a.anchor.tagStore.set(CHART_PARTS_TAG, b.anchor.tagStore.get(CHART_PARTS_TAG)!);
    b.anchor.tagStore.delete(CHART_PARTS_TAG);
    a.anchor.left = b.anchor.left;
    a.anchor.top = b.anchor.top;
    await update(a.anchor.id, next);
    // Documented in docs/WHAT-WE-KNOW.md: a part with no owner has only its name to vouch for it.
    expect(b.shapes.filter((s) => s !== b.anchor && s.deleted).length).toBeGreaterThan(0);
  });
});
