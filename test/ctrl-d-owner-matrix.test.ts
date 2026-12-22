// @vitest-environment jsdom
/**
 * Ctrl+D, cut and paste and an older build's chart, for EVERY kind the engine draws.
 *
 * A Ctrl+D copy of an ungrouped chart has a new anchor id and every part's tags
 * verbatim, so its parts say they were drawn by the ORIGINAL's anchor
 * (`POWERCHART_OWNER`) and its parts list names the ORIGINAL's shapes. The
 * original's update deletes its own parts (the owner matches) and the copy's
 * update deletes none of the original's (it does not). Both orders, the same
 * answer; the copy's own parts are strays under its redraw, which is the price
 * of a copy and is the only cost.
 *
 * Titled and untitled: an untitled pie, doughnut, sunburst or radar starts with
 * a shape no corner can be measured from, which the geometry proof this replaces
 * could not handle.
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
import { buildChart } from "../src/core/chart";
import { CHART_KINDS, sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";
import { ctrlD } from "./helpers/ctrl-d";
import { faults, installHost, makeSlide } from "./helpers/office-host";
import { ownerValueOf } from "./helpers/owner-value";

afterEach(() => {
  vi.unstubAllGlobals();
  faults.refuseGroups = 0;
});

type Slide = ReturnType<typeof makeSlide>;
type Shape = Slide["created"][number];

function configFor(kind: (typeof CHART_KINDS)[number]["kind"], titled: boolean): ChartConfig {
  const cfg = { ...sampleConfig(kind) };
  if (titled) cfg.title = cfg.title ?? "A title";
  else delete cfg.title;
  return cfg;
}

/** The edit: a new title, which a titled chart takes in place and an untitled one takes as a node more. */
const edited = (cfg: ChartConfig, title = "Edited"): ChartConfig => ({ ...cfg, title });

const drawn = (shapes: { deleted: boolean; type: string }[]) =>
  shapes.filter((s) => !s.deleted && s.type !== "group").length;

/** How many shapes this config draws on an empty slide, loose. */
async function drawnCount(cfg: ChartConfig): Promise<number> {
  const slide = makeSlide("count");
  installHost([slide], [], slide);
  faults.refuseGroups = 1000;
  await insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), left: 20, top: 20 });
  faults.refuseGroups = 0;
  return drawn(slide.created);
}

async function drawLoose(slide: Slide, cfg: ChartConfig, left = 20) {
  const before = slide.created.length;
  faults.refuseGroups = 1000;
  await insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), left, top: 20 });
  faults.refuseGroups = 0;
  const shapes = slide.created.slice(before);
  return { shapes, anchor: shapes.find((s) => s.tagStore.get(CHART_TAG))! };
}

/** An original and a true Ctrl+D copy of it. */
async function originalAndCopy(cfg: ChartConfig) {
  const slide = makeSlide("s1");
  installHost([slide], [], slide);
  const { shapes: original, anchor } = await drawLoose(slide, cfg);
  const pairs = ctrlD(slide, original, 330, 180);
  const copy = pairs.map((p) => p.copy) as unknown as Shape[];
  const copyAnchor = pairs.find((p) => p.from === anchor)!.copy as unknown as Shape;
  return { slide, original, anchor, copy, copyAnchor };
}

async function update(anchorId: string, cfg: ChartConfig) {
  const found = (await listChartsInDeck()).charts.filter((c) => c.target.shapeId === anchorId);
  expect(found, "the chart was not found").toHaveLength(1);
  faults.refuseGroups = 1000;
  await updateChartsInSlides([
    { scene: buildChart(cfg), target: found[0].target, opts: { tagData: JSON.stringify(cfg) } },
  ]);
  faults.refuseGroups = 0;
}

const geo = (s: { left: number; top: number; width: number; height: number }) =>
  [s.left, s.top, s.width, s.height].map((v) => Math.round(v * 100) / 100).join("/");
const liveAnchor = (slide: Slide, not: Shape[]) =>
  slide.created.find((s) => !s.deleted && s.tagStore.get(CHART_TAG) && !not.includes(s))!;

describe.each(CHART_KINDS.map((k) => k.kind))("%s", (kind) => {
  describe.each([true, false])("titled: %s", (titled) => {
    it("the copy's parts name the ORIGINAL as their owner, which is what the rest rests on", async () => {
      const { original, anchor, copy, copyAnchor } = await originalAndCopy(configFor(kind, titled));
      const parts = copy.filter((s) => s !== copyAnchor);
      expect(copyAnchor.id).not.toBe(anchor.id);
      expect(parts.length).toBeGreaterThan(1);
      expect(parts.every((s) => s.tagStore.get(CHART_OWNER_TAG) === ownerValueOf(anchor))).toBe(true);
      expect(copyAnchor.tagStore.get(CHART_PARTS_TAG)).toBe(anchor.tagStore.get(CHART_PARTS_TAG));
      expect(original.length).toBe(copy.length);
    });

    it("the ORIGINAL updated first: its drawing is exactly the new one, the copy is untouched, then the copy updates", async () => {
      const cfg = configFor(kind, titled);
      const next = edited(cfg);
      const expected = await drawnCount(next);
      const { slide, original, anchor, copy, copyAnchor } = await originalAndCopy(cfg);
      const copyBefore = copy.map(geo);
      await update(anchor.id, next);
      expect(copy.filter((s) => s.deleted).length, "the copy's shapes were deleted").toBe(0);
      expect(copy.map(geo), "the copy's shapes were rewritten").toEqual(copyBefore);
      // The copy holds the original's draw nonce, so a redraw cannot prove which parts are the original's
      // (`owner-nonce-duplicate.test.ts`): it leaves its old parts as strays. An in-place edit has none.
      const strays = anchor.deleted ? original.filter((s) => !s.deleted).length : 0;
      expect(strays, "a redraw leaves the old parts, not the anchor").toBe(anchor.deleted ? original.length - 1 : 0);
      expect(drawn(slide.created) - drawn(copy) - strays, "the original's drawing, with its stray old parts").toBe(
        expected,
      );
      // Then the copy: the original's NEW shapes are not listed (its old ones are gone) and are not touched.
      const originalNow = slide.created.filter((s) => !s.deleted && !copy.includes(s));
      const originalNowLook = originalNow.map(geo);
      await update(copyAnchor.id, edited(cfg, "Copy edited"));
      expect(originalNow.filter((s) => s.deleted).length, "the original's redrawn shapes were deleted").toBe(0);
      expect(originalNow.map(geo)).toEqual(originalNowLook);
    });

    it("the COPY updated first: the original is untouched, and so is it by the copy's second update, and the copy's by its own", async () => {
      const cfg = configFor(kind, titled);
      const once = edited(cfg);
      const twice = edited(cfg, "Copy edited twice");
      const last = edited(cfg, "Original edited");
      const lastExpected = await drawnCount(last);
      const { slide, original, anchor, copy, copyAnchor } = await originalAndCopy(cfg);
      const originalBefore = original.map(geo);
      const chartsOf = () => slide.created.filter((x) => !x.deleted && x.tagStore.get(CHART_TAG));
      await update(copyAnchor.id, once);
      expect(original.filter((x) => x.deleted).length, "the original's shapes were deleted").toBe(0);
      expect(original.map(geo), "the original's shapes were rewritten").toEqual(originalBefore);
      expect(chartsOf().length, "a chart was lost").toBe(2);
      // The copy's anchor, or the one that replaced it: either way the second update must leave the original alone.
      const mine = copyAnchor.deleted ? chartsOf().find((x) => !original.includes(x))! : copyAnchor;
      await update(mine.id, twice);
      expect(original.filter((x) => x.deleted).length, "the second update reached the original").toBe(0);
      expect(original.map(geo), "the second update rewrote the original").toEqual(originalBefore);
      // The original last: its old drawing goes whole, and nothing that is not its own goes with it.
      const others = slide.created.filter((x) => !x.deleted && !original.includes(x));
      await update(anchor.id, last);
      expect(others.filter((x) => x.deleted).length, "the original's update deleted the copy's shapes").toBe(0);
      // A titled chart takes a title edit in place (same shapes); otherwise it is redrawn and its old drawing goes whole.
      const redrawn = anchor.deleted;
      if (redrawn) {
        expect(original.filter((x) => !x.deleted).length, "a stray of the original's old drawing").toBe(0);
        const nowOriginal = slide.created.filter((x) => !x.deleted && !original.includes(x) && !others.includes(x));
        expect(nowOriginal.length, "the original's new drawing").toBe(lastExpected);
      } else
        expect(original.filter((x) => !x.deleted).length, "the in-place update lost a shape").toBe(original.length);
      void copy;
    });

    it("cut and paste: the ids change, the owner no longer matches, nothing is deleted that is not the chart's", async () => {
      const cfg = configFor(kind, titled);
      const { slide, original, copy, copyAnchor } = await originalAndCopy(cfg);
      // Cut: the originals are gone. The paste's list names ids that are no longer on the slide.
      for (const s of original) s.deleted = true;
      const bystander = slide.created.length;
      await update(copyAnchor.id, edited(cfg));
      const pasted = copy.filter((s) => s !== copyAnchor);
      expect(pasted.filter((s) => s.deleted).length, "a pasted part was deleted on a stale list").toBe(0);
      expect(slide.created.length).toBeGreaterThan(bystander);
    });

    it("a chart from an older build (no owner tags): the first update is clean, and so is the second", async () => {
      const cfg = configFor(kind, titled);
      const next = edited(cfg);
      const further = edited(cfg, "Edited again");
      const expected = await drawnCount(next);
      const expectedAgain = await drawnCount(further);
      const slide = makeSlide("s1");
      installHost([slide], [], slide);
      const { shapes, anchor } = await drawLoose(slide, cfg);
      for (const s of shapes) s.tagStore.delete(CHART_OWNER_TAG);
      await update(anchor.id, next);
      expect(drawn(slide.created), "a stray of the old drawing after the first update").toBe(expected);
      const now = liveAnchor(slide, []);
      // A redraw writes owner tags; an in-place update keeps the chart as it was, and it stays an older one.
      const owned = slide.created.filter(
        (s) => !s.deleted && s !== now && s.tagStore.get(CHART_OWNER_TAG) === ownerValueOf(now),
      );
      expect(owned.length, "the redraw wrote owner tags").toBe(now === anchor ? 0 : expected - 1);
      await update(now.id, further);
      expect(drawn(slide.created), "a stray after the second update").toBe(expectedAgain);
    });
  });

  it("grouped, original and copy: each update leaves the other chart alone", async () => {
    const cfg = configFor(kind, true);
    const slide = makeSlide("s1");
    installHost([slide], [], slide);
    await insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), left: 20, top: 20 });
    const first = slide.created.filter((s) => !s.deleted && s.tagStore.get(CHART_TAG));
    await insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), left: 330, top: 200 });
    const both = slide.created.filter((s) => !s.deleted && s.tagStore.get(CHART_TAG));
    expect(first).toHaveLength(1);
    expect(both).toHaveLength(2);
    const members = (s: Shape) => (s.grouped ?? []) as { deleted: boolean }[];
    expect(
      members(both[0])
        .concat(members(both[1]))
        .filter((m) => m.deleted),
    ).toEqual([]);
    for (let round = 0; round < 2; round++) {
      // Whichever two charts are live now: the first is updated, the second must come through.
      const [mover, other] = slide.created.filter((x) => !x.deleted && x.tagStore.get(CHART_TAG));
      const id = (mover as { id: string }).id;
      const found = (await listChartsInDeck()).charts.filter((c) => c.target.shapeId === id);
      expect(found, "the grouped chart was not found").toHaveLength(1);
      const next = edited(cfg, "T" + id);
      await updateChartsInSlides([
        { scene: buildChart(next), target: found[0].target, opts: { tagData: JSON.stringify(next) } },
      ]);
      expect(other.deleted, "the other grouped chart was deleted").toBe(false);
      expect(
        members(other).filter((m) => m.deleted),
        "the other chart's members",
      ).toEqual([]);
    }
  });
});
