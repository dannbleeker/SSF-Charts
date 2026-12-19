// @vitest-environment jsdom
/**
 * A Ctrl+D copy of a loose chart, for EVERY kind the engine draws, titled and
 * untitled.
 *
 * The ownership proof for an identical parts list measured every offset from the
 * chart's first node and read that node's corner, and a scene whose first node is
 * a pie wedge, a doughnut, a sunburst ring or a radar outline has no corner to
 * read: the proof answered "does not fit" for the original and for the copy
 * alike. A chart with a title starts with a text node and was never affected, so
 * the untitled ones are where it showed. Neither the original nor the copy could
 * ever own its list, and every update of the original left the old drawing under
 * the new one.
 *
 * The first shape a node draws is the chart's anchor, and where the host puts it
 * is a fact about the node, not about its corner: a fan of rotated triangles for a
 * wedge, the first edge for a polygon.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import {
  CHART_PARTS_TAG,
  CHART_TAG,
  insertSceneIntoSlide,
  listChartsInDeck,
  updateChartsInSlides,
} from "../src/render/powerpoint";
import { buildChart } from "../src/core/chart";
import { CHART_KINDS, sampleConfig } from "../src/core/samples";
import { partsFitScene } from "../src/render/parts-claims";
import type { ChartConfig } from "../src/core/types";
import { faults, installHost, makeSlide } from "./helpers/office-host";

afterEach(() => {
  vi.unstubAllGlobals();
  faults.refuseGroups = 0;
});

/** The sample, with its title kept or taken away. */
function configFor(kind: (typeof CHART_KINDS)[number]["kind"], titled: boolean): ChartConfig {
  const cfg = { ...sampleConfig(kind) };
  if (titled) cfg.title = cfg.title ?? "A title";
  else delete cfg.title;
  return cfg;
}

/** The edit: a new title, which a titled chart takes in place and an untitled one takes as a node more. */
const edited = (cfg: ChartConfig): ChartConfig => ({ ...cfg, title: "Edited" });

/** How many shapes this config draws on an empty slide, loose. */
async function drawnCount(cfg: ChartConfig): Promise<number> {
  const slide = makeSlide("count");
  installHost([slide], [], slide);
  faults.refuseGroups = 1000;
  await insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), left: 20, top: 20 });
  faults.refuseGroups = 0;
  return drawn(slide.created);
}

/** The shapes of a chart that are still on the slide, not counting a group drawn round them. */
const drawn = (shapes: { deleted: boolean; type: string }[]) =>
  shapes.filter((s) => !s.deleted && s.type !== "group").length;

/** An original and a copy of it offset down and right, the copy's anchor carrying the original's parts list. */
async function originalAndCopy(cfg: ChartConfig) {
  const slide = makeSlide("s1");
  installHost([slide], [], slide);
  faults.refuseGroups = 1000;
  await insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), left: 20, top: 20 });
  const n = slide.created.length;
  await insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), left: 330, top: 200 });
  faults.refuseGroups = 0;
  const original = slide.created.slice(0, n);
  const copy = slide.created.slice(n);
  const anchor = original.find((s) => s.tagStore.get(CHART_TAG))!;
  const copyAnchor = copy.find((s) => s.tagStore.get(CHART_TAG))!;
  copyAnchor.tagStore.set(CHART_PARTS_TAG, anchor.tagStore.get(CHART_PARTS_TAG)!);
  return { slide, original, copy, anchor, copyAnchor };
}

async function update(anchorId: string, cfg: ChartConfig) {
  const found = (await listChartsInDeck()).charts.filter((c) => c.target.shapeId === anchorId);
  expect(found, "the chart was not found").toHaveLength(1);
  await updateChartsInSlides([
    { scene: buildChart(cfg), target: found[0].target, opts: { tagData: JSON.stringify(cfg) } },
  ]);
}

const geo = (s: { left: number; top: number; width: number; height: number }) =>
  [s.left, s.top, s.width, s.height].map((v) => Math.round(v * 100) / 100).join("/");

describe.each(CHART_KINDS.map((k) => k.kind))("%s", (kind) => {
  describe.each([true, false])("titled: %s", (titled) => {
    it("updates the ORIGINAL cleanly: nothing of its old drawing is left, and the copy is untouched", async () => {
      const cfg = configFor(kind, titled);
      const next = edited(cfg);
      const expected = await drawnCount(next);
      const { slide, copy } = await originalAndCopy(cfg);
      const copyBefore = copy.map(geo);
      const anchorId = slide.created.find((s) => s.tagStore.get(CHART_TAG))!.id;
      await update(anchorId, next);
      expect(copy.filter((s) => s.deleted).length, "the copy's shapes were deleted").toBe(0);
      expect(copy.map(geo), "the copy's shapes were rewritten").toEqual(copyBefore);
      expect(drawn(slide.created) - drawn(copy), "the original's drawing, with its stray old parts").toBe(expected);
    });

    it("updates the COPY without touching the original's shapes", async () => {
      const cfg = configFor(kind, titled);
      const { slide, original, copyAnchor } = await originalAndCopy(cfg);
      const originalBefore = original.map(geo);
      await update(copyAnchor.id, edited(cfg));
      expect(original.filter((s) => s.deleted).length, "the original's shapes were deleted").toBe(0);
      expect(original.map(geo), "the original's shapes were rewritten").toEqual(originalBefore);
      expect(slide.created.filter((s) => !s.deleted && s.tagStore.get(CHART_TAG)).length, "a chart was lost").toBe(2);
    });
  });
});

describe("the proof itself, for scenes that start with a wedge or an outline", () => {
  it.each(["pie", "doughnut", "sunburst", "radar"] as const)(
    "%s untitled: the shapes fit the anchor they were drawn around and not the copy's",
    async (kind) => {
      const cfg = configFor(kind, false);
      const scene = buildChart(cfg);
      expect(["wedge", "polygon"], `${kind}'s first node`).toContain(scene.nodes[0].kind);
      const { original, anchor, copyAnchor } = await originalAndCopy(cfg);
      const placed = (s: { name?: string; left: number; top: number }) => ({ name: s.name, left: s.left, top: s.top });
      const parts = original.filter((s) => s !== anchor).map(placed);
      expect(partsFitScene(scene, placed(anchor), parts), "the original's own anchor").toBe(true);
      expect(partsFitScene(scene, placed(copyAnchor), parts), "the copy's anchor, which is somewhere else").toBe(false);
    },
  );
});
