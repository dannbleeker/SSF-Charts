// @vitest-environment jsdom
/**
 * A draw nonce another shape on the slide also holds proves nothing.
 *
 * The nonce is deck content: a Ctrl+D copy of an ungrouped chart carries it verbatim, and
 * so a hostile shape can read it off the copy's anchor, take the id of a deleted original,
 * name the copy's parts, and own them (`<freed id>:<nonce>` is the owner those parts carry).
 * Update therefore reads the draw tag of every shape on the slide, and a chart whose nonce
 * any OTHER shape holds is of unknown standing: none of its nonce-owned parts is deleted.
 * A redraw mints a fresh nonce, so the cost is strays on the first update after a Ctrl+D.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import {
  CHART_DRAW_TAG,
  CHART_PARTS_TAG,
  CHART_TAG,
  insertSceneIntoSlide,
  listChartsInDeck,
  updateChartsInSlides,
} from "../src/render/powerpoint";
import { buildChart, DEFAULT_SIZE } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { ctrlD } from "./helpers/ctrl-d";
import { faults, installHost, makeSlide } from "./helpers/office-host";

afterEach(() => {
  vi.unstubAllGlobals();
  faults.refuseGroups = 0;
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
const second = { ...cfg, kind: "clustered", title: "Edited" } as ChartConfig;
const third = {
  ...cfg,
  kind: "stacked",
  title: "Edited again",
  data: {
    categories: ["A", "B", "C", "D"],
    series: [
      { name: "S1", values: [3, 4, 5, 6] },
      { name: "S2", values: [1, 2, 3, 4] },
    ],
  },
} as ChartConfig;

type Slide = ReturnType<typeof makeSlide>;
type Shape = Slide["created"][number];
const alive = (shapes: Shape[]) => shapes.filter((s) => !s.deleted).length;

async function drawLoose(slide: Slide, config: ChartConfig, at: { left: number; top: number }) {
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

function setup() {
  const slide = makeSlide("s1");
  installHost([slide], [], slide, (v) => v !== "1.8");
  return slide;
}

describe("a nonce held by two anchors", () => {
  it("a hostile anchor that reuses a freed id and the copy's nonce deletes none of the copy's parts", async () => {
    const slide = setup();
    const original = await drawLoose(slide, cfg, { left: 20, top: 20 });
    const originalId = original.anchor.id;
    const pairs = ctrlD(slide, original.shapes, 330, 180);
    const copyAnchor = pairs.find((p) => p.from === original.anchor)!.copy;
    const copyParts = pairs.filter((p) => p.from !== original.anchor).map((p) => p.copy) as unknown as Shape[];
    const nonce = copyAnchor.tagStore.get(CHART_DRAW_TAG);
    for (const s of original.shapes) s.deleted = true;
    const hostile = await drawLoose(slide, cfg, { left: 500, top: 20 });
    hostile.anchor.id = originalId;
    hostile.anchor.tagStore.set(CHART_DRAW_TAG, nonce!);
    hostile.anchor.tagStore.set(CHART_PARTS_TAG, JSON.stringify(copyParts.map((p) => p.id)));
    await update(originalId, second);
    expect(copyParts.filter((p) => p.deleted).length, "parts of the user's copy were deleted").toBe(0);
  });

  it("a plain chart with no duplicate updates cleanly, twice", async () => {
    const slide = setup();
    const { shapes, anchor } = await drawLoose(slide, cfg, { left: 20, top: 20 });
    await update(anchor.id, second);
    expect(alive(shapes), "a stray of the old drawing after the first update").toBe(0);
    const now = slide.created.find((s) => !s.deleted && s.tagStore.get(CHART_TAG))!;
    const firstDrawing = slide.created.filter((s) => !s.deleted);
    await update(now.id, third);
    expect(alive(firstDrawing), "a stray of the second drawing").toBe(0);
  });

  it("Ctrl+D then update the original: strays on the first update, clean on the second, the copy never touched", async () => {
    const slide = setup();
    const original = await drawLoose(slide, cfg, { left: 20, top: 20 });
    const pairs = ctrlD(slide, original.shapes, 330, 180);
    const copy = pairs.map((p) => p.copy) as unknown as Shape[];
    await update(original.anchor.id, second);
    expect(original.anchor.deleted, "the first update redraws").toBe(true);
    expect(alive(original.shapes), "the old drawing is left as strays").toBe(original.shapes.length - 1);
    expect(alive(copy), "the copy was touched").toBe(copy.length);
    const fresh = slide.created.filter((s) => !s.deleted && !original.shapes.includes(s) && !copy.includes(s));
    const now = fresh.find((s) => s.tagStore.get(CHART_TAG))!;
    expect(now.tagStore.get(CHART_DRAW_TAG)).not.toBe(original.anchor.tagStore.get(CHART_DRAW_TAG));
    await update(now.id, third);
    expect(alive(fresh), "the second update left strays of the redrawn chart").toBe(0);
    expect(alive(copy), "the copy was touched by the second update").toBe(copy.length);
  });

  it("the copy updated first, then the original: the original's old drawing goes whole", async () => {
    const slide = setup();
    const original = await drawLoose(slide, cfg, { left: 20, top: 20 });
    const pairs = ctrlD(slide, original.shapes, 330, 180);
    const copyAnchor = pairs.find((p) => p.from === original.anchor)!.copy as unknown as Shape;
    await update(copyAnchor.id, second);
    expect(alive(original.shapes), "the copy's update touched the original").toBe(original.shapes.length);
    await update(original.anchor.id, third);
    expect(alive(original.shapes), "a stray of the original's drawing").toBe(0);
  });
});
