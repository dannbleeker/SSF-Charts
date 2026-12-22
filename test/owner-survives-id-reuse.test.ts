// @vitest-environment jsdom
/**
 * A part's owner is its anchor's id AND the anchor's per-draw nonce, not the id alone.
 *
 * An id is freed when a shape is deleted. A Ctrl+D copy keeps parts whose owner tag names
 * the deleted original, so a chart that later lands on the freed id (a pasted shape keeps
 * the id in its file when it is free on the slide) used to own those parts and delete them
 * on its own Update, with no name test and no claim test. The owner now reads
 * `<anchorId>:<nonce>` and a part is the updating chart's only when the anchor's own
 * `POWERCHART_DRAW` tag is that nonce.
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
import type { ChartConfig } from "../src/core/types";
import { ctrlD } from "./helpers/ctrl-d";
import { faults, installHost, makeSlide } from "./helpers/office-host";
import { ownerValueOf } from "./helpers/owner-value";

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
const next = { ...cfg, kind: "clustered", title: "Edited" } as ChartConfig;

async function drawLoose(slide: ReturnType<typeof makeSlide>, config: ChartConfig, at: { left: number; top: number }) {
  const before = slide.created.length;
  faults.refuseGroups = 1000;
  await insertSceneIntoSlide(buildChart(config), { tagData: JSON.stringify(config), ...at });
  faults.refuseGroups = 0;
  const shapes = slide.created.slice(before);
  return { shapes, anchor: shapes.find((s) => s.tagStore.get(CHART_TAG))! };
}

describe("a freed anchor id is a new owner for every part that still names it", () => {
  it("a chart that takes the deleted original's id deletes the copy's parts", async () => {
    const slide = makeSlide("s1");
    installHost([slide], [], slide, (v) => v !== "1.8");
    const original = await drawLoose(slide, cfg, { left: 20, top: 20 });
    const originalId = original.anchor.id;
    // The user copies the chart (Ctrl+D) and then deletes the original, all of it.
    const pairs = ctrlD(slide, original.shapes, 330, 180);
    const copyParts = pairs.filter((p) => p.from !== original.anchor).map((p) => p.copy);
    expect(copyParts.every((p) => p.tagStore.get(CHART_OWNER_TAG) === ownerValueOf(original.anchor))).toBe(true);
    for (const s of original.shapes) s.deleted = true;
    // A chart from another deck lands on the slide and keeps its own id, which is the freed one
    // (an id is only renumbered when it collides). Its parts tag names the copy's part ids.
    const hostile = await drawLoose(slide, cfg, { left: 500, top: 20 });
    hostile.anchor.id = originalId;
    hostile.anchor.tagStore.set(CHART_PARTS_TAG, JSON.stringify(copyParts.map((p) => p.id)));
    const found = (await listChartsInDeck()).charts.filter((c) => c.target.shapeId === originalId);
    expect(found).toHaveLength(1);
    faults.refuseGroups = 1000;
    await updateChartsInSlides([
      { scene: buildChart(next), target: found[0].target, opts: { tagData: JSON.stringify(next) } },
    ]);
    faults.refuseGroups = 0;
    const lost = copyParts.filter((p) => (p as { deleted: boolean }).deleted).length;
    expect(
      lost,
      `${lost} of ${copyParts.length} parts of the user's copy were deleted by an update of a chart that did not draw them`,
    ).toBe(0);
  });
});

const DRAW_TAG = "POWERCHART_DRAW";

describe("the owner is the anchor's id and the nonce of the draw", () => {
  it("every part reads <anchor id>:<the anchor's nonce>, and each draw has its own nonce", async () => {
    const slide = makeSlide("s1");
    installHost([slide], [], slide, (v) => v !== "1.8");
    const a = await drawLoose(slide, cfg, { left: 20, top: 20 });
    const b = await drawLoose(slide, cfg, { left: 400, top: 20 });
    const nonceA = a.anchor.tagStore.get(DRAW_TAG);
    const nonceB = b.anchor.tagStore.get(DRAW_TAG);
    expect(nonceA, "the anchor carries a nonce").toMatch(/^[0-9a-f]{32}$/);
    expect(nonceA).not.toBe(nonceB);
    const parts = a.shapes.filter((s) => s !== a.anchor);
    expect(parts.map((p) => p.tagStore.get(CHART_OWNER_TAG))).toEqual(parts.map(() => `${a.anchor.id}:${nonceA}`));
  });

  async function updateOne(slide: ReturnType<typeof makeSlide>, anchorId: string) {
    const found = (await listChartsInDeck()).charts.filter((c) => c.target.shapeId === anchorId);
    faults.refuseGroups = 1000;
    await updateChartsInSlides([
      { scene: buildChart(next), target: found[0].target, opts: { tagData: JSON.stringify(next) } },
    ]);
    faults.refuseGroups = 0;
    return slide.created.filter((sh) => sh.deleted);
  }

  it("parts that name this id with another draw's nonce are left on the slide", async () => {
    const slide = makeSlide("s1");
    installHost([slide], [], slide, (v) => v !== "1.8");
    const a = await drawLoose(slide, cfg, { left: 20, top: 20 });
    const parts = a.shapes.filter((s) => s !== a.anchor);
    for (const p of parts) p.tagStore.set(CHART_OWNER_TAG, `${a.anchor.id}:${"0".repeat(32)}`);
    const deleted = await updateOne(slide, a.anchor.id);
    expect(deleted.filter((s) => parts.includes(s))).toEqual([]);
  });

  it("a part a build before nonces tagged with the bare id is judged as an untagged one: its own redraw still removes it", async () => {
    const slide = makeSlide("s1");
    installHost([slide], [], slide, (v) => v !== "1.8");
    const a = await drawLoose(slide, cfg, { left: 20, top: 20 });
    const parts = a.shapes.filter((s) => s !== a.anchor);
    for (const p of parts) p.tagStore.set(CHART_OWNER_TAG, a.anchor.id);
    a.anchor.tagStore.delete(DRAW_TAG);
    const deleted = await updateOne(slide, a.anchor.id);
    expect(deleted.filter((s) => parts.includes(s)).length).toBe(parts.length);
  });
});
