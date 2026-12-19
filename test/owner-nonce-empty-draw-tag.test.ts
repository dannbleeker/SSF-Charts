// @vitest-environment jsdom
/**
 * A neighbour whose draw tag is EMPTY holds no nonce, and so poisons nothing.
 *
 * `tagValue` answers undefined for "", and `sharedNonces` read undefined as "the host would
 * not answer", so one hostile shape with `POWERCHART_DRAW=""` made every chart's nonce-owned
 * parts on its slide "shared": every Update left the old drawing behind, forever. Only a
 * failed read (a null object that never loaded) is silent; an empty or absent tag is not.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import {
  CHART_DRAW_TAG,
  CHART_TAG,
  insertSceneIntoSlide,
  listChartsInDeck,
  updateChartsInSlides,
} from "../src/render/powerpoint";
import { buildChart, DEFAULT_SIZE } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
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

async function updateWithDecoyDrawTag(decoyValue: string | undefined) {
  const slide = makeSlide("s1");
  installHost([slide], [], slide, (v) => v !== "1.8");
  faults.refuseGroups = 1000;
  await insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), left: 20, top: 20 });
  const shapes = slide.created.slice();
  const anchor = shapes.find((s) => s.tagStore.get(CHART_TAG))!;
  await insertSceneIntoSlide(buildChart(cfg), { tagData: "x", left: 500, top: 20 });
  const decoy = slide.created[slide.created.length - 1];
  if (decoyValue === undefined) decoy.tagStore.delete(CHART_DRAW_TAG);
  else decoy.tagStore.set(CHART_DRAW_TAG, decoyValue);
  const found = (await listChartsInDeck()).charts.filter((c) => c.target.shapeId === anchor.id);
  await updateChartsInSlides([
    { scene: buildChart(second), target: found[0].target, opts: { tagData: JSON.stringify(second) } },
  ]);
  return { left: shapes.filter((s) => !s.deleted).length, of: shapes.length };
}

describe("a neighbour whose draw tag is empty or absent", () => {
  it("does not make an update leave the old drawing behind (empty string)", async () => {
    const r = await updateWithDecoyDrawTag("");
    expect(r.left, `old drawing shapes left alive after one update (of ${r.of})`).toBe(0);
  });
  it("does not make an update leave the old drawing behind (no tag at all)", async () => {
    const r = await updateWithDecoyDrawTag(undefined);
    expect(r.left, `old drawing shapes left alive after one update (of ${r.of})`).toBe(0);
  });
  it("still leaves the parts alone when a neighbour really holds the nonce", async () => {
    const slide = makeSlide("s1");
    installHost([slide], [], slide, (v) => v !== "1.8");
    faults.refuseGroups = 1000;
    await insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), left: 20, top: 20 });
    const shapes = slide.created.slice();
    const anchor = shapes.find((s) => s.tagStore.get(CHART_TAG))!;
    await insertSceneIntoSlide(buildChart(cfg), { tagData: "x", left: 500, top: 20 });
    slide.created[slide.created.length - 1].tagStore.set(CHART_DRAW_TAG, anchor.tagStore.get(CHART_DRAW_TAG)!);
    const found = (await listChartsInDeck()).charts.filter((c) => c.target.shapeId === anchor.id);
    await updateChartsInSlides([
      { scene: buildChart(second), target: found[0].target, opts: { tagData: JSON.stringify(second) } },
    ]);
    expect(shapes.filter((s) => !s.deleted).length).toBeGreaterThan(0);
  });
});
