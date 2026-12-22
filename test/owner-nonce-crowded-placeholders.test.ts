// @vitest-environment jsdom
/**
 * A slide with many placeholders is read in full, not treated as silent.
 *
 * `readPlaceholderDraws` used to give up on a slide with more than 16 placeholders and record a
 * failed read, which `sharedNonces` treats as "the shape might hold anything": every nonce-owned
 * part of every chart on the slide was then unproven and left behind as a stray on every update.
 * Photo-grid layouts have that many placeholders. Their draw tags are now read in syncs of a
 * bounded size, so a crowded slide counts like any other: a nonce held by one of them still
 * blocks the deletion, and a slide of many empty ones deletes the old parts.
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
import { faults, installHost, makeDatePlaceholder, makePlaceholder, makeSlide } from "./helpers/office-host";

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
const box = { left: 40, top: 300, width: 30, height: 10 };

/** An ungrouped chart plus `count` placeholders; one Update; how many of the old parts are still alive, of how many. */
async function update(
  count: number,
  customise: (placeholders: ReturnType<typeof makePlaceholder>[], nonce: string) => void,
) {
  const slide = makeSlide("s1");
  installHost([slide], [], slide, (v) => v !== "1.8");
  faults.refuseGroups = 1000;
  await insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), left: 20, top: 20 });
  const shapes = slide.created.slice();
  const anchor = shapes.find((s) => s.tagStore.get(CHART_TAG))!;
  const placeholders = Array.from({ length: count }, (_, i) => makePlaceholder("Body", box, "", "Body " + i));
  customise(placeholders, anchor.tagStore.get(CHART_DRAW_TAG)!);
  for (const p of placeholders) slide.created.push(p);
  const found = (await listChartsInDeck()).charts.filter((c) => c.target.shapeId === anchor.id);
  expect(found, "set-up: the chart was not found").toHaveLength(1);
  await updateChartsInSlides([
    { scene: buildChart(second), target: found[0].target, opts: { tagData: JSON.stringify(second) } },
  ]);
  return { strays: shapes.filter((s) => s !== anchor && !s.deleted).length, parts: shapes.length - 1 };
}

describe("a crowded slide's placeholders", () => {
  it.each([16, 17, 60, 450])("%i empty placeholders leave no stray after an update", async (count) => {
    const r = await update(count, () => {});
    expect(r.strays, `old parts left alive on a slide with ${count} placeholders`).toBe(0);
  });

  it("the last of 40 placeholders holding the chart's nonce still leaves the parts alone", async () => {
    const r = await update(40, (ph, nonce) => ph[39].tagStore.set(CHART_DRAW_TAG, nonce));
    expect(r.strays, "a nonce held past the 16th placeholder went unseen").toBe(r.parts);
  });

  it("a placeholder the host refuses among 40 holds no nonce and costs no stray", async () => {
    const r = await update(40, (ph) => ph.splice(7, 1, makeDatePlaceholder()));
    expect(r.strays, "one refuser must not make the whole slide silent").toBe(0);
  });
});
