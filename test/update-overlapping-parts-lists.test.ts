import { afterEach, describe, expect, it, vi } from "vitest";
import {
  CHART_PARTS_TAG,
  CHART_TAG,
  insertSceneIntoSlide,
  listChartsInDeck,
  updateChartsInSlides,
} from "../src/render/powerpoint";
import { buildChart, DEFAULT_SIZE } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { installHost, makeSlide } from "./helpers/office-host";

afterEach(() => vi.unstubAllGlobals());

const config: ChartConfig = {
  kind: "stacked",
  ...DEFAULT_SIZE,
  data: {
    categories: ["A", "B"],
    series: [
      { name: "S1", values: [3, 4] },
      { name: "S2", values: [1, 2] },
    ],
  },
};

/** Two charts on one slide: A (lower ids) and B (higher ids), each with its own parts tag. */
async function twoCharts() {
  const slide = makeSlide("s1");
  installHost([slide], [], slide, (v) => v !== "1.8");
  const scene = buildChart(config);
  await insertSceneIntoSlide(scene, { tagData: "cfgA" });
  const nA = slide.created.length;
  const a = slide.created.find((s) => s.tagStore.get(CHART_TAG))!;
  await insertSceneIntoSlide(scene, { tagData: "cfgB" });
  const bShapes = slide.created.slice(nA);
  const b = bShapes.find((s) => s.tagStore.get(CHART_TAG))!;
  const bParts = bShapes.filter((s) => s !== b);
  const aParts = slide.created.slice(0, nA).filter((s) => s !== a);
  return { slide, scene, a, b, aParts, bParts };
}

async function updateA(h: Awaited<ReturnType<typeof twoCharts>>) {
  const found = (await listChartsInDeck()).charts.filter((c) => c.target.shapeId === h.a.id);
  await updateChartsInSlides([{ scene: h.scene, target: found[0].target, opts: { tagData: "cfgA" } }]);
}

describe("two charts whose parts lists overlap without being identical", () => {
  it("a SUPERSET list on the older chart never deletes the newer chart's parts", async () => {
    const h = await twoCharts();
    h.a.tagStore.set(CHART_PARTS_TAG, JSON.stringify([...h.aParts, ...h.bParts].map((s) => s.id)));
    await updateA(h);
    expect(h.bParts.filter((s) => s.deleted).length, "victim chart B lost parts").toBe(0);
    expect(h.b.deleted, "victim anchor deleted").toBeFalsy();
  });

  it("a PARTIAL overlap on the older chart never deletes the shared ids", async () => {
    const h = await twoCharts();
    const stolen = h.bParts.slice(0, 3);
    h.a.tagStore.set(CHART_PARTS_TAG, JSON.stringify([...h.aParts, ...stolen].map((s) => s.id)));
    await updateA(h);
    expect(stolen.filter((s) => s.deleted).length, "victim chart B lost parts").toBe(0);
  });
});
