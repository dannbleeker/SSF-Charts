// @vitest-environment jsdom
/**
 * Only PowerPoint's whole default furniture names are skipped unread. A readable placeholder a deck
 * names "Footer notes" holding a chart's nonce must be read, or Update deletes the old chart's parts
 * under it.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import {
  CHART_DRAW_TAG,
  CHART_TAG,
  insertSceneIntoSlide,
  listChartsInDeck,
  updateChartsInSlides,
} from "../src/render/powerpoint";
import { isFurniturePlaceholder } from "../src/render/chart-tags";
import { buildChart, DEFAULT_SIZE } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { faults, installHost, makePlaceholder, makeSlide } from "./helpers/office-host";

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

async function updateWithHolder(name: string) {
  const slide = makeSlide("s1");
  installHost([slide], [], slide, (v) => v !== "1.8");
  faults.refuseGroups = 1000;
  await insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), left: 20, top: 20 });
  const shapes = slide.created.slice();
  const anchor = shapes.find((s) => s.tagStore.get(CHART_TAG))!;
  const ph = makePlaceholder("Body", { left: 40, top: 300, width: 300, height: 100 }, "", name);
  ph.tagStore.set(CHART_DRAW_TAG, anchor.tagStore.get(CHART_DRAW_TAG)!);
  slide.created.push(ph);
  const found = (await listChartsInDeck()).charts.filter((c) => c.target.shapeId === anchor.id);
  await updateChartsInSlides([
    { scene: buildChart(second), target: found[0].target, opts: { tagData: JSON.stringify(second) } },
  ]);
  return { deleted: shapes.filter((s) => s !== anchor && s.deleted).length, parts: shapes.length - 1 };
}

describe("furniture placeholders are recognised by their whole default name", () => {
  const asShape = (name: string) =>
    makePlaceholder("Body", { left: 0, top: 0, width: 1, height: 1 }, "", name) as never;
  it.each([
    "Date Placeholder 3",
    "Footer Placeholder 4",
    "Slide Number Placeholder 5",
    "Header Placeholder 2",
    "Pladsholder til dato 3",
    "Pladsholder til sidefod 4",
    "Pladsholder til diasnummer 5",
  ])("%s is furniture", (name) => expect(isFurniturePlaceholder(asShape(name))).toBe(true));
  it.each([
    "Footer notes",
    "Header image",
    "Date picker",
    "Slide number panel",
    "Pladsholder til sidefod 4 extra",
    "Footer Placeholder",
    "Body",
  ])("%s is not furniture", (name) => expect(isFurniturePlaceholder(asShape(name))).toBe(false));
});

describe("a readable placeholder named like furniture, holding the chart's nonce", () => {
  for (const name of [
    "Footer notes",
    "Header image",
    "Date picker",
    "Slide number panel",
    "Pladsholder til sidefod 4 extra",
  ])
    it(`${name}: the old parts are kept`, async () => {
      const r = await updateWithHolder(name);
      expect(r.parts).toBeGreaterThan(3);
      expect(r.deleted, `${name}: parts deleted despite a readable nonce holder`).toBe(0);
    });
});
