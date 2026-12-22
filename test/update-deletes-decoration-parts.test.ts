/**
 * Update must delete every part of the OLD drawing, including the parts only an
 * option draws: a band, a fill between two lines, a boxplot's mean, a waterfall's
 * spacer bridge, a peer band. The name grammar (`part-evidence.ts`) had no stem
 * for four of those families, so Update left their shapes on the slide as orphans
 * under the redraw. An orphan is worse than a refused delete, so each family is
 * drawn, then removed by an Update, and nothing of it may remain.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { CHART_TAG, insertSceneIntoSlide, listChartsInDeck, updateChartsInSlides } from "../src/render/powerpoint";
import { buildChart, DEFAULT_SIZE } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { installHost, makeSlide } from "./helpers/office-host";

afterEach(() => vi.unstubAllGlobals());

/** Draw `a` ungrouped, update it to `b`, return the names of old shapes still on the slide. */
async function leftOver(a: ChartConfig, b: ChartConfig): Promise<string[]> {
  const slide = makeSlide("s1");
  installHost([slide], [], slide, (v) => v !== "1.8");
  await insertSceneIntoSlide(buildChart(a), { tagData: "cfg" });
  const before = slide.created.slice();
  const tagged = before.find((s) => s.tagStore.get(CHART_TAG))!;
  const found = (await listChartsInDeck()).charts.filter((c) => c.target.shapeId === tagged.id);
  await updateChartsInSlides([{ scene: buildChart(b), target: found[0].target, opts: { tagData: "cfg" } }]);
  return before.filter((s) => !s.deleted).map((s) => String(s.name));
}

const data = {
  categories: ["A", "B", "C", "D"],
  series: [
    { name: "S1", values: [3, 4, 5, 6] },
    { name: "S2", values: [1, 2, 3, 4] },
  ],
};
const mk = (kind: string, d: object, extra: object = {}) =>
  ({ kind, ...DEFAULT_SIZE, data: d, ...extra }) as unknown as ChartConfig;
const observations = {
  categories: ["a", "b"],
  series: [1, 2, 3, 4, 5, 6, 7, 8, 9].map((i) => ({ name: "Run " + i, values: [i, i * 2] })),
};

describe("shapes only an option draws are deleted by the Update that removes the option", () => {
  it("a band on the value axis", async () => {
    const a = mk("stacked", data, { decorations: { bands: [{ axis: "y", from: 2, to: 6, label: "Target zone" }] } });
    expect(await leftOver(a, mk("stacked", data))).toEqual([]);
  });

  it("a boxplot's mean marker", async () => {
    const a = mk("boxplot", observations, { boxplot: { showMean: true } });
    expect(await leftOver(a, mk("boxplot", observations))).toEqual([]);
  });

  it("a waterfall's spacer bridge", async () => {
    const d = {
      categories: ["Start", "Up", "", "Down", "End"],
      series: [{ name: "v", values: [10, 4, null, -3, 11] }],
    };
    const a = mk("waterfall", d, { waterfall: { spacerIndices: [2] } });
    expect(await leftOver(a, mk("waterfall", d))).toEqual([]);
  });

  it("the ribbon filled between two lines", async () => {
    const a = mk("line", data, { decorations: { fillBetween: [0, 1] } });
    expect(await leftOver(a, mk("line", data))).toEqual([]);
  });

  it("a line chart's confidence band rows", async () => {
    const d = {
      categories: data.categories,
      series: [...data.series, { name: "Band low", values: [1, 2, 3, 4] }, { name: "Band high", values: [4, 5, 6, 7] }],
    };
    expect(await leftOver(mk("line", d), mk("line", data))).toEqual([]);
  });
});
