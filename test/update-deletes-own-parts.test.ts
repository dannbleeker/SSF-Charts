/**
 * "Update chart" on an UNGROUPED chart must delete every part the chart drew,
 * whatever the redraw no longer draws (totals off, a kind change, a legend that
 * goes, a title removed) - and must still leave alone a user's own shape that a
 * hostile parts tag lists. The rule is `part-evidence.ts`; this pins both halves,
 * and pins that the name grammar it relies on covers every name the engine emits.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { CHART_TAG, insertSceneIntoSlide, listChartsInDeck, updateChartsInSlides } from "../src/render/powerpoint";
import { buildChart, DEFAULT_SIZE } from "../src/core/chart";
import { CHART_KINDS, sampleConfig } from "../src/core/samples";
import type { ChartConfig, ChartKind } from "../src/core/types";
import { isEngineName } from "../src/render/part-evidence";
import { installHost, makeSlide } from "./helpers/office-host";

afterEach(() => vi.unstubAllGlobals());

/** Draw `a` ungrouped, update it to `b`, return the names of old shapes still on the slide. */
async function leftOver(a: ChartConfig, b: ChartConfig): Promise<string[]> {
  const slide = makeSlide("s1");
  installHost([slide], [], slide, (v) => v !== "1.8");
  await insertSceneIntoSlide(buildChart(a), { tagData: "cfg" });
  const before = slide.created.slice();
  const tagged = before.find((s) => s.tagStore.get(CHART_TAG));
  if (!tagged) return [];
  const found = (await listChartsInDeck()).charts.filter((c) => c.target.shapeId === tagged.id);
  await updateChartsInSlides([{ scene: buildChart(b), target: found[0].target, opts: { tagData: "cfg" } }]);
  return before.filter((s) => !s.deleted).map((s) => String(s.name));
}

const cats = ["A", "B", "C", "D"];
const two = [
  { name: "S1", values: [3, 4, 5, 6] },
  { name: "S2", values: [1, 2, 3, 4] },
];
const base = (over: Partial<ChartConfig>): ChartConfig =>
  ({ kind: "stacked", ...DEFAULT_SIZE, data: { categories: cats, series: two }, ...over }) as ChartConfig;

describe("Update chart deletes every old part (ungrouped chart)", () => {
  it("title removed", async () => {
    expect(await leftOver(base({ title: "Revenue" }), base({}))).toEqual([]);
  });
  it("totals and CAGR switched off", async () => {
    const a = base({ decorations: { totals: true, cagr: { from: 0, to: 3 } } });
    expect(await leftOver(a, base({}))).toEqual([]);
  });
  it("kind changed stacked -> pie", async () => {
    const pie = { kind: "pie", ...DEFAULT_SIZE, data: { categories: cats, series: [two[0]] } } as ChartConfig;
    expect(await leftOver(base({}), pie)).toEqual([]);
  });
  it("scatter loses its second series and legend", async () => {
    const a = {
      kind: "scatter",
      ...DEFAULT_SIZE,
      data: {
        categories: ["a", "b", "c"],
        series: [
          { name: "X", values: [1, 2, 3] },
          { name: "Y", values: [3, 1, 2] },
        ],
      },
    } as ChartConfig;
    const b = { ...a, data: { ...a.data, series: a.data.series.slice(0, 1) } } as ChartConfig;
    expect(await leftOver(a, b)).toEqual([]);
  });

  for (const { kind } of CHART_KINDS) {
    it(`series removed: ${kind}`, async () => {
      const a = sampleConfig(kind);
      if (a.data.series.length < 2) return;
      const b = { ...a, data: { ...a.data, series: a.data.series.slice(0, -1) } } as ChartConfig;
      expect(await leftOver(a, b)).toEqual([]);
    });
    it(`decorations, title, legend, footnote stripped: ${kind}`, async () => {
      const b = {
        ...sampleConfig(kind),
        title: "",
        footnote: "",
        decorations: undefined,
        legend: false,
      } as unknown as ChartConfig;
      expect(await leftOver(sampleConfig(kind), b)).toEqual([]);
    });
    for (const to of ["clustered", "pie", "line"] as ChartKind[]) {
      it(`kind ${kind} -> ${to}`, async () => {
        expect(await leftOver(sampleConfig(kind), sampleConfig(to))).toEqual([]);
      });
    }
  }
});

describe("the engine's name grammar", () => {
  it("accepts every node name any kind emits, with every decoration on and off", () => {
    const bad = new Set<string>();
    const seen = new Set<string>();
    const decos = [
      undefined,
      { totals: true, grandTotal: true, cagr: { from: 0, to: 1 }, segmentLabels: true, seriesLabels: true },
      {
        totals: false,
        segmentLabels: false,
        seriesLabels: false,
        categoryAxis: false,
        valueAxis: false,
        gridlines: false,
      },
      {
        gridlines: true,
        valueAxis: true,
        categoryAxis: true,
        difference: { from: 0, to: 1 },
        valueLines: [{ mode: "mean" }],
      },
    ];
    for (const { kind } of CHART_KINDS) {
      const s = sampleConfig(kind);
      const variants: ChartConfig[] = [];
      for (const d of decos)
        for (const legend of [true, false, undefined])
          for (const text of [true, false])
            variants.push({
              ...s,
              ...(legend === undefined ? {} : { legend }),
              ...(text ? { title: "T", footnote: "F" } : {}),
              ...(d ? { decorations: d } : {}),
            } as unknown as ChartConfig);
      variants.push({ ...s, data: { ...s.data, series: s.data.series.slice(0, 1) } } as ChartConfig);
      for (const v of variants) {
        let scene;
        try {
          scene = buildChart(v);
        } catch {
          continue;
        }
        for (const n of scene.nodes)
          if (n.name) {
            seen.add(n.name);
            if (!isEngineName(n.name)) bad.add(`${kind}: ${n.name}`);
          }
      }
    }
    expect(seen.size).toBeGreaterThan(100);
    expect([...bad]).toEqual([]);
  });

  it("rejects the names PowerPoint and people give shapes", () => {
    for (const n of [
      "TextBox 7",
      "Rectangle 3",
      "Picture 2",
      "Google Shape;12;p3",
      "Tekstfelt 4",
      "My Title",
      "Title 1",
      "",
      "Content Placeholder 2",
    ])
      expect(isEngineName(n), n).toBe(false);
    for (const n of ["seg-0-2", "cagr-line", "legend-chip-3", "title", "tile-DE", "bar-12-f1"])
      expect(isEngineName(n), n).toBe(true);
  });
});
