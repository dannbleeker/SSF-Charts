// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { RectNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, importConfig } from "./helpers/pane-boot";

const build = (cfg: unknown) => buildChart(cfg as ChartConfig).nodes;

describe("a chip on a chart drawn as dots", () => {
  const data = {
    categories: ["a", "b", "c"],
    series: [
      { name: "Plan", values: [5, 7, 6], scenario: "PL" },
      { name: "Actual", values: [6, 8, 9], scenario: "FC" },
    ],
  };
  for (const barStyle of ["dot", "lollipop", "range"])
    for (const extra of [
      { kind: "clustered", horizontal: true },
      { kind: "combo", horizontal: true, combo: { columns: "clustered" } },
    ])
      it(`${extra.kind} ${barStyle}: every chip is solid, as the dots are`, () => {
        const chips = build({ ...extra, data, width: 480, height: 320, decorations: { barStyle } }).filter(
          (n): n is RectNode => n.kind === "rect" && /chip/.test(n.name ?? ""),
        );
        expect(chips).toHaveLength(2);
        for (const c of chips) {
          expect(c.pattern).toBeUndefined();
          expect(c.fill).not.toBe("none");
        }
      });
});

describe("a band row that is not drawn", () => {
  const data = {
    categories: ["a", "b", "c"],
    series: [
      { name: "Sales", values: [10, 20, 30] },
      { name: "Cost", values: [40, 50, 80] },
      { name: "Band low", values: [500, 600, 700] },
    ],
  };
  const difference = { from: 0, to: 2, series: 2 };
  for (const [name, decorations] of Object.entries({
    "a plain line": { difference },
    "a slope chart": { difference, slope: true },
    "a sparkline": { difference, sparkline: true },
    "a bump chart": { difference, bump: true },
  }))
    it(`${name} draws no arrow for it, and nothing off the chart`, () => {
      const nodes = build({
        kind: "line",
        width: 480,
        height: 300,
        data,
        decorations,
      });
      expect(nodes.filter((n) => /^diff/.test(n.name ?? "")).map((n) => (n as TextNode).text)).toEqual([]);
    });
});

describe("an index that is an object", () => {
  const unsummable = { toString: null, valueOf: null };
  for (const [name, decorations] of Object.entries({
    cagr: { cagr: { from: 0, to: unsummable } },
    difference: { difference: { from: unsummable, to: unsummable, series: unsummable } },
    list: { cagr: { from: [unsummable], to: 2 } },
  }))
    it(`${name}: the chart opens in the pane with its controls`, async () => {
      installHost([makeSlide("s1")]);
      await bootPane();
      await importConfig({ ...sampleConfig("stacked"), decorations } as unknown as ChartConfig);
      expect(document.querySelectorAll("#options input").length).toBeGreaterThan(5);
    });

  it("a waterfall's series name that is an object opens too", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const cfg = structuredClone(sampleConfig("waterfall"));
    (cfg.data.series[0] as { name: unknown }).name = unsummable;
    cfg.title = "opened";
    await importConfig(cfg);
    expect($<HTMLInputElement>("chart-title").value).toBe("opened");
  });
});
