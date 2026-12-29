import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig, ChartKind } from "../src/core/types";

/**
 * Two printed sums no list of the printed numbers knew of. The "100% = N" note was formatted alone, so a pie of 4.4, 5.6 and 4.1 stood
 * over "100% = 14"; and small multiples took their decimals from the typed cells, so the panel whose waterfall ended on 13.5 printed
 * whole numbers beside a panel of 1.5 and 2.5.
 */
const texts = (cfg: ChartConfig, name: RegExp) =>
  buildChart(cfg).nodes.flatMap((n) => (n.kind === "text" && name.test(n.name ?? "") ? [n.text] : []));
const decimals = (said: string[]) => [
  ...new Set(said.flatMap((t) => t.match(/\d+(\.\d+)?/g) ?? []).map((t) => t.split(".")[1]?.length ?? 0)),
];

const noted = (kind: ChartKind, rows: number[][], decorations: ChartConfig["decorations"]): ChartConfig => ({
  kind,
  width: 600,
  height: 400,
  data: { categories: rows[0].map((_, c) => `C${c}`), series: rows.map((values, i) => ({ name: `S${i}`, values })) },
  decorations: { hundredPercentNote: true, segmentLabels: true, seriesLabels: false, ...decorations },
});

describe("the 100% note and the labels over it", () => {
  const cases: [ChartKind, number[][]][] = [
    ["pie", [[4.4, 5.6, 4.1]]],
    ["pie", [[3.4, 7.1]]],
    ["pie", [[2.5, 2.5]]],
    ["doughnut", [[4.4, 5.6, 4.1]]],
    ["doughnut", [[2.5, 2.5]]],
    [
      "stacked100",
      [
        [3.4, 6.1],
        [7.1, 4.4],
      ],
    ],
    [
      "stacked100",
      [
        [2.5, 1.5],
        [2.5, 3.5],
      ],
    ],
  ];
  it.each(cases)("%s %j", (kind, rows) => {
    const cfg = noted(kind, rows, { labelContent: ["value"] });
    const note = texts(cfg, /^footnote$/);
    expect(note).toHaveLength(1);
    expect(decimals([note[0].replace("100% = ", ""), ...texts(cfg, /label/)])).toHaveLength(1);
  });

  it("is a number of its own where the labels are percentages", () => {
    expect(texts(noted("pie", [[2.5, 2.5]], {}), /^footnote$/)).toEqual(["100% = 5"]);
    expect(
      texts(
        noted(
          "stacked100",
          [
            [2.5, 2.5],
            [2.5, 2.5],
          ],
          {},
        ),
        /^footnote$/,
      ),
    ).toEqual(["100% = 5"]);
  });

  it("does not touch a chart without one", () => {
    const cfg = noted("pie", [[4.4, 5.6, 4.1]], { labelContent: ["value"], hundredPercentNote: false });
    expect(texts(cfg, /label/).sort()).toEqual(["4.1", "4.4", "5.6"]);
  });
});

it("gives every panel of a waterfall the decimals of the largest total", () => {
  const cfg: ChartConfig = {
    kind: "waterfall",
    width: 700,
    height: 300,
    multiples: {},
    waterfall: { totalIndices: [3] },
    data: {
      categories: ["a", "b", "c", "t"],
      series: [
        { name: "A", values: [4.5, 4.5, 4.5, null] },
        { name: "B", values: [1.5, 2.5, 1.5, null] },
      ],
    },
    decorations: { segmentLabels: true },
  };
  const [first, second] = [texts(cfg, /^p0-label/), texts(cfg, /^p1-label/)];
  expect(first.length).toBeGreaterThan(3);
  expect(second.length).toBeGreaterThan(3);
  expect(decimals([...first, ...second])).toEqual([0]);
});
