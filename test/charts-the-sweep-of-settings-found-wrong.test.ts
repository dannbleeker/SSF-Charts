/** Ordinary charts the sweep of random settings found with a number missing, struck through, cut or on another. */
import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { contrastRatio } from "../src/core/color";
import { placeLabels } from "../src/core/labels";
import { lineMeetsBox } from "../src/core/layout/line-labels";
import type { LineNode, SceneNode, TextNode } from "../src/core/scene";
import { inkOf, sharedInk } from "./helpers/label-ink";

const draw = (cfg: object) => buildChart(cfg as Parameters<typeof buildChart>[0]).nodes;
const texts = (nodes: SceneNode[], name: RegExp) =>
  nodes.filter((n): n is TextNode => n.kind === "text" && !!n.text && name.test(n.name ?? ""));
const pairs = (all: TextNode[]) =>
  all.flatMap((p, i) =>
    all
      .slice(i + 1)
      .filter((q) => sharedInk(p, q) > 1)
      .map((q) => `${p.text} on ${q.text}`),
  );
const struck = (nodes: SceneNode[], line: RegExp, name: RegExp) => {
  const lines = nodes.filter((n): n is LineNode => n.kind === "line" && line.test(n.name ?? ""));
  return texts(nodes, name).flatMap((t) => {
    const { x0, y0, x1, y1 } = inkOf(t);
    const core = { x: x0 + 2, y: y0 + 2, w: x1 - x0 - 4, h: y1 - y0 - 4 };
    return lines.some((l) => lineMeetsBox(l, core)) ? [t.text] : [];
  });
};

describe("a number on a sideways bar", () => {
  it("is printed at the size the bar has room for", () => {
    const labels = texts(
      draw({
        kind: "clustered",
        width: 720,
        height: 405,
        title: "Sales by quarter",
        data: {
          categories: ["2024", "2025", "2026", "2027", "2028"],
          series: [
            { name: "APAC", values: [37, 27, 42, 81, 35] },
            { name: "Benelux", values: [44, 78, 52, 53, 38] },
            { name: "Other", values: [53, 59, 31, 49, 73] },
          ],
        },
        style: { fontSize: 12 },
        decorations: {},
        horizontal: true,
      }),
      /^label-/,
    );
    expect(labels).toHaveLength(15);
    expect(Math.min(...labels.map((t) => t.fontSize))).toBeGreaterThan(8);
  });

  it("makes way for the line's number, which would be left out", () => {
    const nodes = draw({
      ...{
        kind: "combo",
        width: 640,
        height: 360,
        data: {
          categories: ["Retail", "Core"],
          series: [
            { name: "West", values: [64, 42] },
            { name: "Nordics", values: [38, 22] },
            { name: "Margin %", values: [16, 16], type: "line" },
          ],
        },
        decorations: {},
      },
      horizontal: true,
    });
    expect(texts(nodes, /^combo-label-/)).toHaveLength(2);
    expect(pairs(texts(nodes, /label-/))).toEqual([]);
  });
});

describe("dots and ranges", () => {
  it.each([
    [
      "a lollipop's total",
      {
        kind: "clustered",
        width: 720,
        height: 405,
        data: {
          categories: ["EMEA"],
          series: [
            { name: "East", values: [258] },
            { name: "Core", values: [903] },
            { name: "Retail", values: [257] },
          ],
        },
        decorations: { totals: true, barStyle: "lollipop" },
        horizontal: true,
      },
    ],
    [
      "two close ends of a range",
      {
        kind: "clustered",
        width: 640,
        height: 360,
        data: {
          categories: ["2027"],
          series: [
            { name: "West", values: [77] },
            { name: "EMEA", values: [75] },
          ],
        },
        decorations: { barStyle: "range" },
      },
    ],
    [
      "the names of the series",
      {
        kind: "clustered",
        width: 640,
        height: 360,
        data: {
          categories: ["Core", "North", "Nordics", "South", "East", "West", "Online", "Retail"],
          series: [
            { name: "South", values: [0.53, 0.32, 0.54, 0.61, 0.27, 0.72, 0.27, 0.89] },
            { name: "West", values: [0.06, 0.91, 0.86, 0.43, 0.31, 0.74, 0.24, 0.79] },
          ],
        },
        style: { fontSize: 18 },
        decorations: { barStyle: "range" },
      },
    ],
  ])("no number stands on %s", (_, cfg) => {
    const all = texts(draw(cfg), /label-|^total-/);
    expect(pairs(all)).toEqual([]);
    expect(texts(all, /^label-/)).toHaveLength(cfg.data.series.flatMap((s) => s.values).length);
  });

  it("a third number of a sideways range stands clear of its line", () => {
    expect(
      struck(
        draw({
          kind: "clustered",
          width: 900,
          height: 480,
          data: {
            categories: ["2026"],
            series: [
              { name: "APAC", values: [86] },
              { name: "Nordics", values: [26] },
              { name: "Online", values: [67] },
            ],
          },
          decorations: { barStyle: "range" },
          horizontal: true,
        }),
        /^range-/,
        /^label-/,
      ),
    ).toEqual([]);
  });
});

describe("a number beside its own line", () => {
  it("steps to the free side of a steep climb", () => {
    expect(
      struck(
        draw({
          kind: "clustered",
          width: 960,
          height: 540,
          data: {
            categories: ["2021", "2022", "2023", "2024", "2025", "2026", "2027"],
            series: [{ name: "Benelux", values: [-23, 11, 36, -19, -27, 49, 21] }],
          },
          decorations: {},
          pareto: true,
        }),
        /^combo-line-/,
        /^combo-label-/,
      ),
    ).toEqual([]);
    expect(
      struck(
        draw({
          kind: "line",
          width: 900,
          height: 480,
          data: {
            categories: ["2021", "2022", "2023", "2025", "2026"],
            series: [{ name: "North", values: [93827092, 41975278, 80246855, 48148113, 43209845] }],
          },
          decorations: {},
        }),
        /^line-/,
        /^label-/,
      ),
    ).toEqual([]);
  });

  it("is not left out for a band's name that moves away", () => {
    expect(
      texts(
        draw({
          kind: "clustered",
          width: 720,
          height: 405,
          data: {
            categories: ["East", "Other", "Retail", "Benelux"],
            series: [{ name: "West", values: [40, 72, 71, 54] }],
          },
          decorations: { bands: [{ axis: "y", from: 1, to: 70, label: "Forecast period" }] },
          pareto: true,
        }),
        /^combo-label-/,
      ),
    ).toHaveLength(4);
  });

  it("across a column's edge is read on both sides of it", () => {
    const label = texts(
      draw({
        kind: "combo",
        width: 720,
        height: 405,
        data: {
          categories: ["2022", "2023", "2027"],
          series: [
            { name: "South", values: [null, 60, 60] },
            { name: "Core", values: [35, 80, 12] },
            { name: "Margin %", values: [9, 37, 17], type: "marker" },
          ],
        },
        style: { fontSize: 8 },
        decorations: {},
        combo: { lineAxes: "independent" },
        scale: { min: 10 },
      }),
      /^combo-label-0-2$/,
    )[0];
    expect(contrastRatio(label.color as string, "#1baf7a")).toBeGreaterThan(3);
  });
});

describe("words and room", () => {
  it("a cascade's names are set smaller before they are cut", () => {
    for (const cfg of [
      {
        kind: "cascade",
        width: 720,
        height: 405,
        title: "Support volume breakdown — April",
        data: {
          categories: [
            "Total contacts | | Contacts",
            "Answered | Dropped contacts | Contacts",
            "With a case | Without a case | Incidents & Service Requests",
            "Solved in support | Not solved in support | Incidents & Service Requests",
          ],
          series: [{ name: "Volume", values: [2817, 1550, 1250, 1128] }],
        },
        style: { fontSize: 12 },
        decorations: {},
      },
      {
        kind: "cascade",
        width: 640,
        height: 360,
        data: {
          categories: [
            "Total contacts | | Contacts",
            "Answered | Dropped contacts | Contacts",
            "With a case | Without a case | Incidents & Service Requests",
          ],
          series: [{ name: "Volume", values: [3627, 3091, 1913] }],
        },
        style: { fontSize: 12 },
        decorations: {},
      },
      {
        kind: "cascade",
        width: 640,
        height: 360,
        data: {
          categories: [
            "Total contacts | | Contacts",
            "Answered | Dropped contacts | Contacts",
            "With a case | Without a case | Incidents & Service Requests",
            "Solved in support | Not solved in support | Incidents & Service Requests",
            "Total contacts | | Contacts",
          ],
          series: [{ name: "Volume", values: [3551, 2336, 1622, 1042, 809] }],
        },
        style: { fontSize: 12 },
        decorations: {},
      },
    ])
      expect(texts(draw(cfg), /./).filter((t) => t.text.includes("…"))).toEqual([]);
  });

  it("a butterfly's number past a short bar has the room to the edge", () => {
    expect(
      texts(
        draw({
          kind: "butterfly",
          width: 640,
          height: 360,
          data: { categories: ["Benelux", "Online"], series: [{ name: "South", values: [22, 85] }] },
          style: { fontSize: 12 },
          decorations: { labelContent: ["series", "value"] },
        }),
        /^label-/,
      ).map((t) => t.text),
    ).toEqual(["South 22", "South 85"]);
  });

  it("deviations are set smaller before one is left out", () => {
    const labels = texts(
      draw({
        kind: "clustered",
        width: 480,
        height: 300,
        data: {
          categories: ["Nordics", "EMEA", "East", "Core", "West", "Retail"],
          series: [
            { name: "APAC", values: [9876536, 92592525, 4938268, 96296226, 34567876, 55555515] },
            { name: "West", values: [25925907, 16049371, 24691340, 107407329, 58024649, 82715989] },
          ],
        },
        style: { fontSize: 14 },
        decorations: { variance: { actual: 1, reference: 0 } },
      }),
      /^variance-label-/,
    );
    expect(labels).toHaveLength(6);
    expect(pairs(labels)).toEqual([]);
  });

  it("a callout on the total over its column has no tail through it", () => {
    expect(
      struck(
        draw({
          kind: "stacked",
          width: 960,
          height: 540,
          title: "Revenue by segment",
          data: { categories: ["2026"], series: [{ name: "Retail", values: [79] }] },
          decorations: { totals: true, callouts: [{ text: "Launch", category: 0 }] },
        }),
        /^callout-tail-/,
        /^total-/,
      ),
    ).toEqual([]);
  });
});

describe("a bubble's name", () => {
  it("is on the bigger chart too", () => {
    const cfg = {
      kind: "bubble",
      width: 900,
      height: 480,
      data: {
        categories: ["Other", "West", "Direct to consumer", "Benelux", "Professional services", "APAC"],
        series: [
          { name: "X", values: [13, 6, 12, 18, 32, 98] },
          { name: "Y", values: [100, 58, 75, 73, 7, 57] },
          { name: "Size", values: [33, 65, 66, 100, 77, 94] },
        ],
      },
      decorations: {},
    };
    for (const k of [1, 1.25]) {
      const labels = texts(draw({ ...cfg, width: cfg.width * k, height: cfg.height * k }), /^label-/);
      expect(labels).toHaveLength(6);
    }
  });

  it("may use the corners a round mark leaves free", () => {
    // The one place there is, in the corner of the mark's box and off its circle.
    const at = { cx: 51.2, cy: 55.2, r: 0, w: 4, h: 4 };
    const bounds = { x: 53.2, y: 53.2, w: 4, h: 4 };
    const mark = { x: 36, y: 36, w: 20, h: 20 };
    expect(placeLabels([at], bounds, [mark], 2, true, true)).toHaveLength(0);
    expect(placeLabels([at], bounds, [{ ...mark, round: true }], 2, true, true)).toHaveLength(1);
  });
});
