import { BoxHash, type GridBox } from "../src/core/grid";
import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { placeLabels } from "../src/core/labels";
import { withNodesHeld } from "../src/core/node-budget";
import { sampleConfig } from "../src/core/samples";
import { nameBeside, type TextNode } from "../src/core/scene";
import { spreadAlongAxis } from "../src/core/spread";
import type { ChartConfig } from "../src/core/types";

/**
 * A config at the size caps comes from other people's decks and links. Three passes grew with the square of its size: 256 callouts
 * over 4096 categories took 17 s, labels or a spread over 4096 points on one spot 8 s each, with the pane frozen. The limits here
 * leave room for a busy machine; each case took several times its limit before.
 */
/** A GitHub runner under coverage has been several times slower than the machines these limits were measured on. */
const SLOWNESS = process.env.CI ? 3 : 1;
const seconds = (run: () => void) => {
  const start = performance.now();
  run();
  return (performance.now() - start) / 1000 / SLOWNESS;
};

describe("work at the size caps is bounded", () => {
  it("256 callouts over 4096 categories", () => {
    const cfg = sampleConfig("stacked");
    const n = 4096;
    cfg.data = {
      categories: Array.from({ length: n }, (_, i) => `C${i}`),
      series: [
        { name: "A", values: Array.from({ length: n }, (_, i) => 10 + (i % 7)) },
        { name: "B", values: Array.from({ length: n }, (_, i) => 5 + (i % 5)) },
      ],
    };
    cfg.decorations = {
      ...cfg.decorations,
      callouts: Array.from({ length: 256 }, (_, i) => ({ category: i * 16, text: `Note ${i}` })),
    };
    expect(seconds(() => buildChart(cfg))).toBeLessThan(9);
  }, 120000);

  /** Every label asks whether its name ends in Arabic, and the question read the whole of the name: 12 s for a chart that took one. */
  it("100,000 labels with names at the length cap", () => {
    const [latin, arabic] = ["Omsætning ".repeat(200), "المبيعات ".repeat(220)];
    expect(
      seconds(() => {
        for (let i = 0; i < 50_000; i++) if (nameBeside(latin, "5") === nameBeside(arabic, "5")) throw new Error();
      }),
    ).toBeLessThan(2);
  }, 120000);

  /** A label cost what its name is long, not what it has room for: 7 s a chart in every script but plain Latin. */
  it.each(["Omsætning ", "Salg – nord ", "المبيعات ", "١٢٣ ", "销售收入", "😀", "🇩🇰", "a\u0301", "a\n"])(
    "2,400 labels with names of 2,000 characters: %s",
    (word) => {
      const name = (i: number) => `${i}${word.repeat(1000)}`.slice(0, 1999);
      const [cats, series] = [60, 40].map((n) => Array.from({ length: n }, (_, i) => i));
      const cfg: ChartConfig = {
        kind: "line",
        width: 480,
        height: 300,
        data: {
          categories: cats.map(name),
          series: series.map((j) => ({ name: name(j), values: cats.map((i) => (i * 37 + j * 91) % 101) })),
        },
        decorations: { segmentLabels: true, labelContent: ["value", "percent", "series", "category"] },
      };
      expect(seconds(() => buildChart(cfg))).toBeLessThan(4);
    },
    120000,
  );

  /** A text was capped in length and not in lines, and each pass that places labels reads every line: 20 s and more for one chart. */
  it("256 callouts and bands of a thousand lines each, and 256 value lines", () => {
    const text = "a\n".repeat(1000);
    const every = Array.from({ length: 256 }, (_, i) => i);
    const cfg: ChartConfig = {
      ...sampleConfig("clustered"),
      data: {
        categories: every.slice(0, 24).map(String),
        series: [1, 2, 3].map((s) => ({ name: `S${s}`, values: every.slice(0, 24).map((i) => (i * 37 * s) % 101) })),
      },
      decorations: {
        callouts: every.map((i) => ({ category: i % 24, text })),
        bands: every.map((i) => ({ axis: "x" as const, from: i % 24, to: (i + 1) % 24, label: text })),
        valueLines: every.map((value) => ({ mode: "value" as const, value })),
      },
    };
    expect(seconds(() => buildChart(cfg))).toBeLessThan(5);
  }, 120000);

  it("256 series with every label, line and callout on", () => {
    const n = 256;
    const every = Array.from({ length: n }, (_, i) => i);
    const cfg = sampleConfig("line");
    cfg.data = {
      categories: every.map((i) => `C${i}`),
      series: every.map((j) => ({ name: `S${j}`, values: every.map((i) => ((i * 37 + j * 91) % 101) - 10) })),
    };
    cfg.decorations = {
      segmentLabels: true,
      seriesLabels: true,
      valueLines: every.map((i) => ({ mode: "value" as const, value: i / 3 })),
      callouts: every.map((i) => ({ category: i, text: `Note ${i}` })),
    };
    expect(seconds(() => buildChart(cfg))).toBeLessThan(12);
  }, 240000);

  it("256 callouts, lines and bands and a grand total over 25,000 shapes", () => {
    const every = Array.from({ length: 256 }, (_, i) => i);
    const [cats, series] = [128, 96];
    const build = () =>
      buildChart({
        ...sampleConfig("clustered"),
        data: {
          categories: every.slice(0, cats).map((i) => `C${i}`),
          series: every.slice(0, series).map((j) => ({
            name: `S${j}`,
            values: every.slice(0, cats).map((i) => ((i * 37 + j * 91) % 101) - 10),
          })),
        },
        decorations: {
          segmentLabels: true,
          totals: true,
          grandTotal: true,
          barStyle: "range",
          callouts: every.map((i) => ({ category: Math.floor((i * cats) / 256), text: `Note ${i}` })),
          valueLines: every.map((i) => ({ mode: "value", value: i / 3, label: `v${i}` })),
          bands: every.map((i) => ({ axis: i % 2 ? "x" : "y", from: i / 3, to: i / 3 + 1, label: `band${i}` })),
        },
      });
    // Took 14 s under coverage before round 79; 2.4 s on the runner when this was written, 5.7 s on a slow one.
    expect(seconds(() => build())).toBeLessThan(9);
  }, 240000);

  /** Each point once searched every piece of its line for its own. Counted, not timed: a busy machine cannot fail it. */
  it("a long line is not searched once a category", () => {
    const n = 4096;
    const cfg = sampleConfig("line");
    cfg.data = {
      categories: Array.from({ length: n }, (_, i) => `C${i}`),
      series: [{ name: "A", values: Array.from({ length: n }, (_, i) => i % 7) }],
    };
    const real = Array.prototype.filter;
    let visited = 0;
    Array.prototype.filter = function (this: unknown[], ...args: Parameters<typeof real>) {
      visited += this.length;
      return real.apply(this, args);
    } as typeof real;
    try {
      buildChart(cfg);
    } finally {
      Array.prototype.filter = real;
    }
    expect(visited).toBeLessThan(100 * n);
  });

  it("nor are the steps of a shaded gap", () => {
    const n = 2048;
    const cfg = sampleConfig("line");
    cfg.data = {
      categories: Array.from({ length: n }, (_, i) => `C${i}`),
      series: ["A", "B"].map((name, s) => ({ name, values: Array.from({ length: n }, (_, i) => (i % 7) + 9 * s) })),
    };
    cfg.decorations = { ...cfg.decorations, fillBetween: [0, 1], stepped: "center" };
    const real = Array.prototype.filter;
    let visited = 0;
    Array.prototype.filter = function (this: unknown[], ...args: Parameters<typeof real>) {
      visited += this.length;
      return real.apply(this, args);
    } as typeof real;
    try {
      buildChart(cfg);
    } finally {
      Array.prototype.filter = real;
    }
    expect(visited).toBeLessThan(200 * n);
  });

  /** A dot's label was filed in every square of the page its ink covers, and a long name in a huge font covers millions. */
  it.each(["dot", "lollipop", "range"] as const)(
    "names at the length cap beside %s marks in a huge font",
    (barStyle) => {
      const cfg = sampleConfig("clustered");
      cfg.data = {
        categories: ["a", "b", "c"],
        series: ["A", "B"].map((s) => ({ name: s.repeat(300), values: [5, 5, 5] })),
      };
      cfg.style = { ...cfg.style, fontSize: 2000 };
      cfg.decorations = { barStyle, segmentLabels: true, labelContent: ["series"] };
      expect(seconds(() => buildChart(cfg))).toBeLessThan(2);
    },
    120000,
  );

  /**
   * Long labels once made the cells of the dots' index so large that each held most of the chart, and later a label that
   * was dropped stayed in the index, so every later label was asked of it. Counted, not timed: a slow runner failed it.
   */
  it.each(["dot", "lollipop", "range"] as const)(
    "%s marks, hundreds of categories of them, with long labels",
    (barStyle) => {
      const n = 500;
      const cfg = sampleConfig("clustered");
      cfg.data = {
        categories: Array.from({ length: n }, (_, i) => `Category number ${i}`),
        series: Array.from({ length: 18 }, (_, s) => ({
          name: `Series ${s}`,
          values: Array.from({ length: n }, (_, i) => ((i * 7 + s * 13) % 97) + s),
        })),
      };
      cfg.decorations = { barStyle, segmentLabels: true, labelContent: ["value", "percent", "series", "category"] };
      const real = BoxHash.prototype.some;
      let asked = 0;
      BoxHash.prototype.some = function <T>(this: BoxHash<T>, box: GridBox, test: (item: T) => boolean) {
        return real.call(this, box, (item) => {
          asked++;
          return test(item as T);
        });
      };
      try {
        buildChart(cfg);
      } finally {
        BoxHash.prototype.some = real;
      }
      expect(asked).toBeLessThan(1_000_000);
    },
    120000,
  );

  /** The title's size was searched for again, the whole title measured at every half point, wherever a layout asked. */
  it("a long title in a huge font over many columns", () => {
    const n = 600;
    const cfg: ChartConfig = {
      kind: "mekko",
      title: "T ".repeat(1000),
      width: 7199,
      height: 7199,
      style: { fontSize: 2000 },
      data: {
        categories: Array.from({ length: n }, (_, i) => `C${i}`),
        series: [{ name: "S", values: Array.from({ length: n }, () => 5) }],
      },
    };
    expect(seconds(() => buildChart(cfg))).toBeLessThan(3);
  }, 120000);

  it("the panels of small multiples count together", () => {
    // Twelve columns, the last the tallest: the grand total steps aside for its total, unless the panels before it hold too much.
    const values = [40, 42, 45, 50, 52, 55, 60, 66, 70, 80, 90, 98];
    const cfg: ChartConfig = {
      kind: "stacked",
      width: 480,
      height: 300,
      data: { categories: values.map((_, i) => `C${i}`), series: [{ name: "S", values }] },
      decorations: { totals: true, grandTotal: true },
    };
    const x = (held: number) =>
      withNodesHeld(held, () => buildChart(cfg)).nodes.find((n): n is TextNode => n.name === "grand-total")!.x;
    expect(x(10_000)).toBe(x(0));
    expect(x(0)).toBeLessThan(x(15_000));
  });

  it("labels of 30,000 points on one spot", () => {
    const requests = Array.from({ length: 30000 }, () => ({ cx: 50, cy: 50, r: 3, w: 20, h: 10 }));
    const markers = requests.map((r) => ({ x: r.cx - 3, y: r.cy - 3, w: 6, h: 6 }));
    let placed = 0;
    const bounds = { x: 0, y: 0, w: 400, h: 300 };
    expect(seconds(() => (placed = placeLabels(requests, bounds, markers).length))).toBeLessThan(9);
    expect(placed, "the first labels still find their places").toBeGreaterThan(1);
  }, 240000);

  it("a scatter of 4,096 points on one spot, however many times it goes over its labels", () => {
    const at = Array.from({ length: 4096 }, (_, i) => (i === 0 ? 0 : i === 1 ? 10 : 5));
    const cfg: ChartConfig = {
      kind: "scatter",
      width: 7199,
      height: 7199,
      data: {
        categories: at.map((_, i) => `C${i}`),
        series: [
          { name: "X", values: at },
          { name: "Y", values: at },
        ],
      },
      decorations: { segmentLabels: true },
    };
    let names = 0;
    expect(
      seconds(() => (names = buildChart(cfg).nodes.filter((n) => /^label-/.test(n.name ?? "")).length)),
    ).toBeLessThan(9);
    expect(names).toBeGreaterThan(2);
  }, 240000);

  it("a spread of 8,192 points on one spot, which still moves them apart within the cap", () => {
    const items = Array.from({ length: 8192 }, () => ({ m: 100, c: 50, r: 4 }));
    let moved: number[] = [];
    expect(seconds(() => (moved = spreadAlongAxis(items, { limit: 6, min: 0, max: 200 })))).toBeLessThan(9);
    expect(moved.some((d) => d !== 0)).toBe(true);
    expect(moved.every((d) => Math.abs(d) <= 6)).toBe(true);
  }, 240000);
});
