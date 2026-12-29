import { describe, expect, it } from "vitest";
import { buildChart, DEFAULT_SIZE } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";
import type { RectNode, TextNode } from "../src/core/scene";

/** Cascade / decomposition chart: each stage is a subset of the previous. */

const cfg: ChartConfig = {
  kind: "cascade",
  ...DEFAULT_SIZE,
  data: {
    categories: [
      "Total contacts | | Contacts",
      "Answered | Dropped contacts | Contacts",
      "With a case | Without a case | Incidents",
      "Solved | Not solved | Incidents",
    ],
    series: [{ name: "Volume", values: [4986, 4616, 3405, 2685] }],
  },
};

const rect = (s: ReturnType<typeof buildChart>, name: string) => s.nodes.find((n) => n.name === name) as RectNode;
const text = (s: ReturnType<typeof buildChart>, name: string) => s.nodes.find((n) => n.name === name) as TextNode;

describe("cascade chart", () => {
  const s = buildChart(cfg);

  it("draws top-aligned stage bars with heights proportional to volume", () => {
    const bars = [0, 1, 2, 3].map((c) => rect(s, `stage-${c}`));
    for (const b of bars) expect(b.y).toBeCloseTo(bars[0].y); // top-aligned
    expect(bars[1].h / bars[0].h).toBeCloseTo(4616 / 4986, 2);
    expect(bars[3].h / bars[0].h).toBeCloseTo(2685 / 4986, 2);
    // Distinct per-stage colors.
    expect(new Set(bars.map((b) => b.fill)).size).toBe(4);
  });

  it("labels each stage with its value and % of the previous stage", () => {
    expect(text(s, "stage-label-1-0").text).toBe("Answered");
    expect(text(s, "stage-label-1-1").text).toBe("4,616");
    expect(text(s, "stage-label-1-2").text).toBe("(92.6%)");
    // First stage is the 100% base — no percentage line.
    expect(s.nodes.some((n) => n.name === "stage-label-0-2")).toBe(false);
  });

  it("each column is one flush split bar spanning exactly the previous continuing segment", () => {
    for (const c of [1, 2, 3]) {
      const prev = rect(s, `stage-${c - 1}`);
      const bar = rect(s, `stage-${c}`);
      const drop = rect(s, `drop-${c}`);
      // Flush split: the gray segment starts exactly where the colored one ends.
      expect(drop.y).toBeCloseTo(bar.y + bar.h, 5);
      expect(drop.x).toBeCloseTo(bar.x, 5);
      expect(drop.w).toBeCloseTo(bar.w, 5);
      // Block span identical to the previous column's continuing segment:
      // same top, same bottom.
      expect(bar.y).toBeCloseTo(prev.y, 5);
      expect(drop.y + drop.h).toBeCloseTo(prev.y + prev.h, 5);
    }
    // A thin remainder keeps its exact proportional height — the label moves
    // OUTSIDE the block instead of inflating the segment.
    const tiny = buildChart({
      ...cfg,
      data: { categories: ["A", "B"], series: [{ name: "V", values: [1000, 995] }] },
    });
    const prev = tiny.nodes.find((n) => n.name === "stage-0") as RectNode;
    const bar = tiny.nodes.find((n) => n.name === "stage-1") as RectNode;
    const drop = tiny.nodes.find((n) => n.name === "drop-1") as RectNode;
    expect(drop.h).toBeCloseTo(prev.h * (5 / 1000), 5);
    expect(drop.y + drop.h).toBeCloseTo(prev.y + prev.h, 5);
    const label = tiny.nodes.find((n) => n.name === "drop-label-1") as TextNode;
    expect(label.y).toBeGreaterThanOrEqual(drop.y + drop.h); // outside, below the block
    void bar;
  });

  it("hangs a labeled remainder box at each split", () => {
    const drop1 = rect(s, "drop-1");
    const bar1 = rect(s, "stage-1");
    expect(drop1.y).toBeGreaterThan(bar1.y); // below the bar's top, at the split
    expect(drop1.h / rect(s, "stage-0").h).toBeCloseTo(370 / 4986, 2);
    // Thin segment + long caption: numbers inside, caption just below.
    expect(text(s, "drop-value-1").text).toBe("370 (7.4%)");
    expect(text(s, "drop-label-1").text).toBe("Dropped contacts");
    expect(text(s, "drop-label-1").y).toBeGreaterThanOrEqual(drop1.y + drop1.h);
    // Taller segments carry caption + numbers inside.
    expect(text(s, "drop-label-2").text).toBe("Without a case");
    expect(text(s, "drop-value-2").text).toContain("1,211");
    expect(text(s, "drop-label-2").y).toBeLessThan(rect(s, "drop-2").y + rect(s, "drop-2").h);
    // No remainder before the first stage.
    expect(s.nodes.some((n) => n.name === "drop-0")).toBe(false);
  });

  it("spans group header bands over consecutive same-group stages", () => {
    const g0 = rect(s, "group-0");
    const g2 = rect(s, "group-2");
    expect(text(s, "group-label-0").text).toBe("Contacts");
    expect(text(s, "group-label-2").text).toBe("Incidents");
    // "Contacts" spans stages 0–1: wider than one bar, ends before group 2 starts.
    expect(g0.w).toBeGreaterThan(rect(s, "stage-0").w);
    expect(g0.x + g0.w).toBeLessThanOrEqual(g2.x + 1);
  });

  it("defaults the drop caption, skips growth stages, and survives plain categories", () => {
    const plain = buildChart({
      ...cfg,
      data: { categories: ["A", "B", "C"], series: [{ name: "V", values: [100, 60, 80] }] },
    });
    expect((plain.nodes.find((n) => n.name === "drop-label-1") as TextNode).text).toBe("Other: 40 (40.0%)");
    // B→C grows, so there is nothing dropped to draw.
    expect(plain.nodes.some((n) => n.name === "drop-2")).toBe(false);
    // No group parts → no header band.
    expect(plain.nodes.some((n) => n.name?.startsWith("group-"))).toBe(false);
  });

  it("renders the sample and respects the footnote reservation", () => {
    const sample = buildChart(sampleConfig("cascade"));
    expect(sample.nodes.some((n) => n.name === "footnote")).toBe(true);
    const bar = sample.nodes.find((n) => n.name === "stage-0") as RectNode;
    const fn = sample.nodes.find((n) => n.name === "footnote") as TextNode;
    expect(bar.y + bar.h).toBeLessThan(fn.y);
  });
});

describe("group headers are not drawn over the bars they name", () => {
  /**
   * The plot reserves `groupH` above itself for the group band, but `fitPlot`
   * grows the plot UP from the bottom edge it was given — deliberately, because
   * that edge is the baseline and moving it changes what the chart claims. On a
   * frame too short to pay for its chrome the floored plot rises back through
   * the very band it reserved: at 300x60 the band occupied y 22-37 and the
   * blocks' captions landed at 29.5-32, inside it.
   *
   * Not in `frame-fit`'s overlap sweep because that gate stops below 300x60 —
   * see the frame list there for why that frame is still outstanding.
   */
  const headerBand = (w: number, h: number) => {
    const nodes = buildChart({ ...sampleConfig("cascade"), width: w, height: h } as ChartConfig).nodes;
    return {
      band: nodes.find((n): n is RectNode => n.kind === "rect" && /^group-\d+$/.test(String(n.name))),
      drops: nodes.filter((n): n is TextNode => n.kind === "text" && /^drop-label-/.test(String(n.name))),
    };
  };

  it("drops the headers when the plot has overrun their band", () => {
    const { band, drops } = headerBand(300, 60);
    expect(drops.length, "no drop labels drawn — the test would prove nothing").toBeGreaterThan(0);
    // Either the band is gone, or nothing is drawn inside it. On this frame it
    // is the first: the chart keeps its bars and loses the headers.
    if (band) for (const d of drops) expect(d.y, "a drop label inside the group band").toBeGreaterThan(band.y + band.h);
    else expect(band).toBeUndefined();
  });

  it("still draws them on a frame that can pay for them", () => {
    // The negative control: this must not become "drop the headers always".
    const { band } = headerBand(480, 300);
    expect(band, "the group band vanished on a comfortable frame").toBeTruthy();
  });
});

describe("a group's name on two lines", () => {
  const header = (name: string) => {
    const { nodes } = buildChart({ ...cfg, data: { ...cfg.data, categories: ["All", `Answered | Lost | ${name}`] } });
    const box = (n: string) => nodes.find((x): x is RectNode => x.kind === "rect" && x.name === n)!;
    return { band: box("group-1"), stage: box("stage-1") };
  };
  it("has a band as high as both, over the bars", () => {
    const [one, two] = [header("Contacts"), header("Contacts\nsecond line")];
    expect(one.band.h).toBeCloseTo(15);
    expect(two.band.h).toBeCloseTo(15 + 10 * 1.2);
    expect(two.stage.y).toBeGreaterThanOrEqual(two.band.y + two.band.h);
  });
});

describe("a stage's number", () => {
  it.each([
    [960, 540],
    [480, 300],
  ])("is printed at %ix%i in a last bar of a line's height", (width, height) => {
    const { nodes } = buildChart({
      kind: "cascade",
      width,
      height,
      data: {
        categories: ["Visitors", "Signed up | Left before signup", "Activated | Never activated", "Paying | Churned"],
        series: [{ name: "Users", values: [10000, 3500, 1800, 600] }],
      },
    } as ChartConfig);
    const said = nodes.filter((n): n is TextNode => n.kind === "text" && /^stage-label-3-/.test(n.name ?? ""));
    const bar = nodes.find((n): n is RectNode => n.kind === "rect" && n.name === "stage-3")!;
    expect(said.map((n) => n.text).join(" ")).toMatch(/^Paying 600/);
    for (const n of said) expect(n.h).toBeLessThanOrEqual(bar.h);
  });

  it("is printed in every stage with room for a line, on a small chart too", () => {
    const values = [10000, 3500, 1800, 600];
    const { nodes } = buildChart({
      kind: "cascade",
      width: 320,
      height: 200,
      title: "Funnel",
      data: { categories: ["Visitors", "Signed up", "Activated", "Paying"], series: [{ name: "Users", values }] },
    } as ChartConfig);
    values.forEach((v, c) => {
      const bar = nodes.find((n): n is RectNode => n.kind === "rect" && n.name === `stage-${c}`)!;
      const said = nodes.filter((n): n is TextNode => n.kind === "text" && !!n.name?.startsWith(`stage-label-${c}-`));
      if (bar.h >= 16) expect(said.map((n) => n.text).join(" "), `stage ${c}`).toContain(v.toLocaleString("en-US"));
    });
  });
});

it("a very large font over thousands of stages is fitted without trying every size", () => {
  const n = 4096;
  const values = Array.from({ length: n }, (_, i) => n - i);
  const categories = values.map((v) => `Stage of the long decomposition number ${v}`);
  const best = (fontSize: number) => {
    const once = () => {
      const started = performance.now();
      buildChart({
        kind: "cascade",
        width: 960,
        height: 540,
        style: { fontSize },
        data: { categories, series: [{ name: "S", values }] },
      } as unknown as ChartConfig);
      return performance.now() - started;
    };
    return Math.min(once(), once());
  };
  expect(best(400)).toBeLessThan(3 * best(12) + 100);
});
