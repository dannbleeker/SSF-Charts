import { describe, expect, it } from "vitest";
import { DEFAULT_SIZE, buildChart } from "../src/core/chart";
import type { EllipseNode, PolygonNode, RectNode, SceneNode } from "../src/core/scene";
import type { ChartConfig, Series } from "../src/core/types";

/** Radar — per-spoke scales, min–max bands, vertex markers, stacked, legend wrap. */

/**
 * Distribution-family bug hunt: radar / butterfly / candlestick / violin /
 * funnel / waterfall / column legend. Each guard pins the exact wrong output the
 * hunt observed, so the fix cannot silently regress.
 */
const W = 480;

const H = 300;

const regionSeries = (n: number): Series[] =>
  REGIONS.slice(0, n).map((name, i) => ({ name, values: [1 + i, 2 + i, 3 + i] }));

/** Nodes that carry an x/w box and stick out past the right edge of the canvas. */
const offRight = (nodes: SceneNode[], namePrefix: string, width = W) =>
  nodes.filter((n) => {
    const b = n as Partial<RectNode>;
    return n.name?.startsWith(namePrefix) && b.x != null && b.x + (b.w ?? 0) > width;
  });

const REGIONS = ["Northern Europe", "Southern Europe", "North America", "Asia Pacific", "Latin America", "Middle East"];

describe("radar min–max band (peer range + us)", () => {
  const cfg: ChartConfig = {
    kind: "radar",
    ...DEFAULT_SIZE,
    scale: { min: 0, max: 5 },
    data: {
      categories: ["A", "B", "C", "D"],
      series: [
        { name: "Peer 1", values: [3, 2, 4, 3] },
        { name: "Peer 2", values: [2, 3, 3, 4] },
        { name: "Us", values: [4, 4, 2, 5] },
      ],
    },
    decorations: { seriesLabels: true, radarBand: true },
  };

  it("shades the peer envelope and draws only the last series", () => {
    const s = buildChart(cfg);
    expect(s.nodes.some((n) => n.name?.startsWith("band-"))).toBe(true);
    expect(s.nodes.some((n) => n.name === "band-max")).toBe(true);
    expect(s.nodes.some((n) => n.name === "band-min")).toBe(true);
    // Only "us" (index 2) is drawn as a series polygon; peers are the band.
    expect(s.nodes.some((n) => n.name === "series-2")).toBe(true);
    expect(s.nodes.some((n) => n.name === "series-0")).toBe(false);
    expect(s.nodes.some((n) => n.name === "series-1")).toBe(false);
    // Legend collapses to "Peer range" + us.
    expect(s.nodes.some((n) => n.name === "legend-band")).toBe(true);
    expect(s.nodes.some((n) => n.name === "legend-us")).toBe(true);
  });

  it("draws one band quad per spoke plus min/max envelopes", () => {
    const s = buildChart(cfg);
    const quads = s.nodes.filter((n): n is PolygonNode => n.kind === "polygon" && /^band-\d+$/.test(n.name ?? ""));
    expect(quads).toHaveLength(4); // one per category/spoke
    expect(quads.every((q) => q.points.length === 4)).toBe(true);
    const max = s.nodes.find((n): n is PolygonNode => n.name === "band-max")!;
    const min = s.nodes.find((n): n is PolygonNode => n.name === "band-min")!;
    // Envelopes trace every spoke; max further from centre → larger bounding box.
    const bbox = (p: PolygonNode) => {
      const xs = p.points.map((q) => q.x);
      const ys = p.points.map((q) => q.y);
      return (Math.max(...xs) - Math.min(...xs)) * (Math.max(...ys) - Math.min(...ys));
    };
    expect(max.points).toHaveLength(4);
    expect(bbox(max)).toBeGreaterThan(bbox(min));
  });

  it("without radarBand, all series draw and no band appears", () => {
    const s = buildChart({ ...cfg, decorations: { seriesLabels: true } });
    expect(s.nodes.some((n) => n.name === "series-0")).toBe(true);
    expect(s.nodes.some((n) => n.name?.startsWith("band-"))).toBe(false);
  });
});

describe("radar per-spoke scales", () => {
  const base: ChartConfig = {
    kind: "radar",
    ...DEFAULT_SIZE,
    data: {
      categories: ["Big unit", "Small unit"],
      series: [{ name: "S", values: [1000, 5] }],
    },
  };

  it("normalises each spoke to its own max (drops numeric ticks)", () => {
    const s = buildChart({ ...base, radar: { perSpoke: true } });
    const poly = s.nodes.find((n): n is PolygonNode => n.kind === "polygon" && n.name === "series-0")!;
    const cx = DEFAULT_SIZE.width / 2;
    // Spoke 0 points straight up (x == centre) despite its 1000 vs the other's 5.
    expect(poly.points[0].x).toBeCloseTo(cx, 1);
    // No numeric tick labels in per-spoke mode.
    expect(s.nodes.some((n) => n.name?.startsWith("tick-"))).toBe(false);
    // Fraction grid rings are still drawn.
    expect(s.nodes.some((n) => n.name === "grid-1")).toBe(true);
  });

  it("default radar keeps a shared scale and numeric ticks", () => {
    const s = buildChart(base);
    expect(s.nodes.some((n) => n.name?.startsWith("tick-"))).toBe(true);
  });

  it("per-spoke makes equal-rank spokes reach the same radius", () => {
    const s = buildChart({
      kind: "radar",
      ...DEFAULT_SIZE,
      radar: { perSpoke: true },
      data: {
        categories: ["A", "B", "C", "D"],
        series: [
          { name: "hi", values: [100, 3, 100, 3] },
          { name: "lo", values: [50, 1.5, 50, 1.5] },
        ],
      },
    });
    const hi = s.nodes.find((n): n is PolygonNode => n.name === "series-0")!;
    const cx = DEFAULT_SIZE.width / 2;
    // "hi" is each spoke's own max, so opposite spokes A(100) and C(100) both
    // reach the rim → symmetric about the centre.
    expect(Math.abs(hi.points[0].x - cx)).toBeCloseTo(Math.abs(hi.points[2].x - cx), 1);
  });
});

describe("radar vertex markers (scene → add-in path)", () => {
  it("emits a filled ellipse marker at every vertex", () => {
    const s = buildChart({
      kind: "radar",
      ...DEFAULT_SIZE,
      data: {
        categories: ["A", "B", "C"],
        series: [{ name: "S", values: [3, 4, 2] }],
      },
    });
    const markers = s.nodes.filter(
      (n): n is EllipseNode => n.kind === "ellipse" && !!n.name?.match(/^marker-\d+-\d+$/),
    );
    // One marker per (series × category); rendered by shape-draw.ts's ellipse
    // case, so they appear in the live add-in as well as SVG/pptx.
    expect(markers).toHaveLength(3);
    expect(markers.every((m) => m.fill && m.fill !== "none")).toBe(true);
  });
});

describe("stacked radar", () => {
  const cfg: ChartConfig = {
    kind: "radar",
    ...DEFAULT_SIZE,
    data: {
      categories: ["P", "Q", "R"],
      series: [
        { name: "A", values: [2, 3, 1] },
        { name: "B", values: [3, 2, 4] },
        { name: "C", values: [1, 1, 2] },
      ],
    },
    radar: { stacked: true },
  };
  const s = buildChart(cfg);

  it("draws one filled band polygon per series", () => {
    for (const si of [0, 1, 2]) {
      expect(s.nodes.some((n): n is PolygonNode => n.kind === "polygon" && n.name === `series-${si}`)).toBe(true);
    }
    // No overlaid single-value markers in stacked mode.
    expect(s.nodes.some((n) => n.name?.startsWith("marker-"))).toBe(false);
  });

  it("scales to the per-spoke sums so the outer band reaches the total", () => {
    // Distance from centre of the outermost band's first-spoke point should
    // exceed that of the innermost band (cumulative stacking).
    const cxu = DEFAULT_SIZE.width / 2;
    const inner = s.nodes.find((n): n is PolygonNode => n.name === "series-0")!;
    const outer = s.nodes.find((n): n is PolygonNode => n.name === "series-2")!;
    const rOf = (p: PolygonNode) => Math.abs(p.points[0].x - cxu) + Math.abs(p.points[0].y);
    expect(rOf(outer)).not.toBe(rOf(inner));
  });
});

describe("radar legends wrap instead of marching off the canvas", () => {
  it("wraps the polygon radar's legend and reserves the extra row", () => {
    const cfg: ChartConfig = {
      kind: "radar",
      width: W,
      height: H,
      data: { categories: ["Speed", "Cost", "Quality"], series: regionSeries(6) },
    };
    const { nodes } = buildChart(cfg);
    // Before: legend-5 ("Middle East") spanned x 476.4 → 552.6.
    expect(offRight(nodes, "legend")).toHaveLength(0);
    const chipRows = new Set(nodes.filter((n) => n.name?.startsWith("legend-chip-")).map((n) => (n as RectNode).y));
    expect(chipRows.size).toBe(2);
  });

  it("wraps the radial-bar (coxcomb) legend too", () => {
    const cfg: ChartConfig = {
      kind: "radar",
      width: W,
      height: H,
      radar: { bars: true },
      data: { categories: ["Speed", "Cost", "Quality"], series: regionSeries(6) },
    };
    expect(offRight(buildChart(cfg).nodes, "legend")).toHaveLength(0);
  });

  it("keeps the band-mode swatch names while wrapping", () => {
    const cfg: ChartConfig = {
      kind: "radar",
      width: W,
      height: H,
      data: { categories: ["Speed", "Cost", "Quality"], series: regionSeries(4) },
      decorations: { radarBand: true },
    };
    const { nodes } = buildChart(cfg);
    expect(nodes.some((n) => n.name === "legend-band")).toBe(true);
    expect(nodes.some((n) => n.name === "legend-us")).toBe(true);
    expect(offRight(nodes, "legend")).toHaveLength(0);
  });
});

describe("radar perSpoke normalises against each spoke's own maximum", () => {
  it("puts a sub-1 spoke maximum on the rim", () => {
    const cfg: ChartConfig = {
      kind: "radar",
      width: W,
      height: H,
      radar: { perSpoke: true },
      // A rate expressed as 0–1 beside counts — the case perSpoke exists for.
      data: { categories: ["Revenue (m)", "Conversion rate", "NPS"], series: [{ name: "Us", values: [3, 0.5, 40] }] },
    };
    const { nodes } = buildChart(cfg);
    const rim = nodes.filter((n) => n.name?.startsWith("grid-")).at(-1) as { points: { x: number; y: number }[] };
    const shape = nodes.find((n) => n.name === "series-0") as { points: { x: number; y: number }[] };
    // Before: the 0.5 spoke normalised against the Math.max(1, …) floor and
    // drew at half the rim radius.
    shape.points.forEach((p, i) => {
      expect(p.x).toBeCloseTo(rim.points[i].x, 6);
      expect(p.y).toBeCloseTo(rim.points[i].y, 6);
    });
  });
});

it("a spoke of its own scale tells -20, -5 and 0 apart", () => {
  const { nodes } = buildChart({
    kind: "radar",
    width: W,
    height: H,
    radar: { perSpoke: true },
    data: {
      categories: ["Growth", "Margin", "NPS"],
      series: [
        { name: "A", values: [-20, 40, 10] },
        { name: "B", values: [-5, 20, 30] },
        { name: "C", values: [0, 30, 20] },
      ],
    },
  });
  const top = [0, 1, 2].map(
    (i) => (nodes.find((n) => n.name === `series-${i}`) as { points: { y: number }[] }).points[0].y,
  );
  expect(top[0] - top[1]).toBeGreaterThan(10);
  expect(top[1] - top[2]).toBeGreaterThan(5);
});

describe("pinned scale keeps the web closed (regression)", () => {
  // Ticks came from the AUTO range while min/max came from cfg.scale, so any
  // tick beyond scale.max was mapped past the outer radius: a grid ring drawn
  // outside the web, with its label off the top of the canvas.
  it.each(["radar", "radial-bar"])("%s draws no ring outside its own radius", (variant) => {
    const s = buildChart({
      kind: variant === "radar" ? "radar" : "radialBar",
      width: 480,
      height: 300,
      scale: { max: 80 },
      data: { categories: ["A", "B", "C", "D", "E"], series: [{ name: "S", values: [70, 60, 80, 40, 50] }] },
    } as unknown as ChartConfig);
    const outer = Math.max(
      0,
      ...(s.nodes as { name?: string; r?: number }[]).filter((n) => n.r != null).map((n) => n.r!),
    );
    const strays = (s.nodes as { name?: string; r?: number; y?: number }[])
      .filter((n) => n.name?.startsWith("grid-") && n.r != null && n.r > outer + 0.5)
      .map((n) => `${n.name}@r=${n.r!.toFixed(1)}`);
    expect(strays, `rings outside the web: ${strays.join(", ")}`).toEqual([]);
    // …and nothing the scale excludes is labelled off the canvas.
    const offCanvas = (s.nodes as { name?: string; y?: number }[])
      .filter((n) => n.name?.startsWith("tick-") && typeof n.y === "number" && (n.y < -0.5 || n.y > 300.5))
      .map((n) => `${n.name}@y=${n.y!.toFixed(1)}`);
    expect(offCanvas, `ticks off canvas: ${offCanvas.join(", ")}`).toEqual([]);
  });
});

it("a stacked radar's bands go all the way round", () => {
  const n = 6;
  const { nodes } = buildChart({
    kind: "radar",
    width: 360,
    height: 300,
    radar: { stacked: true },
    data: {
      categories: Array.from({ length: n }, (_, i) => `C${i}`),
      series: [1, 2].map((v) => ({ name: `S${v}`, values: Array.from({ length: n }, () => v) })),
    },
  });
  const band = nodes.find((x) => x.name === "series-fill-1") ?? nodes.find((x) => x.name === "series-1");
  if (band?.kind !== "polygon") throw new Error("no band");
  // The step between its two loops is not an edge, so the band has no stroke of its own.
  expect(band.stroke).toBeUndefined();
  // Every step of the outer loop, the one from the last spoke to the first included, is an edge of the band.
  const at = (p: { x: number; y: number }) => `${p.x.toFixed(2)},${p.y.toFixed(2)}`;
  const edges = new Set(band.points.map((p, i) => [at(p), at(band.points[(i + 1) % band.points.length])].join(" ")));
  const outer = band.points.slice(0, n).map(at);
  for (let i = 0; i < n; i++) expect(edges.has(`${outer[i]} ${outer[(i + 1) % n]}`), `spoke ${i}`).toBe(true);
});

it("a stacked radar's ring numbers are drawn over its bands, on a plate", () => {
  const cfg: ChartConfig = {
    kind: "radar",
    width: 480,
    height: 320,
    radar: { stacked: true },
    data: {
      categories: ["A", "B", "C", "D", "E"],
      series: [3, 4].map((v) => ({ name: `S${v}`, values: [v, v, v, v, v] })),
    },
  };
  const { nodes } = buildChart(cfg);
  const lastBand = Math.max(...nodes.map((n, i) => (/^series-/.test(n.name ?? "") ? i : -1)));
  const numbers = nodes.flatMap((n, i) => (/^tick-\d/.test(n.name ?? "") ? [i] : []));
  expect(numbers.length).toBeGreaterThan(1);
  for (const i of numbers) expect(i).toBeGreaterThan(lastBand);
  expect(nodes[numbers[0] - 1].name).toMatch(/^tick-plate-/);
});
