import { describe, expect, it } from "vitest";
import { buildChart, DEFAULT_SIZE } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { textWidth, type RectNode, type SceneNode, type TextNode } from "../src/core/scene";
import { MIN_LABEL_FS } from "../src/core/layout/frame";

/** §3 treemap: squarified rect packing (area ∝ value), with 2-level grouping. */

describe("treemap (flat)", () => {
  const cfg: ChartConfig = {
    kind: "treemap",
    ...DEFAULT_SIZE,
    data: { categories: ["A", "B", "C", "D"], series: [{ name: "V", values: [100, 50, 30, 20] }] },
    decorations: { segmentLabels: true },
  };
  const s = buildChart(cfg);
  const tile = (i: number) => s.nodes.find((n): n is RectNode => n.kind === "rect" && n.name === `tile-${i}`)!;

  it("draws one tile per category with area proportional to value", () => {
    [0, 1, 2, 3].forEach((i) => expect(tile(i)).toBeTruthy());
    const area = (i: number) => tile(i).w * tile(i).h;
    // A (100) roughly double B (50), and > C (30) > D (20).
    expect(area(0)).toBeGreaterThan(area(1));
    expect(area(1)).toBeGreaterThan(area(2));
    expect(area(2)).toBeGreaterThan(area(3));
    expect(area(0) / area(1)).toBeCloseTo(2, 0);
  });

  it("tiles pack without large gaps (cover most of the plot)", () => {
    const totalArea = [0, 1, 2, 3].reduce((a, i) => a + tile(i).w * tile(i).h, 0);
    const plot = DEFAULT_SIZE.width * DEFAULT_SIZE.height;
    expect(totalArea).toBeGreaterThan(plot * 0.6); // fills the bulk of the canvas
  });

  it("aspect ratios stay reasonable (squarified, not slivers)", () => {
    [0, 1, 2, 3].forEach((i) => {
      const t = tile(i);
      const ar = Math.max(t.w / t.h, t.h / t.w);
      expect(ar).toBeLessThan(6);
    });
  });
});

describe("treemap (two-level)", () => {
  const cfg: ChartConfig = {
    kind: "treemap",
    ...DEFAULT_SIZE,
    data: {
      categories: ["G1 | A", "G1 | B", "G2 | C", "G2 | D"],
      series: [{ name: "V", values: [40, 20, 30, 10] }],
    },
    decorations: { segmentLabels: true },
  };
  const s = buildChart(cfg);

  it("nests items inside group cells", () => {
    // Group boxes + headers exist.
    expect(s.nodes.some((n) => n.name === "group-0")).toBe(true);
    expect(s.nodes.some((n) => n.name === "group-label-0")).toBe(true);
    // Each item is a tile inside its group.
    [0, 1, 2, 3].forEach((i) => expect(s.nodes.some((n) => n.name === `tile-${i}`)).toBe(true));
    // G1 (total 60) cell is larger than G2 (total 40).
    const g0 = s.nodes.find((n): n is RectNode => n.name === "group-0")!;
    const g1 = s.nodes.find((n): n is RectNode => n.name === "group-1")!;
    expect(g0.w * g0.h).toBeGreaterThan(g1.w * g1.h);
    // Items sit within their group's bounds.
    const a = s.nodes.find((n): n is RectNode => n.name === "tile-0")!;
    expect(a.x).toBeGreaterThanOrEqual(g0.x - 1);
    expect(a.x + a.w).toBeLessThanOrEqual(g0.x + g0.w + 1);
  });
});

describe("treemap (two-level edge cases)", () => {
  // Ungrouped labels mixed in with grouped ones fall into an unnamed "" group,
  // and a zero-value member squarifies to nothing — the grouped path's guards
  // (groupOf/labelOf's no-"|" branch, the skipped-tile branch) that a clean
  // all-grouped fixture never reaches.
  const cfg: ChartConfig = {
    kind: "treemap",
    ...DEFAULT_SIZE,
    data: {
      categories: ["North | Apples", "North | Pears", "loose", "South | Figs", "South | Zero"],
      series: [{ name: "V", values: [80, 40, 25, 30, 0] }],
    },
    decorations: { segmentLabels: true },
  };
  const s = buildChart(cfg);

  it("renders a group for the loose (ungrouped) label alongside the named groups", () => {
    // Three groups: "North", "" (loose), "South" — each gets a box.
    expect(s.nodes.some((n) => n.name === "group-0")).toBe(true);
    expect(s.nodes.some((n) => n.name === "group-1")).toBe(true);
    expect(s.nodes.some((n) => n.name === "group-2")).toBe(true);
  });

  it("draws a tile for every non-zero member and skips the zero-value one", () => {
    // The four non-zero members each get a tile; the zero member (index 4) has
    // no area, so squarify hands it no rect and no tile is drawn.
    [0, 1, 2, 3].forEach((i) => expect(s.nodes.some((n) => n.name === `tile-${i}`)).toBe(true));
    expect(s.nodes.some((n) => n.name === "tile-4")).toBe(false);
  });

  it("never throws and produces only finite geometry", () => {
    for (const n of s.nodes) {
      if (n.kind === "rect") {
        expect(Number.isFinite(n.w)).toBe(true);
        expect(Number.isFinite(n.h)).toBe(true);
        expect(n.w).toBeGreaterThanOrEqual(0);
        expect(n.h).toBeGreaterThanOrEqual(0);
      }
    }
  });
});

describe("treemap (group headers fit their group's width)", () => {
  // The header was gated on HEIGHT only (`headed = gr.h >= headerH + 2`) and then
  // drawn bold at `fs * 0.9` in a box `gr.w - 6` wide with no width check at all.
  // Squarify gives a small group a tall, narrow cell, so its name ran out of it:
  // at 480x300 below, LATAM (3 of 523) is a column 4.1pt wide, and "LATAM" — 26.1pt
  // of bold ink in a box -0.9pt wide — was printed across the next group's
  // "Americas" header, 190.9pt² of shared ink. The tile labels in the same file
  // were width-checked; the hairline-HEIGHT case was fixed, the hairline-WIDTH one
  // was not. Now the header shrinks to fit, down to MIN_LABEL_FS, and a group too
  // narrow even for that has no header and is tiled over its whole cell, as a
  // hairline-height group already is.
  const regions = (width: number, height: number): ChartConfig => ({
    kind: "treemap",
    width,
    height,
    data: {
      categories: [
        "EMEA | Cloud",
        "EMEA | Licenses",
        "APAC | Cloud",
        "APAC | Services",
        "LATAM | Cloud",
        "Americas | Cloud",
        "Americas | Services",
      ],
      series: [{ name: "Revenue", values: [120, 80, 90, 60, 3, 100, 70] }],
    },
    decorations: { segmentLabels: true },
  });
  // At a 14pt chart font the "Americas" cell is 60.8pt wide and its 12.6pt header
  // is 58.5pt of ink in a 54.8pt box, over the border into "Nordics". A size or
  // two down it fits.
  const bigFont: ChartConfig = {
    kind: "treemap",
    width: 480,
    height: 300,
    style: { fontSize: 14 },
    data: {
      categories: ["EMEA | Cloud", "EMEA | Licenses", "APAC | Cloud", "Americas | Cloud", "Nordics | Cloud"],
      series: [{ name: "Revenue", values: [200, 120, 100, 20, 30] }],
    },
    decorations: { segmentLabels: true },
  } as ChartConfig;

  /** The ink a label puts on the slide (as the frame-fit sweep measures it), not its box. */
  const ink = (t: TextNode) => {
    const w = textWidth(t.text, t.fontSize, t.bold);
    const x = t.align === "right" ? t.x + t.w - w : t.align === "center" ? t.x + (t.w - w) / 2 : t.x;
    const base =
      t.valign === "top"
        ? t.y + t.fontSize
        : t.valign === "bottom"
          ? t.y + t.h - t.fontSize * 0.25
          : t.y + t.h / 2 + t.fontSize * 0.36;
    return { x0: x, y0: base - t.fontSize * 0.8, x1: x + w, y1: base + t.fontSize * 0.21 };
  };
  const shared = (a: TextNode, b: TextNode) => {
    const p = ink(a);
    const q = ink(b);
    const w = Math.min(p.x1, q.x1) - Math.max(p.x0, q.x0);
    const h = Math.min(p.y1, q.y1) - Math.max(p.y0, q.y0);
    return w > 0 && h > 0 ? w * h : 0;
  };
  const texts = (nodes: SceneNode[]) => nodes.filter((n): n is TextNode => n.kind === "text" && !!n.text.trim());
  const headers = (nodes: SceneNode[]) => texts(nodes).filter((t) => /^group-label-\d+$/.test(t.name ?? ""));
  const rect = (nodes: SceneNode[], name: string) =>
    nodes.find((n): n is RectNode => n.kind === "rect" && n.name === name);

  it.each([
    [480, 300],
    [320, 200],
  ])("prints no group header across another label at %ix%i", (w, h) => {
    const ts = texts(buildChart(regions(w, h)).nodes);
    const bad: string[] = [];
    for (let i = 0; i < ts.length; i++)
      for (let j = i + 1; j < ts.length; j++) {
        if (!/^group-label-/.test(ts[i].name ?? "") && !/^group-label-/.test(ts[j].name ?? "")) continue;
        const a = shared(ts[i], ts[j]);
        if (a > 1) bad.push(`${ts[i].name}=${ts[i].text} / ${ts[j].name}=${ts[j].text} (${a.toFixed(1)}pt²)`);
      }
    expect(bad, "a group header is printed across another label").toEqual([]);
  });

  it("never draws a header wider than its box, or in a box of no width", () => {
    const bad = [regions(480, 300), regions(320, 200), bigFont].flatMap((cfg) =>
      headers(buildChart(cfg).nodes)
        .filter((t) => t.w <= 0 || textWidth(t.text, t.fontSize, t.bold) > t.w)
        .map(
          (t) =>
            `${cfg.width}x${cfg.height} ${t.name}="${t.text}": ` +
            `${textWidth(t.text, t.fontSize, t.bold).toFixed(1)}pt of ink in a ${t.w.toFixed(1)}pt box`,
        ),
    );
    expect(bad).toEqual([]);
  });

  it("a group too narrow for its header at any readable size is tiled over its whole cell", () => {
    const nodes = buildChart(regions(480, 300)).nodes;
    expect(headers(nodes).map((t) => t.text)).not.toContain("LATAM");
    // No empty header band left at the top of the cell: its tile starts under the
    // border, as a hairline-height group's does.
    const group = rect(nodes, "group-2")!;
    expect(rect(nodes, "tile-4")!.y).toBe(group.y + 1);
  });

  it("a header that is only a little too wide is shrunk to fit, not dropped", () => {
    const t = headers(buildChart(bigFont).nodes).find((h) => h.text === "Americas");
    expect(t, "the Americas header is kept").toBeTruthy();
    expect(t!.fontSize).toBeLessThan(14 * 0.9);
    expect(t!.fontSize).toBeGreaterThanOrEqual(MIN_LABEL_FS);
    expect(textWidth(t!.text, t!.fontSize, true)).toBeLessThanOrEqual(t!.w);
  });

  it("control: headers that fit are drawn exactly as before", () => {
    const nodes = buildChart(regions(480, 300)).nodes;
    const hs = headers(nodes).filter((t) => ["EMEA", "APAC", "Americas"].includes(t.text));
    expect(hs.map((t) => t.text)).toEqual(["EMEA", "APAC", "Americas"]);
    for (const t of hs) {
      // The outline is drawn 1pt short of the cell, so the header box is that less 5.
      const g = rect(nodes, `group-${t.name!.slice("group-label-".length)}`)!;
      expect([t.fontSize, t.x, t.y, t.h]).toEqual([9, g.x + 3, g.y + 1, 15]);
      expect(t.w).toBeCloseTo(g.w - 5, 9);
    }
  });
});

describe("treemap (tile labels fit their tiles)", () => {
  // A tile's name was gated on its REGULAR width against `r.w - 4` and then drawn
  // BOLD in a box `r.w - 6` wide. Bold runs 0.58em to regular's 0.54, so a name
  // that passed the gate by a hair was drawn up to 2pt plus 7% of its own width
  // past its box, and the tiles are packed edge to edge: at 320x200 and a 14pt
  // chart font, "Enterprise software" was 131.1pt of bold ink in a 122.6pt box,
  // printed 5.6pt into the "Consumer devices" tile beside it. Neither renderer
  // clips a text box, so that ink lands on the neighbour.
  const sales = (width: number, height: number, fontSize: number): ChartConfig =>
    ({
      kind: "treemap",
      width,
      height,
      style: { fontSize },
      data: {
        categories: [
          "Enterprise software",
          "Consumer devices",
          "Cloud services",
          "Professional services",
          "Hardware maintenance",
          "Licensing",
          "Training",
          "Other",
        ],
        series: [{ name: "Revenue", values: [400, 220, 160, 90, 60, 30, 15, 8] }],
      },
      decorations: { segmentLabels: true },
    }) as ChartConfig;
  const labels = (nodes: SceneNode[]) =>
    nodes.filter((n): n is TextNode => n.kind === "text" && /^tile-\d+-label$/.test(n.name ?? ""));
  const frames: [number, number, number][] = [
    [320, 200, 14],
    [240, 160, 10],
    [320, 200, 8],
    [480, 300, 12],
  ];

  it.each(frames)("draws no tile label wider than the box it is drawn in at %ix%i, %ipt", (w, h, f) => {
    const drawn = labels(buildChart(sales(w, h, f)).nodes);
    expect(drawn.length, "set-up: the chart draws tile labels at all").toBeGreaterThan(0);
    const bad = drawn
      .filter((t) => textWidth(t.text, t.fontSize, t.bold) > t.w)
      .map(
        (t) => `${t.name}="${t.text}": ${textWidth(t.text, t.fontSize, t.bold).toFixed(1)}pt in ${t.w.toFixed(1)}pt`,
      );
    expect(bad, "a tile label is drawn wider than its box").toEqual([]);
  });

  it("a label that is only a little too wide is shrunk to fit, not dropped", () => {
    // Every tile that carried a name still carries it: which tiles are named is
    // not what was wrong, the size the name was drawn at was.
    const all = labels(buildChart(sales(320, 200, 14)).nodes);
    // The next two tiles are named as well, whole at a smaller size or cut.
    for (const t of all.slice(2)) expect(textWidth(t.text, t.fontSize, true)).toBeLessThanOrEqual(t.w);
    const drawn = all.slice(0, 2);
    expect(
      drawn.map((t) => t.text),
      "both overrunning names are still drawn",
    ).toEqual(["Enterprise software", "Consumer devices"]);
    for (const t of drawn) {
      expect(t.fontSize, `${t.text} is drawn smaller than 14 * 0.85`).toBeLessThan(14 * 0.85);
      expect(t.fontSize).toBeGreaterThanOrEqual(MIN_LABEL_FS);
    }
  });

  it("control: a label that fits is drawn exactly as before", () => {
    const nodes = buildChart(sales(480, 300, 12)).nodes;
    const t = labels(nodes).find((l) => l.text === "Cloud services");
    expect(t, "set-up: the Cloud services label is drawn").toBeTruthy();
    const tile = nodes.find((n): n is RectNode => n.kind === "rect" && n.name === "tile-2")!;
    expect([t!.fontSize, t!.bold, t!.x, t!.y, t!.h]).toEqual([12 * 0.85, true, tile.x + 3, tile.y + 2, 12 * 1.3]);
    expect(t!.w).toBeCloseTo(tile.w - 5, 9);
  });
});

describe("treemap (tile values fit their tiles)", () => {
  // The value under a tile's name was never measured at all: it was drawn at
  // `fs * 0.8` in the same `r.w - 6` box whenever the tile was tall enough for a
  // second line, however long the number. A one-letter name gets a tile as narrow
  // as that letter, and the number under it does not: at 320x200 and a 14pt chart
  // font "120,000,000" was 66.5pt of ink in a 30.9pt box, printed 32.6pt across the
  // tile beside it. Where the tile sat at the chart's right edge the frame clip cut
  // the number instead, and "120,000,0…" reads as a different one.
  const sales = (width: number, height: number, fontSize: number): ChartConfig =>
    ({
      kind: "treemap",
      width,
      height,
      style: { fontSize },
      data: {
        categories: ["A", "B", "C", "D", "E", "F", "G", "H", "I", "J"],
        series: [
          {
            name: "Revenue",
            values: [1234567, 900000, 700000, 400000, 250000, 120000, 80000, 30000, 12000, 5000].map((v) => v * 1000),
          },
        ],
      },
      decorations: { segmentLabels: true },
    }) as ChartConfig;
  const named = (nodes: SceneNode[], suffix: string) =>
    nodes.filter((n): n is TextNode => n.kind === "text" && new RegExp(`^tile-\\d+-${suffix}$`).test(n.name ?? ""));
  const frames: [number, number, number][] = [
    [320, 200, 14],
    [240, 160, 12],
    [480, 300, 18],
    [160, 120, 10],
  ];

  it.each(frames)("draws no tile value wider than the box it is drawn in at %ix%i, %ipt", (w, h, f) => {
    const drawn = named(buildChart(sales(w, h, f)).nodes, "value");
    expect(drawn.length, "set-up: the chart draws tile values at all").toBeGreaterThan(0);
    const bad = drawn
      .filter((t) => textWidth(t.text, t.fontSize, t.bold) > t.w)
      .map(
        (t) => `${t.name}="${t.text}": ${textWidth(t.text, t.fontSize, t.bold).toFixed(1)}pt in ${t.w.toFixed(1)}pt`,
      );
    expect(bad, "a tile value is drawn wider than its box").toEqual([]);
  });

  it("a value too long for its tile is shrunk on its own, and its name is left as it was", () => {
    const nodes = buildChart(sales(320, 200, 14)).nodes;
    const label = named(nodes, "label").find((t) => t.name === "tile-5-label");
    expect(label?.text, "set-up: tile F is named").toBe("F");
    expect(label!.fontSize).toBe(14 * 0.85);
    const value = named(nodes, "value").find((t) => t.name === "tile-5-value");
    expect(value?.text, "the number is printed whole, not cut").toBe("120,000,000");
    expect(value!.fontSize, "the number is shrunk").toBeLessThan(14 * 0.8);
    expect(value!.fontSize).toBeGreaterThanOrEqual(MIN_LABEL_FS);
  });

  it("a value that cannot fit at any readable size is dropped, and its name kept", () => {
    const nodes = buildChart(sales(240, 160, 12)).nodes;
    expect(
      named(nodes, "label").some((t) => t.name === "tile-5-label"),
      "set-up: tile F is named",
    ).toBe(true);
    const value = named(nodes, "value").find((t) => t.name === "tile-5-value");
    expect(value, `"${value?.text}" at ${value?.fontSize}pt in ${value?.w.toFixed(1)}pt`).toBeUndefined();
  });

  it("control: a value that fits is drawn exactly as before", () => {
    const nodes = buildChart(sales(480, 300, 18)).nodes;
    const v = named(nodes, "value").find((t) => t.name === "tile-1-value");
    expect(v?.text, "set-up: tile B's value is drawn").toBe("900,000,000");
    const tile = nodes.find((n): n is RectNode => n.kind === "rect" && n.name === "tile-1")!;
    expect([v!.fontSize, v!.bold, v!.x, v!.y, v!.h]).toEqual([
      18 * 0.8,
      undefined,
      tile.x + 3,
      tile.y + 18 * 1.4,
      18 * 1.3,
    ]);
    expect(v!.w).toBeCloseTo(tile.w - 5, 9);
  });
});
