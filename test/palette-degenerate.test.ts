import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { CHART_KINDS, sampleConfig } from "../src/core/samples";
import { PALETTE, paletteColor, seriesColor } from "../src/core/style";
import type { SceneNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

/**
 * `style.palette` arrives from a pane import, the JSON box, a shape tag and the
 * skill's caller. An empty list (or one holding no usable colour) used to reach
 * the layouts that index `palette[i % palette.length]` directly - NaN, so
 * `fill: undefined` - in funnel, cascade, waffle, pie, doughnut, treemap,
 * sunburst, waterfall and the pie gauge. The repair belongs at the chokepoint.
 */
const PAINT_KEYS = ["fill", "stroke", "color"] as const;
const paintProblems = (nodes: SceneNode[]): string[] =>
  nodes.flatMap((n) =>
    PAINT_KEYS.filter((k) => k in n).flatMap((k) => {
      const v = (n as unknown as Record<string, unknown>)[k];
      return typeof v === "string" && v.trim() !== "" && !/undefined|NaN/.test(v)
        ? []
        : [`${n.name ?? n.kind}.${k}=${String(v)}`];
    }),
  );

describe("a palette with no usable colour paints like the default one", () => {
  const BAD: Record<string, string[]> = { empty: [], "empty string": [""], "not a colour": ["notacolor"] };
  for (const [label, palette] of Object.entries(BAD)) {
    for (const { kind } of CHART_KINDS) {
      it(`${kind}: palette ${label}`, () => {
        const cfg = sampleConfig(kind);
        const bad = buildChart({ ...cfg, style: { ...(cfg.style ?? {}), palette } } as ChartConfig);
        const plain = buildChart({ ...cfg, style: { ...(cfg.style ?? {}), palette: undefined } } as ChartConfig);
        // Measured against the default palette: an explicit `stroke: undefined` (no
        // outline) is how some kinds say "none" and is not what this pins.
        expect(paintProblems(bad.nodes)).toEqual(paintProblems(plain.nodes));
        expect(paintProblems(bad.nodes).filter((p) => p.endsWith(".fill=undefined"))).toEqual([]);
        expect(JSON.stringify(bad.nodes)).not.toContain("notacolor");
        expect(bad.nodes).toEqual(plain.nodes);
      });
    }
  }

  it("keeps the good entries of a part-bad palette where they were", () => {
    const cfg = sampleConfig("stacked");
    const { nodes } = buildChart({ ...cfg, style: { palette: ["#112233", "notacolor"] } } as ChartConfig);
    const fills = new Set(nodes.filter((n) => n.name?.startsWith("seg-")).map((n) => (n as { fill: string }).fill));
    expect(fills.has("#112233")).toBe(true);
    expect(fills.has(PALETTE[1])).toBe(true);
    expect(fills.has("notacolor")).toBe(false);
  });
});

describe("the palette helpers never answer undefined, whoever calls them", () => {
  it("seriesColor / paletteColor on an empty palette", () => {
    const style = { palette: [] } as unknown as Parameters<typeof seriesColor>[0];
    for (const i of [0, 1, 7, -1]) {
      expect(typeof seriesColor(style, i)).toBe("string");
      expect(typeof paletteColor([], i)).toBe("string");
    }
  });
});
