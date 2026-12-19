import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { contrastRatio } from "../src/core/color";
import type { RectNode, TextNode } from "../src/core/scene";

// A band's default fill was the light-canvas literal #f2f1ec whatever the canvas:
// on a dark chart (#101418) a total drawn on it was 1.01:1 and the band's own
// name 1.92:1. Scatter already used `zoneFill`; every other kind now does too.
const DARK = { background: "#101418", text: "#f0f0f0", mutedText: "#b0b0b0" };
const cfg = (kind: string, w: number, h: number, style: object | undefined, label = "Zone") =>
  ({
    ...sampleConfig(kind as never),
    width: w,
    height: h,
    style,
    decorations: { totals: true, bands: [{ axis: "y", from: 0, to: 1000, label }] },
  }) as never;

describe("a band on a dark canvas", () => {
  it("is tinted for the canvas and keeps its labels readable (sweep)", () => {
    const bad: string[] = [];
    for (const kind of ["clustered", "stacked", "column"])
      for (const [w, h] of [
        [480, 300],
        [640, 360],
        [400, 260],
      ]) {
        const nodes = buildChart(cfg(kind, w, h, DARK)).nodes;
        const band = nodes.find((n) => n.name === "band-0") as RectNode;
        for (const t of nodes.filter((n) => /^(total|band-label)/.test(n.name ?? "")) as TextNode[]) {
          const r = contrastRatio(t.color as string, band.fill as string);
          if (r < 2.7) bad.push(`${kind} ${w}x${h} ${t.name} ${r.toFixed(2)}`);
        }
      }
    expect(bad).toEqual([]);
  });

  it("leaves the light canvas literal alone", () => {
    const band = buildChart(cfg("clustered", 480, 300, undefined)).nodes.find((n) => n.name === "band-0") as RectNode;
    expect(band.fill).toBe("#f2f1ec");
  });

  it("keeps an author's band colour", () => {
    const c = cfg("clustered", 480, 300, DARK) as { decorations: { bands: { color?: string }[] } };
    c.decorations.bands[0].color = "#334455";
    expect((buildChart(c as never).nodes.find((n) => n.name === "band-0") as RectNode).fill).toBe("#334455");
  });
});
