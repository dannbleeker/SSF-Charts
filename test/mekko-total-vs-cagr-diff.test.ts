import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { textWidth } from "../src/core/scene";

const ink = (t: any) => {
  const w = textWidth(t.text, t.fontSize, t.bold);
  const x = t.align === "right" ? t.x + t.w - w : t.align === "center" ? t.x + (t.w - w) / 2 : t.x;
  const base =
    t.valign === "top"
      ? t.y + t.fontSize
      : t.valign === "bottom"
        ? t.y + t.h - t.fontSize * 0.25
        : t.y + t.h / 2 + t.fontSize * 0.36;
  return { x0: x, x1: x + w, y0: base - t.fontSize * 0.8, y1: base + t.fontSize * 0.21 };
};
const hit = (a: any, b: any) => a.x0 < b.x1 && b.x0 < a.x1 && a.y0 < b.y1 && b.y0 < a.y1;

const cfg = (decorations: any) =>
  ({
    kind: "mekko",
    width: 300,
    height: 200,
    decorations,
    data: {
      categories: Array.from({ length: 12 }, (_, i) => `C${i + 1}`),
      series: [0, 1, 2].map((k) => ({
        name: `S${k}`,
        values: Array.from({ length: 12 }, (_, i) => 10 + ((i * 7 + k * 3) % 13)),
      })),
    },
  }) as any;

describe("mekko column totals and the CAGR / difference captions", () => {
  for (const [name, dec, cap] of [
    ["cagr", { cagr: { from: 0, to: 11 } }, /^cagr-label/],
    ["difference", { difference: { from: 0, to: 11 } }, /^diff-label/],
  ] as const) {
    it(`${name} clears every total${horizontal ? " " : ""}`, () => {
      const s = buildChart(cfg(dec));
      const nodes = s.nodes as any[];
      const caps = nodes.filter((n) => n.kind === "text" && cap.test(n.name ?? ""));
      const totals = nodes.filter((n) => n.kind === "text" && /^total-/.test(n.name ?? ""));
      expect(caps.length, "caption drawn").toBeGreaterThan(0);
      const clashes: string[] = [];
      for (const c of caps) for (const t of totals) if (hit(ink(c), ink(t))) clashes.push(`${c.name} x ${t.name}`);
      expect(clashes).toEqual([]);
    });
  }
});
