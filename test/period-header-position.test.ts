import { describe, expect, it } from "vitest";
import { build, ink, overlaps, texts } from "./text-ink-overlap-helpers";

const YEARS = Array.from({ length: 12 }, (_, i) => String(2014 + i));

const mk = (mode: "slope" | "bump", n: number, width: number) => {
  const categories = YEARS.slice(0, n);
  return build({
    kind: "line",
    width,
    decorations: { [mode]: true },
    data: {
      categories,
      series: [
        { name: "A", values: categories.map((_, i) => 1 + (i % 3)) },
        { name: "B", values: categories.map((_, i) => 3 - (i % 3)) },
      ],
    },
  });
};

/** Where period `c` stands: the rail at either end of a slope, the marker of a bump. */
const railX = (mode: "slope" | "bump", ns: any[], c: number, n: number): number => {
  if (mode === "slope") {
    const r = ns.find((x) => x.name === `slope-rail-${c === 0 ? 0 : n - 1}`);
    if (c === 0 || c === n - 1) return r.x1;
  }
  const m = ns.find((x) => x.name === `bump-marker-0-${c}`) ?? ns.find((x) => x.name === `marker-0-${c}`);
  return m.cx ?? m.x + m.w / 2;
};

describe("period headers stay over their period", () => {
  for (const mode of ["slope", "bump"] as const)
    for (const width of [240, 320, 480, 720, 900])
      for (const n of [2, 3, 4, 6, 8, 12]) {
        it(`${mode} ${n} periods at ${width}pt: each header's ink is centred on its rail, and none overprint`, () => {
          const ns = mk(mode, n, width);
          const hs = texts(ns, mode === "slope" ? /^category-/ : /^period-/);
          expect(hs.length).toBeGreaterThan(0);
          for (const h of hs) {
            const c = Number(/-(\d+)$/.exec(h.name)![1]);
            const i = ink(h);
            const centre = (i.x0 + i.x1) / 2;
            const at = railX(mode, ns, c, n);
            // Centred on the period, or - where the name cannot be centred without
            // leaving the canvas - hard against the edge, still touching its rail.
            const centred = Math.abs(centre - at) <= 3;
            const edge =
              (i.x0 <= 0.5 && at - i.x0 <= (i.x1 - i.x0) / 2 + 3) ||
              (i.x1 >= width - 0.5 && i.x1 - at <= (i.x1 - i.x0) / 2 + 3);
            expect(
              centred || edge,
              `${h.name} ink ${i.x0.toFixed(1)}..${i.x1.toFixed(1)} vs rail ${at.toFixed(1)}`,
            ).toBe(true);
            expect(i.x0).toBeGreaterThanOrEqual(-0.5);
            expect(i.x1).toBeLessThanOrEqual(width + 0.5);
          }
          expect(overlaps(hs)).toEqual([]);
        });
      }
});
