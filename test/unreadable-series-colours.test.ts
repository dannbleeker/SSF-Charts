import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { CHART_KINDS, sampleConfig } from "../src/core/samples";
import { isReadableColor } from "../src/core/color";

/** Every paint in the scene that is not a string, or a string no renderer reads. */
const badPaints = (sc: any): string[] => {
  const out: string[] = [];
  for (const n of sc.nodes)
    for (const k of ["fill", "stroke", "color"]) {
      const v = n[k];
      if (v === undefined) continue;
      if (typeof v !== "string") out.push(`${n.name}.${k}=${typeof v}:${String(v)}`);
      else if (v !== "none" && v !== "transparent" && !isReadableColor(v))
        out.push(`${n.name}.${k}=${JSON.stringify(v)}`);
    }
  return out;
};

describe("a hand-edited series.color / series.colors entry that is no colour", () => {
  const odd: any[] = [["#c00", "", null, 5, {}, "notacolor", "rgb(1,2,3)", "red", "none"], "red", [5], [], null];
  for (const kind of CHART_KINDS.map((k) => k.kind)) {
    it(`${kind} draws a defined palette fill instead`, () => {
      const out: string[] = [];
      for (const colors of odd)
        for (const field of ["colors", "color"]) {
          const s = sampleConfig(kind) as any;
          const series = s.data.series.map((x: any, i: number) =>
            i === 0 ? { ...x, [field]: field === "color" ? (Array.isArray(colors) ? colors[0] : colors) : colors } : x,
          );
          const bad = badPaints(buildChart({ ...s, data: { ...s.data, series } }));
          if (bad.length) out.push(`${field}=${JSON.stringify(colors)}: ${bad.slice(0, 3).join(" ; ")}`);
        }
      expect(out).toEqual([]);
    });
  }
});
