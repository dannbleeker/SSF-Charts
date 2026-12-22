import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { textWidth } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

const CONTENT = [["category", "series", "value", "percent"], ["category", "percent"], ["series", "value"], ["value"]];

describe("a segment label with long label content stays inside its box", () => {
  for (const kind of ["waterfall", "butterfly", "funnel"] as const)
    it(`${kind}: every label's ink is within its box and on the canvas`, () => {
      const out: string[] = [];
      for (const labelContent of CONTENT)
        for (const [w, h] of [
          [480, 320],
          [300, 220],
          [800, 400],
          [200, 160],
        ])
          for (const horizontal of [false, true]) {
            const base = sampleConfig(kind) as ChartConfig;
            const cfg = {
              ...base,
              width: w,
              height: h,
              horizontal,
              decorations: { ...base.decorations, segmentLabels: true, labelContent },
            } as ChartConfig;
            for (const n of buildChart(cfg).nodes as any[]) {
              if (n.kind !== "text" || !/^(seg|stage-value|label|bar)/.test(n.name ?? "")) continue;
              const tw = textWidth(n.text, n.fontSize, !!n.bold);
              if (tw > n.w + 1.5)
                out.push(`${w}x${h} ${labelContent} ${n.name}: ${Math.round(tw)} > ${Math.round(n.w)}`);
              if (n.x < -1 || n.x + n.w > w + 1) out.push(`${w}x${h} ${n.name}: box off canvas`);
            }
          }
      expect(out.slice(0, 8)).toEqual([]);
    });
});
