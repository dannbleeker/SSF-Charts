import { describe, expect, it } from "vitest";
import type { ChartConfig } from "../src/core/types";
import { tooDeep } from "../src/core/config-parts";
import { shapeRefusal, withSafeStyle } from "../src/taskpane/config-check";

const chart = (more: object = {}) =>
  ({
    kind: "stacked",
    data: { categories: ["a"], series: [{ name: "S", values: [1] }] },
    ...more,
  }) as unknown as ChartConfig;
const nested = (levels: number): unknown => JSON.parse("[".repeat(levels) + "]".repeat(levels));

describe("the checks on a chart config", () => {
  it("refuse one nested past any chart, in a sentence, wherever the stray field is", () => {
    const deep = nested(100_000);
    for (const more of [{ labels: { zzz: deep } }, { zzz: deep }, { decorations: { bands: [{ zzz: deep }] } }]) {
      expect(tooDeep(chart(more))).toBe(true);
      expect(shapeRefusal(chart(more), chart(more))?.text).toContain("nested deeper than any chart");
    }
    expect(tooDeep(chart({ zzz: nested(20) }))).toBe(false);
    expect(shapeRefusal(chart(), chart())).toBeNull();
  });

  it("keep the entry behind a list's empty and stray ones, as the engine does", () => {
    const line = { mode: "value", value: 5 };
    for (const stray of [null, 0, "x", []]) {
      const cfg = chart({ decorations: { valueLines: [...Array(300).fill(stray), line] } });
      expect(withSafeStyle(cfg, true).decorations?.valueLines).toEqual([line]);
    }
  });
});
