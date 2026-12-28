/**
 * `decorations.labelContent` is bounded where a config comes in.
 *
 * `segmentLabel` formats the whole list for every label, so a 50,000-entry list on a 20 x 5
 * stacked chart took 13 s a build (and a tag that big is an ordinary imported deck). The list is
 * cut to the distinct known parts in first-seen order; a normal config keeps its own array.
 */
import { describe, expect, it } from "vitest";
import { buildChart, normalizeConfig } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

function stacked(labelContent: unknown): ChartConfig {
  return {
    kind: "stacked",
    width: 720,
    height: 400,
    data: {
      categories: Array.from({ length: 20 }, (_, i) => "C" + i),
      series: Array.from({ length: 5 }, (_, s) => ({
        name: "S" + s,
        values: Array.from({ length: 20 }, (_, i) => 5 + ((i * 7 + s) % 11)),
      })),
    },
    decorations: { labelContent, values: true },
  } as unknown as ChartConfig;
}

const content = (cfg: ChartConfig) => (normalizeConfig(cfg).decorations as { labelContent?: unknown }).labelContent;

describe("labelContent normalisation", () => {
  it("a 50,000-entry list builds in well under two seconds", () => {
    const cfg = stacked(Array.from({ length: 50_000 }, () => "percent"));
    const started = Date.now();
    buildChart(cfg);
    const took = Date.now() - started;
    expect(took, `build took ${took} ms`).toBeLessThan(2000);
  });

  it("keeps the distinct known parts, first seen first", () => {
    const noisy = ["percent", "value", "percent", "nonsense", 7, "series", "value", "category", "percent"];
    expect(content(stacked(noisy))).toEqual(["percent", "value", "series", "category"]);
  });

  it("a repeated part draws the same label as that part once", () => {
    const text = (c: unknown) => JSON.stringify(buildChart(stacked(c)));
    expect(text(["value", "percent", "value", "percent"])).toBe(text(["value", "percent"]));
  });

  it("leaves a normal list as the very same array, and an empty one empty", () => {
    const list = ["value", "percent"];
    const cfg = stacked(list);
    expect(content(cfg)).toBe(list);
    expect(content(stacked([]))).toEqual([]);
  });

  it("takes a value that is no word and no list as not given", () => {
    expect(content(stacked(undefined))).toBeUndefined();
    expect(content(stacked(5))).toBeUndefined();
  });
});
