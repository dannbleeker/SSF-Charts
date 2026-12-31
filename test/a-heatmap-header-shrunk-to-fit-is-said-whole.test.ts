import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import type { TextNode } from "../src/core/scene";

// A text shrunk so that it fills its room exactly is measured a hair over it, and was cut to "J…" or left out.

const months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
const heat = (width: number, height: number, categories: string[], more: object = {}) =>
  buildChart({
    kind: "heatmap",
    width,
    height,
    data: { categories, series: ["a", "b"].map((name) => ({ name, values: categories.map((_, i) => i) })) },
    ...more,
  } as ChartConfig).nodes.filter((n): n is TextNode => n.kind === "text");

describe("a heatmap's column headers", () => {
  it.each([
    [12, months],
    [14, months],
  ])("are all said whole at any width at %ipt", (fontSize, categories) => {
    const wrong: string[] = [];
    for (let width = 200; width <= 420; width++) {
      const headers = heat(width, 150, categories, { style: { fontSize } }).filter((t) =>
        /^(col|category)/.test(t.name ?? ""),
      );
      // Below the legibility floor the whole row is left out, never a part of it.
      if (headers.some((t) => t.text.includes("…")) || (headers.length && headers.length < categories.length))
        wrong.push(`${width}: ${headers.map((t) => t.text).join(" ")}`);
    }
    expect(wrong).toEqual([]);
  });

  it("leaves no strip of column totals over the title of a very short chart", () => {
    const texts = heat(480, 60, months, { title: "Visits", style: { fontSize: 12 }, heatmap: { totals: "column" } });
    expect(texts.filter((t) => /^col-total/.test(t.name ?? ""))).toEqual([]);
  });
});
