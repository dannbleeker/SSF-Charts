import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import type { SceneNode, TextNode } from "../src/core/scene";
import { textWidth } from "../src/core/scene";

const D = 46_000;
const plan: ChartConfig = {
  kind: "gantt",
  width: 480,
  height: 300,
  style: { fontSize: 10 },
  data: {
    categories: ["Phase 1: Discovery and stakeholder alignment", "> Design", "> Build", "Phase 2", "> Test"],
    series: [
      { name: "Start", values: [null, D, D + 5, null, D + 30] },
      { name: "End", values: [null, D + 32, D + 60, null, D + 55] },
      { name: "After", values: [null, null, null, null, 2] },
      { name: "Today", values: [D + 20] },
    ],
  },
  decorations: { summaryBars: true },
};
const nodes = buildChart(plan).nodes;
const at = (re: RegExp) => nodes.flatMap((n: SceneNode, i) => (re.test(n.name ?? "") ? [i] : []));

describe("a project plan's lines go behind what they would strike", () => {
  it("draws a dependency's lines under every bar and its dates, and its head on top", () => {
    const lines = at(/^dep-[vh]-/);
    const text = at(/^(?:bar-label|label|seg|bar)-/);
    expect(lines.length).toBeGreaterThan(0);
    expect(text.length).toBeGreaterThan(0);
    expect(Math.max(...lines)).toBeLessThan(Math.min(...text));
    expect(Math.min(...at(/^dep-head-/))).toBeGreaterThan(Math.max(...text));
  });

  it("draws the today line over the section bands, so it is not cut at a header row", () => {
    const today = nodes.findIndex((n) => n.kind === "line" && /^today/.test(n.name ?? ""));
    expect(today).toBeGreaterThan(0);
    expect(at(/^section-/)).toHaveLength(2);
    expect(Math.max(...at(/^section-/))).toBeLessThan(today);
  });

  it("ends a long section name before its summary bar", () => {
    const name = nodes.find((n): n is TextNode => n.name === "category-0")!;
    const bar = nodes.find((n) => n.name === "summary-0") as { x: number };
    expect(name.x + textWidth(name.text, name.fontSize, true)).toBeLessThan(bar.x);
    const short = nodes.find((n): n is TextNode => n.name === "category-3")!;
    expect(short.text).toBe("Phase 2");
  });
});
