import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { tightBox } from "../src/core/collide";
import type { SceneNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

const chart = (
  series: [string, (number | null)[], ("line" | "column")?][],
  extra: Partial<ChartConfig> = {},
): ChartConfig => ({
  kind: "line",
  width: 480,
  height: 300,
  data: {
    categories: series[0][1].map((_, i) => `Q${i + 1}`),
    series: series.map(([name, values, type]) => ({ name, values, ...(type === "line" ? { type } : {}) })),
  },
  decorations: { segmentLabels: true },
  ...extra,
});

const text = (nodes: SceneNode[], name: string) =>
  nodes.find((n): n is TextNode => n.kind === "text" && n.name === name);

/** Whether the digits of a number (not its whole line box) stand on an upright chart's zero line. */
function struck(nodes: SceneNode[], name: string): boolean {
  const line = nodes.find((n) => n.name === "baseline");
  if (line?.kind !== "line") throw new Error("no zero line");
  const t = text(nodes, name)!;
  const box = tightBox(t);
  return box.y + t.fontSize * 0.2 < line.y1 && box.y + box.h - t.fontSize * 0.2 > line.y1;
}

describe("the zero line is only better not stood on", () => {
  it("keeps every number of a sideways line chart", () => {
    const nodes = buildChart(
      chart(
        [
          ["S0", [30, -20, 2]],
          ["S1", [2, 2, 1]],
        ],
        { horizontal: true },
      ),
    ).nodes;
    expect(text(nodes, "label-1-2")?.text).toBe("1");
  });

  it("keeps a sideways number whose other places are all taken", () => {
    const nodes = buildChart(
      chart(
        [
          ["Sales", [-24, 1, -2]],
          ["Change", [-1, -24, -1]],
        ],
        { horizontal: true },
      ),
    ).nodes;
    expect(text(nodes, "label-1-2")?.text).toBe("-1");
  });

  it("does not print three close numbers on one another to keep them off the line", () => {
    const nodes = buildChart(
      chart(
        [
          ["North", [1, 5, -2]],
          ["South", [5, 3, -5]],
          ["West", [-30, 2, -30]],
        ],
        { width: 240, height: 160 },
      ),
    ).nodes;
    const boxes = ["label-0-1", "label-1-1", "label-2-1"].map((n) => {
      const t = text(nodes, n)!;
      const b = tightBox(t);
      return { x: b.x, w: b.w, y: b.y + t.fontSize * 0.2, h: t.fontSize * 0.8 };
    });
    for (const [i, a] of boxes.entries())
      for (const b of boxes.slice(i + 1))
        expect(a.x + a.w > b.x && b.x + b.w > a.x && a.y + a.h > b.y && b.y + b.h > a.y).toBe(false);
  });

  it("numbers a negative point under it on a low chart", () => {
    const nodes = buildChart(chart([["Profit", [-7, 87]]], { width: 720, height: 150 })).nodes;
    expect(struck(nodes, "label-0-0")).toBe(false);
    expect(text(nodes, "label-0-0")!.valign).toBe("top");
  });

  it("is not where the last pass moves a combo line's number", () => {
    const nodes = buildChart(
      chart(
        [
          ["EBIT", [-10, -8, 40, -5]],
          ["Margin %", [-6, -6, -6, 3], "line"],
        ],
        { kind: "combo" },
      ),
    ).nodes;
    expect(struck(nodes, "combo-label-0-1")).toBe(false);
  });

  it("leaves a combo line's number over its point where the line does not reach it", () => {
    const nodes = buildChart(
      chart(
        [
          ["Sales", [12, 22]],
          ["Cost", [-21, -8]],
          ["Net", [28, -1], "line"],
        ],
        { kind: "combo" },
      ),
    ).nodes;
    expect(struck(nodes, "combo-label-0-1")).toBe(false);
    expect(text(nodes, "combo-label-0-1")!.valign).toBe("bottom");
  });

  it("draws a sideways combo's number at the right end of the plot", () => {
    const nodes = buildChart(
      chart(
        [
          ["Sales", [-25, -26, -12]],
          ["Change", [0.4, -5, -20], "line"],
        ],
        { kind: "combo", horizontal: true },
      ),
    ).nodes;
    expect(text(nodes, "combo-label-0-0")).toBeDefined();
  });
});

describe("a slope series with a value in a middle period only", () => {
  it("is named on the right, as on a bump chart", () => {
    const nodes = buildChart(
      chart(
        [
          ["North", [10, 20, 30]],
          ["South", [null, 25, null]],
        ],
        { decorations: { slope: true } },
      ),
    ).nodes;
    expect(text(nodes, "slope-right-1")?.text).toBe("South 25");
  });
});
