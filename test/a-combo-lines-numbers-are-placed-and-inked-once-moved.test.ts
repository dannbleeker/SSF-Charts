import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { contrastRatio } from "../src/core/color";
import { tightBox, type Box } from "../src/core/collide";
import { FillIndex } from "../src/core/layout/combo-fill-index";
import { separateNeighbourLabels } from "../src/core/layout/line-labels";
import type { ChartConfig } from "../src/core/types";
import type { SceneNode } from "../src/core/scene";

/** A line's number is moved clear of its neighbours after it is drawn: it must read, clear the columns' numbers and the lines, where it ends up. */
const overlap = (a: Box, b: Box) => a.x < b.x + b.w && a.x + a.w > b.x && a.y < b.y + b.h && a.y + a.h > b.y;
let seed = 1;
const next = (n: number) => (seed = (seed * 48271) % 2147483647) % n;
const row = (n: number, top: number) => Array.from({ length: n }, () => 1 + next(top));

const combo = (i: number): ChartConfig => {
  seed = i * 104729 + 7;
  next(10);
  const n = 3 + next(10);
  const lines = 1 + next(3);
  const series = [{ name: "Sales", color: "#1f2a5c", values: row(n, 90) }] as ChartConfig["data"]["series"];
  for (let l = 0; l < lines; l++) series.push({ name: `L${l}`, type: "line", values: row(n, 90) });
  return {
    kind: "combo",
    width: [320, 400, 480, 640][next(4)],
    height: 300,
    decorations: { segmentLabels: true },
    data: { categories: Array.from({ length: n }, (_, c) => `C${c}`), series },
  };
};
type TextNode = Extract<SceneNode, { kind: "text" }>;
const texts = (nodes: SceneNode[], re: RegExp) =>
  nodes.filter((n): n is TextNode => n.kind === "text" && re.test(n.name ?? ""));

describe("a combo line's numbers", () => {
  // 1,500 charts: 13 to over 20 seconds on a GitHub runner, past the general limit (the check on main, 2026-12-31).
  it("are inked for where they stand", () => {
    const bad: string[] = [];
    for (let i = 0; i < 1500; i++) {
      const { nodes } = buildChart(combo(i));
      const fills = new FillIndex(nodes);
      for (const t of texts(nodes, /^combo-label-/)) {
        const b = tightBox(t);
        const grounds = [0.2, 0.5, 0.8].map((at) => fills.fillAt(b.x + b.w * at, b.y + b.h / 2) ?? "#ffffff");
        if (grounds.every((g) => contrastRatio(t.color as string, g) < 1.2)) bad.push(`${i} ${t.name}`);
      }
    }
    expect(bad).toEqual([]);
  }, 60_000);

  it("step out of a line that runs through them, as a line chart's do", () => {
    const number = (name: string, x: number): TextNode => ({
      kind: "text",
      x,
      y: 80,
      w: 40,
      h: 14,
      text: "100",
      fontSize: 10,
      color: "#000000",
      align: "center",
      valign: "bottom",
      name,
    });
    const nodes: SceneNode[] = [
      { kind: "line", x1: 0, y1: 87, x2: 200, y2: 87, stroke: "#000000", strokeWidth: 2, name: "combo-line-0-1" },
      number("combo-label-0-0", 0),
      number("combo-label-0-1", 30),
    ];
    const marks = new Map([
      ["combo-label-0-0", 96],
      ["combo-label-0-1", 96],
    ]);
    separateNeighbourLabels(nodes, marks, 10, 200, true);
    expect((nodes[2] as TextNode).y).not.toBe(80);
  });

  it("do not stand on each other, over totals and columns", () => {
    const { nodes } = buildChart({
      kind: "combo",
      width: 640,
      height: 400,
      secondaryAxis: true,
      combo: { columns: "clustered" },
      decorations: { segmentLabels: true, totals: true },
      data: {
        categories: ["C0", "C1", "C2", "C3", "C4"],
        series: [
          { name: "Col0", values: [11, 56, 45, 82, 41] },
          { name: "L0", type: "line", values: [97, 911, 801, 327, 136] },
          { name: "L1", type: "line", values: [88, 67, 9, 165, 118] },
        ],
      },
    });
    const numbers = texts(nodes, /^(?:combo-label|label|total)-\d/).map((t) => [t.name, tightBox(t)] as const);
    const on = numbers.flatMap(([a, x], i) =>
      numbers.slice(i + 1).flatMap(([b, y]) => (overlap(x, y) ? [`${a} on ${b}`] : [])),
    );
    expect(on).toEqual([]);
  });

  it("are not moved to where they straddle a column's top", () => {
    const { nodes } = buildChart({
      kind: "combo",
      width: 620,
      height: 420,
      decorations: { segmentLabels: true },
      data: {
        categories: ["Jan", "Feb", "Mar", "Apr", "May"],
        series: [
          { name: "Sales", values: [40, 48, 45, 60, 66] },
          { name: "Plan", type: "line", values: [52, 55, 58, 63, 70] },
          { name: "Last year", type: "line", values: [50, 54, 57, 61, 69] },
        ],
      },
    });
    const number = texts(nodes, /^combo-label-1-3$/).map(tightBox)[0];
    const column = nodes.find((n) => n.kind === "rect" && n.name === "seg-0-3") as { y: number };
    expect(number.y < column.y && number.y + number.h > column.y + 1).toBe(false);
  });
});
