import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { overlaps, tightBox } from "../src/core/collide";
import type { TextNode } from "../src/core/scene";

const numbers = (dates: string[]) =>
  buildChart({
    kind: "line",
    horizontal: true,
    width: 480,
    height: 300,
    decorations: { segmentLabels: true },
    data: { dates: true, categories: dates, series: [{ name: "S", values: dates.map((_, c) => 100 + c) }] },
  }).nodes.filter((t): t is TextNode => t.kind === "text" && /^label-/.test(t.name ?? ""));

describe("a sideways line with two close dates", () => {
  it("keeps the other rows' numbers, at the size of an even row, and overlaps none", () => {
    const drawn = numbers(["2026-01-01", "2026-03-01", "2026-06-01", "2026-06-08", "2026-09-01", "2026-12-31"]);
    expect(drawn.length).toBeGreaterThanOrEqual(5);
    expect(new Set(drawn.map((t) => t.fontSize))).toEqual(new Set([10]));
    const boxes = drawn.map(tightBox);
    for (let i = 0; i < boxes.length; i++)
      for (let j = i + 1; j < boxes.length; j++) expect(overlaps(boxes[i], boxes[j])).toBe(false);
  });
});
