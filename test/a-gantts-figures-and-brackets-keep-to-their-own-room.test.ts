import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { overlaps, tightBox } from "../src/core/collide";
import { textWidth, type TextNode } from "../src/core/scene";
import type { Series } from "../src/core/types";

const gantt = (series: Series[]) =>
  buildChart({
    kind: "gantt",
    width: 480,
    height: 240,
    data: {
      dates: true,
      categories: ["Design", "Build", "Ship"],
      series: [
        { name: "Start", values: [20455, 20469, 20500] },
        { name: "End", values: [20469, 20500, 20520] },
        ...series,
      ],
    },
  }).nodes;
const texts = (series: Series[], re: RegExp) =>
  gantt(series).filter((n): n is TextNode => n.kind === "text" && re.test(n.name ?? ""));

describe("a gantt", () => {
  it("shrinks or leaves out a figure column too wide for its room", () => {
    for (const values of [
      [1_250_000_000, 3_000_000, 40_000],
      [1e14, 1, 2],
    ]) {
      const cells = texts([{ name: "Column Budget", values }], /^col-0-/);
      for (const t of cells) expect(textWidth(t.text, t.fontSize, t.bold)).toBeLessThanOrEqual(t.w + 0.01);
    }
  });
  it.each([
    [
      [20455, 20469],
      [20469, 20500],
    ],
    [
      [20455, 20500],
      [20469, 20480],
    ],
  ])("keeps the labels of brackets %o and %o apart", (a, b) => {
    const drawn = texts(
      [
        { name: "Bracket Discovery phase", values: a },
        { name: "Bracket Implementation", values: b },
      ],
      /^bracket-label-/,
    );
    expect(drawn.length).toBe(2);
    expect(overlaps(tightBox(drawn[0]), tightBox(drawn[1]))).toBe(false);
    for (const t of drawn) expect(textWidth(t.text, t.fontSize, true)).toBeLessThanOrEqual(t.w + 0.01);
  });
});
