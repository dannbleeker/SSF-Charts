import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { TextNode } from "../src/core/scene";

const texts = (cfg: Record<string, unknown>, re: RegExp): string[] =>
  (buildChart({ width: 600, height: 380, ...cfg } as never).nodes as TextNode[])
    .filter((n) => n.kind === "text" && re.test(n.name ?? ""))
    .map((n) => n.text);
const d = (rows: number[][], cats?: string[]) => ({
  categories: cats ?? rows[0].map((_, i) => `C${i}`),
  series: rows.map((values, i) => ({ name: `S${i}`, values })),
});
const dec = { segmentLabels: true, labelContent: ["value", "percent"] };
const zeroPct = /(^|\s)0%$/;

describe("a drawn, non-zero part never reads 0% (the contract shareDecimals states)", () => {
  it("funnel: a 7-of-10,000 stage", () => {
    const t = texts({ kind: "funnel", data: d([[10000, 3333, 1234, 7]]), decorations: dec }, /^stage-value-3$/)[0];
    expect(t).not.toMatch(zeroPct);
    expect(t).toMatch(/0\.1%$/);
  });
  it("waterfall: a +1 step on a 1,000 base", () => {
    const t = texts({ kind: "waterfall", data: d([[1000, 1, -500]]), decorations: dec }, /^label-1$/)[0];
    expect(t).not.toMatch(zeroPct);
  });
  it("butterfly: a flank of 1 against 1,000", () => {
    const t = texts(
      {
        kind: "butterfly",
        data: d([
          [1000, 500],
          [1, 500],
        ]),
        decorations: dec,
      },
      /^label-1-0$/,
    )[0];
    expect(t).not.toMatch(zeroPct);
  });
  it("authored precision and ordinary shares are untouched", () => {
    const t = texts({ kind: "funnel", data: d([[1000, 500]]), decorations: dec }, /^stage-value-1$/)[0];
    expect(t).toMatch(/50%$/);
  });
});
