import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { TextNode } from "../src/core/scene";

const names = (cfg: Record<string, unknown>, re: RegExp): string[] =>
  (buildChart({ width: 600, height: 380, ...cfg } as never).nodes as TextNode[])
    .filter((n) => n.kind === "text" && re.test(n.name ?? ""))
    .map((n) => n.text);
const data = {
  categories: ["A", "B", "C"],
  series: [
    { name: "S0", values: [1, 2, 3] },
    { name: "Blank", values: [null, null, null] },
    { name: "S2", values: [3, 2, 1] },
  ],
};

describe("a series with no data at all is not named (namesWithoutMark)", () => {
  for (const kind of ["stacked", "clustered", "line", "area"])
    it(`${kind}: the right-hand gutter leaves the blank series out and names the others`, () => {
      const got = names({ kind, data, decorations: { seriesLabels: true } }, /^series-label-\d+$/);
      expect(got).not.toContain("Blank");
      expect(got).toEqual(expect.arrayContaining(["S0", "S2"]));
    });
  for (const kind of ["stacked", "clustered", "line", "area"])
    it(`${kind} horizontal: the legend follows the same rule and keeps each chip's own series`, () => {
      const got = names(
        { kind, horizontal: true, data, decorations: { seriesLabels: true } },
        /^(legend|series-label)-\d+$/,
      );
      expect(got).not.toContain("Blank");
      expect(got).toEqual(expect.arrayContaining(["S0", "S2"]));
    });
  it("a series whose LAST cell is blank is still named", () => {
    const d = {
      categories: ["A", "B", "C"],
      series: [
        { name: "Old", values: [3, 2, null] },
        { name: "New", values: [1, 2, 3] },
      ],
    };
    expect(names({ kind: "area", data: d, decorations: { seriesLabels: true } }, /^series-label-\d+$/)).toContain(
      "Old",
    );
  });
});
