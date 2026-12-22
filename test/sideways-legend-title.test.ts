import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { tightBox } from "../src/core/collide";
import { extraLinesHeight } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";
import type { TextNode } from "../src/core/scene";

describe("sideways chart: the legend starts below a multi-line title", () => {
  for (const kind of ["clustered", "stacked", "stacked100", "combo"]) {
    it(kind, () => {
      const sc = buildChart({
        kind,
        horizontal: true,
        title: "Line one\nLine two\nLine three",
        width: 640,
        height: 400,
        data: {
          categories: ["A", "B"],
          series: [
            { name: "S1", values: [1, 2] },
            { name: "S2", values: [3, 4] },
            { name: "S3", type: kind === "combo" ? "line" : undefined, values: [2, 2] },
          ],
        },
        decorations: { seriesLabels: true, valueAxis: true, categoryAxis: true },
      } as unknown as ChartConfig);
      const t = sc.nodes.find((n) => n.name === "title") as TextNode;
      const inkBottom = t.fontSize * 1.21 + extraLinesHeight(3, t.fontSize);
      const legend = sc.nodes.filter((n): n is TextNode => n.kind === "text" && /^legend-\d+$/.test(n.name ?? ""));
      expect(legend.length).toBeGreaterThan(0);
      for (const l of legend) expect(tightBox(l).y).toBeGreaterThanOrEqual(inkBottom - 0.5);
    });
  }
});
