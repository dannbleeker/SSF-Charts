import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { textWidth } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

type Text = { kind: string; name?: string; text: string; x: number; y: number; w: number; h: number; fontSize: number };

/** The first line of a title was measured by hand in three places; a second line was printed on. */
it("a growth arrow's caption and the axis unit keep off the second line of a title", () => {
  let looked = 0;
  for (const kind of ["clustered", "stacked", "line"] as const)
    for (let width = 160; width <= 480; width += 40)
      for (let height = 60; height <= 300; height += 10) {
        const cfg = {
          kind,
          width,
          height,
          title: "Revenue by region and year\nin thousands of euro\nall markets",
          valueAxisTitle: "EUR k",
          decorations: { cagr: { from: 0, to: 3 }, valueAxis: true },
          data: { categories: ["2021", "2022", "2023", "2024"], series: [{ name: "A", values: [10, 14, 17, 25] }] },
        } as ChartConfig;
        const texts = buildChart(cfg).nodes.filter((n) => n.kind === "text") as unknown as Text[];
        const title = texts.find((n) => n.name === "title")!;
        const lines = title.text.split("\n");
        const foot = title.y + title.fontSize * (1.21 + 1.2 * (lines.length - 1));
        for (const n of texts.filter((t) => t.name === "cagr-label" || t.name === "value-axis-title")) {
          looked++;
          const wide = textWidth(n.text, n.fontSize, n.name === "cagr-label");
          const left = n.name === "cagr-label" ? n.x + (n.w - wide) / 2 : n.x;
          if (left > textWidth(title.text, title.fontSize, true)) continue;
          expect(n.y + n.h - n.fontSize * 1.2, `${kind} ${width}x${height} ${n.name}`).toBeGreaterThan(foot - 1.5);
        }
      }
  expect(looked).toBeGreaterThan(100);
});
