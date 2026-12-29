import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

/**
 * A `labelOffsets` nudge moved a value line's number off its plate, a pie's name off its leader and a ring's number off its plate:
 * only a callout's box and tail went along. Every named text is nudged here, and what stood on or at it must have come with it.
 */
const size = { width: 480, height: 300 };
const charts: [string, ChartConfig, string, string][] = [
  [
    "a value line's plate",
    {
      kind: "clustered",
      ...size,
      gapWidth: 0,
      decorations: { valueLine: { mode: "value", value: 350 } },
      data: { categories: ["A", "B", "C", "D", "E"], series: [{ name: "S", values: [500, 420, 430, 450, 470] }] },
    } as ChartConfig,
    "value-line-label-0",
    "value-line-plate-0",
  ],
  [
    "a slice's leader",
    {
      kind: "pie",
      ...size,
      data: { categories: ["A", "B", "C", "D", "E"], series: [{ name: "S", values: [420, 310, 260, 30, 20] }] },
    },
    "label-3",
    "leader-3",
  ],
  [
    "a ring's plate",
    {
      kind: "radar",
      ...size,
      radar: { bars: true },
      data: {
        categories: ["A", "B", "C", "D"],
        series: [
          { name: "S", values: [9, 8, 7, 9] },
          { name: "T", values: [9, 8, 7, 9] },
        ],
      },
    } as ChartConfig,
    "tick-5",
    "tick-plate-5",
  ],
];
const partOf = (cfg: ChartConfig, name: string) => buildChart(cfg).nodes.find((n) => n.name === name);

it.each(charts)("%s moves with its text", (_, cfg, text, part) => {
  const was = partOf(cfg, part)!;
  expect(was, "set-up").toBeDefined();
  const now = partOf({ ...cfg, labelOffsets: { [text]: { dx: 12, dy: -20 } } }, part)!;
  if (was.kind === "rect" && now.kind === "rect")
    expect([now.x - was.x, now.y - was.y]).toEqual([12, -20].map((v) => expect.closeTo(v, 6)));
  else if (was.kind === "line" && now.kind === "line") {
    const ends = [now.x1 - was.x1, now.y1 - was.y1, now.x2 - was.x2, now.y2 - was.y2].map(
      (v) => Math.round(v * 1e6) / 1e6 + 0,
    );
    // The end at the slice stays; the end at the text goes along.
    expect([
      [0, 0, 12, -20],
      [12, -20, 0, 0],
    ]).toContainEqual(ends);
  } else throw new Error("unexpected " + was.kind);
});
