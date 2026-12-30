import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";

it("leaves a number at home when the place it was moved to lies under more of the others", () => {
  const label = buildChart({
    kind: "line",
    width: 720,
    height: 200,
    data: {
      categories: ["2024-01-30", "2024-03-30", "2024-03-31", "2024-05-30"],
      series: [
        { name: "S0", values: [-85882, -62824, -58232, -99733] },
        { name: "S1", values: [null, -75384, -55864, -40010] },
        { name: "S2", values: [-89456, -19980, -90484, -27436] },
      ],
    },
  }).nodes.find((n) => n.name === "label-0-2");
  expect(label?.kind === "text" && Math.round(label.y)).toBe(116);
});

it.each([120, 200, 300])("moves no number up into the title of a %i-high chart", (height) => {
  let seed = height;
  const rnd = () => (seed = (seed * 48271) % 2147483647) / 2147483647;
  for (let run = 0; run < 150; run++) {
    const categories = Array.from({ length: run % 2 ? 30 : 20 }, (_, i) => `M${i}`);
    const nodes = buildChart({
      kind: "line",
      width: run % 4 < 2 ? 320 : 480,
      height,
      title: "Revenue per region",
      data: {
        categories,
        series: [0, 1].map((s) => ({ name: `S${s}`, values: categories.map(() => Math.round(10000 + rnd() * 89000)) })),
      },
    }).nodes;
    const title = nodes.find((n) => n.name === "title");
    if (title?.kind !== "text") throw new Error("no title");
    const ink = title.y + title.h / 2 + title.fontSize * 0.36;
    for (const n of nodes)
      if (n.kind === "text" && /^label-\d+-\d+$/.test(n.name ?? "")) expect(n.y).toBeGreaterThanOrEqual(ink - 1);
  }
});
