import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";

it("a butterfly's lone series facing a stack keeps room for its whole number and share", () => {
  const rows = Array.from({ length: 12 }, (_, i) => `R${i + 1}`);
  const values = rows.map((_, i) => 123456789012 + i);
  const half = rows.map(() => 123456789012 / 2);
  const { nodes } = buildChart({
    kind: "butterfly",
    width: 240,
    height: 200,
    butterfly: { split: 1 },
    data: {
      categories: rows,
      series: [
        { name: "A", values },
        { name: "B", values: half },
        { name: "C", values: half },
      ],
    },
    decorations: { labelContent: ["value", "percent"] },
  });
  const cut = nodes.filter((n) => n.kind === "text" && /^label-\d+-0$/.test(n.name ?? "") && n.text.includes("…"));
  expect(cut).toEqual([]);
});

it("a tile map of one value shows that value by its colour", () => {
  const { nodes } = buildChart({
    kind: "tilemap",
    width: 300,
    height: 200,
    data: { categories: ["DK", "SE", "NO"], series: [{ name: "v", values: [12, 12, 12] }] },
  });
  expect(nodes.find((n) => n.name === "legend-min")).toMatchObject({ text: "12" });
  expect(nodes.some((n) => n.name === "legend-swatch")).toBe(true);
});
