import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { tightBox } from "../src/core/collide";
import type { TextNode } from "../src/core/scene";

describe("a sideways combo's numbers", () => {
  it("never end where another begins, so two do not read as one", () => {
    const texts = buildChart({
      kind: "combo",
      horizontal: true,
      width: 480,
      height: 300,
      combo: { columns: "stacked100" },
      decorations: { segmentLabels: true },
      data: {
        categories: ["North", "South", "East", "West"],
        series: [
          { name: "Sales", values: [120, -40, 60, 80] },
          { name: "Cost", values: [50, 70, 30, 20] },
          { name: "Plan", type: "line", values: [180, 100, 90, 150] },
          { name: "Bench", type: "marker", values: [100, 90, 80, 110] },
        ],
      },
    }).nodes.filter((n): n is TextNode => n.kind === "text" && /^(label|combo-label)-/.test(n.name ?? ""));
    const boxes = texts.map((t) => ({ t: t.text, ...tightBox(t) }));
    const touching = boxes.flatMap((a) =>
      boxes
        .filter((b) => a !== b && b.x >= a.x && b.x - (a.x + a.w) < 2 && a.y < b.y + b.h && a.y + a.h > b.y)
        .map((b) => `${a.t}|${b.t}`),
    );
    expect(texts.length).toBeGreaterThan(8);
    expect(touching).toEqual([]);
  });
});
