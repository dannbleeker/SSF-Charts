import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { tightBox } from "../src/core/collide";
import type { TextNode } from "../src/core/scene";

describe("a sideways waterfall combo", () => {
  it("never ends one number where another begins", () => {
    const texts = buildChart({
      kind: "combo",
      horizontal: true,
      width: 480,
      height: 300,
      combo: { columns: "waterfall" },
      decorations: { segmentLabels: true },
      data: {
        categories: ["North", "South", "East", "West"],
        series: [
          { name: "Sales", values: [8, 52, 67, 96] },
          { name: "Cost", values: [18, 19, 91, 33] },
          { name: "Plan", type: "line", values: [35, 54, 76, 90] },
          { name: "B", type: "marker", values: [30, 20, 58, 48] },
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
