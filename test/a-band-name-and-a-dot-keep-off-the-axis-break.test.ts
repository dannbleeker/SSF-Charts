import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";

const data = { categories: ["A", "B", "C"], series: [{ name: "S", values: [20, 900, 500] }] };

describe("an axis break", () => {
  it("does not strike a value band's name through", () => {
    const { nodes } = buildChart({
      kind: "clustered",
      width: 480,
      height: 300,
      axisBreak: { from: 100, to: 850 },
      data,
      decorations: { bands: [{ axis: "y", from: 50, to: 500, label: "band" }] },
    });
    const name = nodes.find((n) => n.name === "band-label-0");
    const lines = nodes.filter((n) => n.kind === "line" && /^axis-break-/.test(n.name ?? ""));
    expect(lines).toHaveLength(2);
    expect(name?.kind).toBe("text");
    if (name?.kind !== "text") return;
    const mid = name.y + name.h / 2;
    for (const l of lines)
      if (l.kind === "line") expect(Math.abs(mid - (l.y1 + l.y2) / 2)).toBeGreaterThan(name.fontSize * 0.4);
  });
  it.each(["dot", "lollipop"] as const)("is drawn under a %s whose value falls inside it", (barStyle) => {
    const { nodes } = buildChart({
      kind: "clustered",
      width: 480,
      height: 300,
      axisBreak: { from: 100, to: 850 },
      data,
      decorations: { barStyle, segmentLabels: true },
    });
    const cut = nodes.findIndex((n) => n.name === "axis-break");
    expect(cut).toBeGreaterThan(-1);
    expect(nodes.findIndex((n) => n.name === "seg-0-2")).toBeGreaterThan(cut);
  });
});
