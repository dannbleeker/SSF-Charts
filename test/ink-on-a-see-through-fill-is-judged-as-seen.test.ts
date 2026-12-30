import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { buildHarveyBall } from "../src/core/elements";
import { sampleConfig } from "../src/core/samples";
import { withNodesHeld } from "../src/core/node-budget";
import type { TextNode } from "../src/core/scene";
import type { ChartKind } from "../src/core/types";

const texts = (nodes: ReturnType<typeof buildChart>["nodes"], name: RegExp) =>
  nodes.filter((n): n is TextNode => n.kind === "text" && name.test(n.name ?? ""));

/** A pale see-through fill was inked as though it were opaque: white numbers on what reads as white. */
describe("ink on a see-through fill is judged as the fill is seen", () => {
  it.each(["stacked", "clustered", "mekko", "pie", "funnel", "treemap", "cascade", "waterfall"] as ChartKind[])(
    "%s prints no white number on a pale fill",
    (kind) => {
      const cfg = sampleConfig(kind);
      cfg.style = { ...cfg.style, palette: ["#10305020", "#20104020", "#40101020", "#10401020"] };
      cfg.decorations = { ...cfg.decorations, segmentLabels: true };
      // A cascade's group and drop blocks, and a waterfall's falls and total, keep their own opaque fills.
      const opaque = /^(group-label|drop-)|^label-[35]$/;
      const pale = texts(buildChart(cfg).nodes, /./).filter((t) => !opaque.test(t.name ?? ""));
      expect(pale.filter((t) => t.color === "#ffffff").map((t) => t.name)).toEqual([]);
    },
  );

  it("inks a combo's line numbers on a dark column in a chart too big to be tidied", () => {
    const cfg = sampleConfig("combo");
    cfg.data = {
      categories: ["a", "b", "c"],
      series: [
        { name: "Columns", values: [100, 100, 100], color: "#10243f" },
        { name: "Line", type: "line", values: [30, 40, 50] },
      ],
    };
    cfg.decorations = { segmentLabels: true };
    const scene = withNodesHeld(20_000, () => buildChart(cfg));
    expect(texts(scene.nodes, /^combo-label-/).map((t) => t.color)).toEqual(["#ffffff", "#ffffff", "#ffffff"]);
  });

  it("draws a see-through Harvey ball with no stripes: its wedge is mixed with the canvas", () => {
    const wedge = buildHarveyBall(0.5, 24, { text: "#00000080" }).nodes.find((n) => n.kind === "wedge");
    expect(wedge && "fill" in wedge && wedge.fill).toMatch(/^#[0-9a-f]{6}$/i);
  });
});
