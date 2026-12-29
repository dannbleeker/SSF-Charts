import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { divergingScale, flatOver, sequentialScale } from "../src/core/color";
import { buildHarveyBall, buildTableScene } from "../src/core/elements";
import type { ChartKind } from "../src/core/types";

const SEE = "#4e79a740";
const SEEN = flatOver(SEE, "#ffffff");

/** A tint was mixed from a see-through colour's letters, so a child could read heavier than its parent. */
describe("a tint of a see-through colour is made from the colour as it is seen", () => {
  it("on the sequential and diverging ramps", () => {
    expect(sequentialScale(0, 10, SEE)(7)).toBe(sequentialScale(0, 10, SEEN)(7));
    expect(divergingScale(-10, 10, SEE, SEE)(-7)).toBe(divergingScale(-10, 10, SEEN, SEEN)(-7));
  });

  it.each(["sunburst", "treemap", "boxplot", "violin"] as ChartKind[])("on a %s", (kind) => {
    const fills = (palette: string[]) =>
      buildChart({ ...sampleConfig(kind), style: { palette } }).nodes.flatMap((n) =>
        "fill" in n && typeof n.fill === "string" && n.fill.startsWith("#") ? [flatOver(n.fill, "#ffffff")] : [],
      );
    const pale = ["#4e79a740", "#f28e2b40", "#e1575940", "#76b7b240"];
    expect(fills(pale)).toEqual(fills(pale.map((c) => flatOver(c, "#ffffff"))));
  });
});

/** A see-through ink took the colour of the disc it was drawn on, so an empty ball read as a full one. */
describe("a Harvey ball in see-through text", () => {
  it.each([
    ["#0b0b0b40", "#ffffff"],
    ["#ffffff80", "#14161a"],
  ])("%s on %s tells empty from full", (text, background) => {
    for (const nodes of [
      buildHarveyBall(1, 40, { text, background }).nodes,
      buildTableScene([["[hb:1]"]], 480, { chartStyle: { text, background } }).nodes,
    ]) {
      const [ring, fill] = nodes.filter((n) => n.kind === "ellipse");
      expect("fill" in ring && ring.fill).not.toBe("fill" in fill && fill.fill);
      const disc = "fill" in ring ? (ring.fill as string) : "";
      expect("fill" in fill && fill.fill).toBe(flatOver(text, disc));
    }
  });
});
