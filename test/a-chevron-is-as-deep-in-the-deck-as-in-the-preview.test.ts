import { expect, it } from "vitest";
import { buildProcessFlow } from "../src/core/elements";
import { chevronDepth } from "../src/core/scene";
import { sceneToSvg } from "../src/render/svg";
import { inkOf } from "./helpers/label-ink";

/**
 * PowerPoint's chevron comes with a notch of half its shorter side. The flow was laid out for one of 0.28 of the height, as the preview
 * drew it, and in the deck "September" in white began on the white of the notch: "ptember".
 */
const MONTHS = "Januar Februar Marts April Maj Juni Juli August September Oktober November December".split(" ");
const flows: [string[], number, number][] = [
  [MONTHS, 480, 40],
  [["Idé", "Udvikling og integration", "Test", "Pilot", "Drift"], 480, 40],
  [["Discover", "Define\nthe scope", "Deliver"], 480, 40],
  [["One"], 480, 40],
  [MONTHS, 300, 60],
];
it.each(flows)("%j at %i x %i: every label stands on its own step", (steps, width, height) => {
  const { nodes } = buildProcessFlow(steps, 1, width, height);
  const at = steps.map((_, i) => nodes.find((n) => n.name === `step-${i}`)!);
  steps.forEach((step, i) => {
    const s = at[i];
    const label = nodes.find((n) => n.name === `step-label-${i}`)!;
    if (s.kind !== "chevron" || label.kind !== "text") throw new Error("no step");
    const depth = chevronDepth(s.w, s.h);
    const ink = inkOf(label);
    const off = Math.max(ink.y1 - height / 2, height / 2 - ink.y0) / (height / 2);
    if (label.text.trim()) {
      expect(ink.x0, step).toBeGreaterThanOrEqual(s.x + (s.flatLeft ? 0 : depth) - 0.01);
      expect(ink.x1, step).toBeLessThanOrEqual(s.x + s.w - depth * off + 0.01);
    }
    const next = at[i + 1];
    // Its point ends in the notch of the next, with a gap between them.
    if (next?.kind === "chevron") {
      const gap = next.x + chevronDepth(next.w, next.h) - (s.x + s.w);
      expect(gap).toBeCloseTo(2, 5);
    } else expect(s.x + s.w).toBeCloseTo(width, 5);
  });
});

it("a month is still a whole word", () => {
  const { nodes } = buildProcessFlow(MONTHS, 8);
  expect(nodes.find((n) => n.name === "step-label-8")).toMatchObject({ text: "September" });
});

it("the preview draws PowerPoint's notch", () => {
  const svg = sceneToSvg({
    width: 100,
    height: 40,
    nodes: [{ kind: "chevron", x: 0, y: 0, w: 100, h: 40, fill: "#123456" }],
  });
  expect(svg).toContain("L 20 20 L 0 40");
});
