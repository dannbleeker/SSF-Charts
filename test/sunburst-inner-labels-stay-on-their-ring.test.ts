import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { textWidth } from "../src/core/scene";

/**
 * At 240x200 and 200x200 a group name wider than the inner ring spilled white text onto the white hole. It now shrinks
 * within the floor or is left out, so both ends of its ink lie on the ring.
 */
describe("sunburst inner ring labels", () => {
  it.each([
    [480, 300],
    [240, 200],
    [200, 200],
    [160, 140],
  ])("%ix%i: every group label's ink stays inside the ring", (width, height) => {
    const cfg = sampleConfig("sunburst");
    cfg.width = width;
    cfg.height = height;
    const nodes = buildChart(cfg).nodes;
    const ring = nodes.find((n) => n.kind === "wedge" && /^group-\d+$/.test(n.name ?? ""));
    if (!ring || ring.kind !== "wedge") throw new Error("no group wedge");
    const labels = nodes.flatMap((n) => (n.kind === "text" && /^group-label-/.test(n.name ?? "") ? [n] : []));
    if (width === 480) expect(labels).toHaveLength(3);
    for (const t of labels) {
      const half = textWidth(t.text, t.fontSize ?? 12) / 2;
      const y = t.y + t.h / 2;
      const x = t.x + t.w / 2;
      for (const ex of [x - half, x + half]) {
        const d = Math.hypot(ex - ring.cx, y - ring.cy);
        expect(d).toBeGreaterThanOrEqual(ring.innerR! - 0.01);
        expect(d).toBeLessThanOrEqual(ring.r + 0.01);
      }
    }
  });
});
