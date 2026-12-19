import { describe, expect, it } from "vitest";
import { niceTicks } from "../src/core/format";

describe("niceTicks does not grow a tick from float noise in the data extent", () => {
  it("a max of 0.1 + 0.2 ends the axis at 0.3, not 0.4", () => {
    const t = niceTicks(0, 0.1 + 0.2, 5);
    expect(t[t.length - 1]).toBe(0.3);
  });
  it("sums of tenths and hundredths stay on their own grid", () => {
    for (const [a, b] of [
      [0.1, 0.2],
      [0.3, 0.6],
      [0.7, 0.1],
      [1.1, 2.2],
      [0.07, 0.01],
    ]) {
      const max = a + b;
      const t = niceTicks(0, max, 5);
      const top = t[t.length - 1];
      expect(top, `${a} + ${b}`).toBeGreaterThanOrEqual(+max.toFixed(10));
      expect(top - +max.toFixed(10), `${a} + ${b}`).toBeLessThan(t[1] - t[0] - 1e-9);
    }
  });
  it("a max that really is past a tick still rounds up", () => {
    expect(niceTicks(0, 0.31, 5).slice(-1)[0]).toBeGreaterThanOrEqual(0.31);
  });
});
