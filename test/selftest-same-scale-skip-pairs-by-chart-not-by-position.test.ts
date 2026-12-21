import { describe, expect, it } from "vitest";
import { everyUnscaledIsUnconfirmed } from "../src/taskpane/selftest";
import type { ChartConfig } from "../src/core/types";

const chart = (slideId: string, title: string, max?: number) => ({
  cfg: { title, ...(max ? { scale: { max } } : {}) } as ChartConfig,
  target: { slideId },
});

describe("the Same Scale skip pairs a readback chart with the one that was updated by what it is, not by position", () => {
  it("does not hide a chart that answered and failed behind an unconfirmed one when the readback order flipped", () => {
    // charts[0] was unconfirmed, charts[1] answered; both sit on s1 and a redraw of charts[0] put it on top: readback [1, 0].
    const charts = [chart("s1", "a"), chart("s1", "b")];
    const after = [chart("s1", "b"), chart("s1", "a", 9)]; // b answered and lacks the scale; a took it
    expect(everyUnscaledIsUnconfirmed(after, charts, new Set([0]), 9)).toBe(false);
  });

  it("still skips when the only chart without the scale is the unconfirmed one, in either order", () => {
    const charts = [chart("s1", "a"), chart("s1", "b")];
    expect(everyUnscaledIsUnconfirmed([chart("s1", "a"), chart("s1", "b", 9)], charts, new Set([0]), 9)).toBe(true);
    expect(everyUnscaledIsUnconfirmed([chart("s1", "b", 9), chart("s1", "a")], charts, new Set([0]), 9)).toBe(true);
  });

  it("an unconfirmed chart excuses one unscaled chart, not two with the same title on other slides", () => {
    const charts = [chart("s1", "a"), chart("s2", "a")];
    expect(everyUnscaledIsUnconfirmed([chart("s1", "a"), chart("s2", "a")], charts, new Set([0]), 9)).toBe(false);
    expect(everyUnscaledIsUnconfirmed([chart("s2", "a", 9), chart("s1", "a")], charts, new Set([0]), 9)).toBe(true);
  });
});
