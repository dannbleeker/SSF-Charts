import { afterEach, describe, expect, it, vi } from "vitest";
import { insertDemoDeck } from "../src/render/powerpoint";
import { buildChart, DEFAULT_SIZE } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { faults, installHost, makeSlide, type FakeSlide } from "./helpers/office-host";

afterEach(() => {
  vi.unstubAllGlobals();
  vi.restoreAllMocks();
  Object.defineProperty(faults, "swallowAdds", { value: 0, writable: true, configurable: true, enumerable: true });
});

const cfgFor = (v: number): ChartConfig => ({
  kind: "stacked",
  ...DEFAULT_SIZE,
  data: { categories: ["A", "B"], series: [{ name: "S1", values: [v, v + 1] }] },
});

/**
 * A run stamps "NOT COMPLETE" on the slide of an item that failed WHILE DRAWING.
 * An item whose slide add never landed has no slide of its own, and the last slide
 * then belongs to the item before it: stamping that one defaced a chart that had
 * rendered perfectly. The guard compared against the deck size when the RUN began,
 * so every item after the first got past it.
 */
describe("a demo item whose slide add is lost", () => {
  it("does not stamp the previous item's finished slide NOT COMPLETE", async () => {
    vi.spyOn(console, "warn").mockImplementation(() => {});
    const deck: FakeSlide[] = [makeSlide("s1")];
    installHost(deck);
    // Every add after the first item's slide has landed is swallowed, retries included.
    Object.defineProperty(faults, "swallowAdds", {
      configurable: true,
      enumerable: true,
      get: () => (deck.slice(1).some((s) => s.created.length > 0) ? 1 : 0),
      set: () => {},
    });
    const report = await insertDemoDeck([
      { scene: buildChart(cfgFor(0)), tagData: '{"i":0}' },
      { scene: buildChart(cfgFor(1)), tagData: '{"i":1}' },
    ]);
    expect(report.results[0].status).toBe("rendered");
    expect(report.results[1].status).toBe("failed");
    expect(deck.length, "the second add never landed").toBe(2);
    const stamped = deck[1].created.filter((s) => s.name === "PowerChart:not-complete");
    expect(
      stamped.map((s) => s.text),
      "the finished slide was defaced",
    ).toEqual([]);
  });
});
