import { afterEach, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";

afterEach(() => vi.restoreAllMocks());

/** Each list is capped, and each text. Every callout measured every other text anew, so the three lists together took a minute. */
it.each(["boxplot", "area", "line"] as const)("%s: no callout measures the other texts again", (kind) => {
  const c = sampleConfig(kind);
  const text = Array.from({ length: 40 }, () => "Wide words here and on ".repeat(2)).join("\n");
  const many = <T>(one: (i: number) => T): T[] => Array.from({ length: 256 }, (_, i) => one(i));
  const cfg = {
    ...c,
    decorations: {
      ...c.decorations,
      callouts: many((i) => ({ text, category: i % c.data.categories.length })),
      bands: many((i) => ({ axis: "y", from: i, to: i + 1, label: text })),
      valueLines: many((i) => ({ mode: "value", value: i / 10, label: text })),
    },
  } as unknown as ChartConfig;
  // Counted, not timed: measuring a text asks a pattern or two of it.
  let asked = 0;
  const real = RegExp.prototype.test;
  vi.spyOn(RegExp.prototype, "test").mockImplementation(function (this: RegExp, s: string) {
    if (String(s).startsWith("Wide words")) asked++;
    return real.call(this, s);
  });
  buildChart(cfg);
  expect(asked).toBeGreaterThan(0);
  expect(asked / (3 * 256)).toBeLessThan(16);
});
