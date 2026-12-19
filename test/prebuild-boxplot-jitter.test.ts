// @vitest-environment jsdom
/**
 * A jittered boxplot draws one dot per observation, so a hostile 1000 x 256 one is refused BEFORE `buildChart`.
 *
 * Its slack was `Infinity` ("cannot reach the bound"), which is true of boxes alone and false of
 * jitter: 262,001 nodes at 1000 x 256, estimate 0 to the pre-build check. Core now prices the dots
 * (`node-estimate.ts`), measured at most 1.44 over the drawn count, so the slack is 1.5.
 * The spy follows `prebuild-refusal.test.ts`: `doMock`, then import.
 */
import { afterAll, beforeAll, describe, expect, it, vi } from "vitest";
import type { ChartConfig } from "../src/core/types";

const built = vi.hoisted(() => [] as number[]);
type Limit = typeof import("../src/render/scene-limit");
type Core = typeof import("../src/core/chart");
let limit: Limit;
let samples: typeof import("../src/core/samples");

beforeAll(async () => {
  vi.resetModules();
  vi.doMock("../src/core/chart", async (importOriginal) => {
    const real = await importOriginal<Core>();
    return {
      ...real,
      buildChart: (config: ChartConfig) => {
        built.push(config.data.categories.length);
        return real.buildChart(config);
      },
    };
  });
  limit = await import("../src/render/scene-limit");
  samples = await import("../src/core/samples");
});
afterAll(() => {
  vi.doUnmock("../src/core/chart");
  vi.resetModules();
});

const boxplot = (C: number, S: number, jitter: boolean): ChartConfig =>
  ({
    kind: "boxplot",
    width: 960,
    height: 540,
    boxplot: jitter ? { jitter: true } : {},
    decorations: { segmentLabels: true, totals: true, valueAxis: true, categoryAxis: true },
    data: {
      categories: Array.from({ length: C }, (_, i) => `G${i}`),
      series: Array.from({ length: S }, (_, k) => ({
        name: `s${k}`,
        values: Array.from({ length: C }, (_, i) => ((i * 7 + k * 13) % 97) + 1),
      })),
    },
  }) as unknown as ChartConfig;

describe("the pre-build check of a jittered boxplot", () => {
  it("refuses 1000 x 256 with jitter before buildChart runs", () => {
    built.length = 0;
    expect(() => limit.buildStoredScene(boxplot(1000, 256, true))).toThrow(limit.SceneTooLargeError);
    expect(built, "buildChart ran for a config the estimate should have refused").toEqual([]);
  });

  it("still builds the sample boxplot and a 200 x 6 jittered one", () => {
    built.length = 0;
    limit.buildStoredScene(samples.sampleConfig("boxplot"));
    limit.buildStoredScene(boxplot(200, 6, true));
    expect(built).toHaveLength(2);
  });

  it("holds the boxplot slack at 1.5", () => {
    expect(limit.PREBUILD_SLACK.boxplot).toBe(1.5);
  });
});
