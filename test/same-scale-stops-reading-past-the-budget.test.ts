// @vitest-environment jsdom
import { afterAll, beforeEach, describe, expect, it, vi } from "vitest";
import type { ChartConfig } from "../src/core/types";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * A DECK PAST SAME SCALE'S BUDGET IS REFUSED AT THE CHART THAT PASSES IT.
 *
 * Every tag was parsed and run through `valueExtent` before the budget was looked at: 31 charts of 2.1 MB of settings
 * were about 16 s of synchronous reading before the refusal. The chart is sized right after it is parsed and the read
 * stops when the running total of the charts that can be built passes the budget. Counted by calls, never the clock.
 */
const host = { scan: null as unknown, redraws: [] as unknown[][], extents: 0 };

vi.mock("../src/render/powerpoint", async (importOriginal) => {
  const real = await importOriginal<typeof import("../src/render/powerpoint")>();
  return {
    ...real,
    updateChartsInSlides: async (items: unknown[]) => {
      host.redraws.push(items);
      throw new Error("stop here");
    },
    listChartsInDeck: async () => host.scan,
  };
});
vi.mock("../src/core/chart", async (importOriginal) => {
  const real = await importOriginal<typeof import("../src/core/chart")>();
  return {
    ...real,
    valueExtent: (...args: Parameters<typeof real.valueExtent>) => {
      host.extents++;
      return real.valueExtent(...args);
    },
  };
});
afterAll(async () => {
  await sleep(250);
});
beforeEach(() => {
  host.redraws = [];
  host.extents = 0;
});

/** 1000 x 20 clustered estimates 172,840 nodes: 12 fit the 2,097,152 budget and the 13th passes it. */
const big = (title: string): ChartConfig => ({
  kind: "clustered",
  title,
  width: 400,
  height: 260,
  data: {
    categories: Array.from({ length: 1000 }, (_, i) => `c${i}`),
    series: Array.from({ length: 20 }, (_, k) => ({
      name: `s${k}`,
      values: Array.from({ length: 1000 }, (_, i) => (i * 7 + k) % 97),
    })),
  },
});
const scanOf = (cfgs: ChartConfig[]) => ({
  charts: cfgs.map((c, i) => ({
    configJson: JSON.stringify(c),
    target: { slideId: "s1", shapeId: `a${i}`, left: 0, top: 0 },
  })),
  unread: 0,
  short: 0,
  tagsUnread: 0,
  slides: 1,
  nested: [],
});

describe("Same scale over a deck past its budget", () => {
  it("stops reading values at the chart that passes it", async () => {
    host.scan = scanOf(Array.from({ length: 30 }, (_, i) => big(`SS-${i}`)));
    installHost([makeSlide("s1")]);
    await bootPane();
    $("same-scale").click();
    for (let i = 0; i < 600 && !/Too many chart shapes/.test($("host-note").textContent ?? ""); i++) await sleep(10);
    expect($("host-note").textContent).toMatch(/Too many chart shapes/);
    expect(host.extents, "13 charts were read, not 30").toBe(13);
    expect(host.redraws).toHaveLength(0);
  });
});
