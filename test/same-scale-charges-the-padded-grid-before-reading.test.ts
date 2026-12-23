// @vitest-environment jsdom
import { afterAll, beforeEach, describe, expect, it, vi } from "vitest";
import type { ChartConfig } from "../src/core/types";
import { paddedGridCells } from "../src/core/node-estimate";
import { SAME_SCALE_CELL_BUDGET } from "../src/taskpane/same-scale";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * SAME SCALE CHARGES EVERY CHART'S PADDED GRID BEFORE IT READS THE CHART, WHATEVER THE READ ANSWERS.
 *
 * `normalizeData` pads every series to the category count, so a 16 KB tag of 4,096 empty categories and 256 series
 * is 1,048,576 cells of work in `valueExtent` (0.2 s) and in the build (0.9 s), though it holds no value, or one. The
 * node budget never saw it: a chart with no value axis (a pie) added nothing, and one with a single value was priced
 * by its filled cells, so 39 of them fit and took 33.6 s; about 4,200 pies fit the 64 MiB scan and took 14 minutes.
 * The run is now refused at the chart whose grid passes `SAME_SCALE_CELL_BUDGET`, before `valueExtent` is asked of
 * it. Counted by calls, never the clock.
 */
const host = { scan: null as unknown, redraws: [] as unknown[][], extents: 0 };

vi.mock("../src/render/powerpoint", async (importOriginal) => {
  const real = await importOriginal<typeof import("../src/render/powerpoint")>();
  return {
    ...real,
    updateChartsInSlides: async (items: unknown[]) => {
      // CHANGED: Same scale hands the renderer ONE CHART PER CALL (each in a context of its own), so the calls are gathered into the one list
      // this test reads: what it asserts is which charts were handed over, not how many calls it took.
      if (host.redraws.length) host.redraws[0].push(...items);
      else host.redraws.push([...items]);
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

/** 4,096 blank categories and 256 series, the first holding `filled` values: 1,048,576 cells in 16 KB. */
const sparse = (kind: ChartConfig["kind"], filled: number): ChartConfig =>
  ({
    kind,
    data: {
      categories: Array.from({ length: 4096 }, () => ""),
      series: Array.from({ length: 256 }, (_, i) => ({
        values: i === 0 ? Array.from({ length: filled }, () => 5) : [],
      })),
    },
  }) as ChartConfig;
const small = (kind: ChartConfig["kind"], i: number): ChartConfig => ({
  kind,
  title: `S-${i}`,
  width: 400,
  height: 260,
  data: {
    categories: ["a", "b", "c", "d"],
    series: [
      { name: "x", values: [1, 2, 3, 4] },
      { name: "y", values: [4, 3, 2, 1] },
    ],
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
const noteText = () => $("host-note").textContent ?? "";
async function sameScale(cfgs: ChartConfig[]) {
  host.scan = scanOf(cfgs);
  installHost([makeSlide("s1")]);
  await bootPane();
  $("same-scale").click();
  for (let i = 0; i < 600 && !/Too many chart shapes|Same scale|Failed|stop here/i.test(noteText()); i++)
    await sleep(10);
}

describe("the padded grid of a chart", () => {
  it("is the categories times the series, each cut where normalizeData cuts it, and 0 for a config with no grid", () => {
    expect(paddedGridCells(sparse("pie", 0))).toBe(4096 * 256);
    expect(
      paddedGridCells({ kind: "pie", data: { categories: new Array(9000), series: new Array(900) } } as never),
    ).toBe(4096 * 256);
    expect(paddedGridCells(small("clustered", 0))).toBe(8);
    expect(paddedGridCells({ kind: "pie" } as never)).toBe(0);
    expect(paddedGridCells(null as never)).toBe(0);
  });
});

describe("Same scale over charts that are mostly padding", () => {
  it("refuses a deck of valueless pies at the second one, and reads one at most", async () => {
    await sameScale(Array.from({ length: 10 }, () => sparse("pie", 0)));
    expect(noteText()).toMatch(/Too many chart shapes/);
    expect(host.extents, "valueExtent is not asked of a chart that passes the budget").toBeLessThanOrEqual(1);
    expect(host.redraws).toHaveLength(0);
  });

  it("refuses a deck of clustered charts holding one value each, which the node estimate prices at 52,832", async () => {
    await sameScale(Array.from({ length: 39 }, () => sparse("clustered", 1)));
    expect(noteText()).toMatch(/Too many chart shapes/);
    expect(host.extents).toBeLessThanOrEqual(1);
    expect(host.redraws).toHaveLength(0);
  });

  it("keeps a budget of one full grid, and still takes a deck of ordinary charts and pies of any number", async () => {
    expect(SAME_SCALE_CELL_BUDGET).toBeGreaterThanOrEqual(4096 * 256);
    const deck = [
      ...Array.from({ length: 300 }, (_, i) => small("pie", i)),
      ...Array.from({ length: 5 }, (_, i) => small("clustered", i)),
    ];
    await sameScale(deck);
    expect(noteText()).not.toMatch(/Too many chart shapes/);
    expect(host.extents).toBe(305);
    expect(host.redraws).toHaveLength(1);
  });
});
