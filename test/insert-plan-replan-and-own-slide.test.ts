import { beforeEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

/**
 * THE TWO PLANS BEHIND THE SLOW-INSERT QUESTION, asserted on their own.
 *
 * `replanIfMoved` answers "is the user somewhere else now?" and makes the plan again only if so; `planOnOwnSlide` plans for a
 * blank slide and makes the picture again only when that slide's size is not the one the first picture was made at. A mutation
 * run left four lines of them alive: the `#suffix` split in `sameSlide`, the `now === null` path, the remade picture, and
 * (in insert-new-chart.ts) the use of it, which the pane tests below this file cover.
 */

const seen = vi.hoisted(() => ({
  slide: [] as (string | null)[],
  placeCalls: 0,
  pictureCalls: [] as { w: number; h: number }[],
  selectionReads: 0,
}));

vi.mock("../src/render/powerpoint", () => ({
  readSelectedSlideId: vi.fn(async () => (seen.slide.length > 1 ? seen.slide.shift()! : (seen.slide[0] ?? null))),
  readInsertSelection: vi.fn(async () => {
    seen.selectionReads++;
    return { bounds: null, empty: true };
  }),
  slideSize: vi.fn(async () => ({ width: 960, height: 540, source: "pageSetup" as const })),
}));
vi.mock("../src/taskpane/chart-picture", () => ({
  chartPicture: vi.fn(async (cfg: ChartConfig) => {
    seen.pictureCalls.push({ w: cfg.width ?? 0, h: cfg.height ?? 0 });
    return { png: `PNG-${cfg.width}x${cfg.height}` };
  }),
}));
vi.mock("../src/taskpane/slide-placement", () => ({
  INSERT_ORIGIN: { left: 60, top: 90 },
  placeOnCurrentSlide: vi.fn(async (base: ChartConfig) => {
    seen.placeCalls++;
    return {
      at: { left: 10, top: 20, width: (base.width ?? 480) / 2, height: (base.height ?? 300) / 2, moved: "beside" },
      occupied: [],
    };
  }),
}));
vi.mock("../src/taskpane/selection-banner", () => ({ deselectShapes: vi.fn(async () => {}) }));
vi.mock("../src/taskpane/guarded-build", () => ({ buildPaneScene: (cfg: ChartConfig) => buildChart(cfg) }));

import { planOnOwnSlide, replanIfMoved } from "../src/taskpane/insert-plan";

const base = (width: number, height: number): ChartConfig => ({
  kind: "clustered",
  width,
  height,
  data: { categories: ["A", "B"], series: [{ name: "S", values: [1, 2] }] },
});

beforeEach(() => {
  seen.slide = [];
  seen.placeCalls = 0;
  seen.pictureCalls = [];
  seen.selectionReads = 0;
});

describe("replanIfMoved", () => {
  it("does nothing, and reads nothing, when the slide was not known when the question opened", async () => {
    seen.slide = ["s2"];
    expect(await replanIfMoved(null, base(480, 300))).toBeUndefined();
    expect(seen.placeCalls).toBe(0);
  });

  it("does nothing when the host will not say which slide is showing now: not knowing is not moving", async () => {
    seen.slide = [null];
    await expect(replanIfMoved("s1", base(480, 300))).resolves.toBeUndefined();
    expect(seen.placeCalls).toBe(0);
    expect(seen.selectionReads).toBe(0);
  });

  it("does nothing when the same slide is showing under another #suffix, which a host may attach to one read and not the other", async () => {
    seen.slide = ["256#1"];
    await expect(replanIfMoved("256#2", base(480, 300))).resolves.toBeUndefined();
    seen.slide = ["256"];
    await expect(replanIfMoved("256#2", base(480, 300))).resolves.toBeUndefined();
    seen.slide = ["256#7"];
    await expect(replanIfMoved("256", base(480, 300))).resolves.toBeUndefined();
    expect(seen.placeCalls, "planned again for the slide it was already on").toBe(0);
  });

  it("plans again, and makes the picture again, for another slide (and a suffix alone does not hide a different id)", async () => {
    seen.slide = ["257#1"];
    const plan = await replanIfMoved("256#1", base(480, 300));
    expect(plan).toBeDefined();
    expect(seen.placeCalls).toBe(1);
    expect(plan!.at).toMatchObject({ left: 10, top: 20, width: 240, height: 150 });
    expect(plan!.cfg).toMatchObject({ width: 240, height: 150 });
    expect(plan!.pic.png).toBe("PNG-240x150");
    expect(seen.pictureCalls).toEqual([{ w: 240, h: 150 }]);
  });
});

describe("planOnOwnSlide", () => {
  it("is the chart at the size asked for, at the origin, with no neighbours, and no picture when the first picture was at that size", async () => {
    const asked = base(480, 300);
    const plan = await planOnOwnSlide(asked, { ...asked });
    expect(plan.at).toMatchObject({ left: 60, top: 90, width: 480, height: 300 });
    expect(plan.occupied).toEqual([]);
    expect(plan.pic, "a picture made again at the size it already was").toBeUndefined();
    expect(seen.pictureCalls).toEqual([]);
  });

  it("makes the picture again when the first one was made at another WIDTH (the crowded slide's)", async () => {
    const plan = await planOnOwnSlide(base(480, 300), base(240, 300));
    expect(plan.pic?.png).toBe("PNG-480x300");
    expect(seen.pictureCalls).toEqual([{ w: 480, h: 300 }]);
  });

  it("makes the picture again when the first one was made at another HEIGHT", async () => {
    const plan = await planOnOwnSlide(base(480, 300), base(480, 150));
    expect(plan.pic?.png).toBe("PNG-480x300");
    expect(seen.pictureCalls).toEqual([{ w: 480, h: 300 }]);
  });

  it("makes it for the config it plans, at the size it plans", async () => {
    const plan = await planOnOwnSlide(base(480, 300), base(100, 100));
    expect(plan.cfg).toMatchObject({ width: 480, height: 300 });
    expect(plan.scene.nodes.length).toBeGreaterThan(0);
    expect(plan.sceneShapes).toBeGreaterThan(0);
  });
});
