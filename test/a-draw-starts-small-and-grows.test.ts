// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";
import { setTracing, traceLog } from "../src/core/trace";
import { _setBatchTimeoutForTest } from "../src/render/host-timing";
import { slideDrawRate } from "../src/render/run-state";
import {
  FIRST_BATCH,
  GROWTH_STEP,
  KNOWN_START_MAX,
  MIN_BATCH,
  RATE_MARGIN,
  TARGET_SYNC_MS,
  nextBatchSize,
  sizeForRate,
  startBatchSize,
} from "../src/render/batch-pace";
import { faults, hostSlideSize, installHost, makeSlide, type FakeSlide } from "./helpers/office-host";

/**
 * A DRAW STARTS SMALL AND GROWS, SO IT SURVIVES A CROWDED SLIDE.
 *
 * Real PowerPoint for the web, 2026-12-23 (traces f4, g1, el, tb, k1, z1): ten shapes take 3 to 7 s on an empty slide and 15 to 30 s on a
 * slide of 60 to 120 shapes, and several times the FIRST batch of ten never answered within the 45 s limit (a table of 23 shapes on a
 * slide of about 100, twice; chart B1, twice; a redraw), so the draw failed before the rule that halves after a slow batch could act.
 *
 * The fake host here costs a sync `shapes handed x PER_SHAPE_MS x shapes on the slide`, as the real one grows with what is there, and
 * never answers one that would take 45 s. Today's first batch of ten on a crowded slide is such a sync; the first batch of three is not.
 */
const PER_SHAPE_MS = 40;
const LIMIT_MS = 45_000;

afterEach(() => {
  vi.restoreAllMocks();
  faults.groupHidesChildren = false;
  _setBatchTimeoutForTest(45_000);
  setTracing(false);
});

const clone = <T>(v: T): T => JSON.parse(JSON.stringify(v));
const liveShapes = (slide: FakeSlide): number =>
  slide.created.filter((s) => !s.deleted && s.type !== "group").length - slide.pending.length;

type Mode = "crowded" | "fast" | "silent" | "slow-writes";

interface Host {
  slide: FakeSlide;
  /** The shapes handed to each draw sync, in order. */
  sizes: number[];
  /** Milliseconds of virtual time the longest draw sync took. */
  longest: () => number;
  /** From now on a sync costs time (and may never answer). */
  costly: (mode: Mode) => void;
}

async function host(): Promise<Host> {
  const slide = makeSlide("s1");
  const ctx = installHost([slide], [], slide) as { sync: <T>(v?: T) => Promise<T> };
  faults.groupHidesChildren = true;
  hostSlideSize.cx = 12192000;
  hostSlideSize.cy = 6858000;
  const R = await import("../src/render/powerpoint");
  R._resetSlideSizeCache();
  let virtual = 0;
  const realNow = Date.now.bind(Date);
  const t0 = realNow();
  vi.spyOn(Date, "now").mockImplementation(() => t0 + virtual);
  const sizes: number[] = [];
  let mode: Mode | undefined;
  let longest = 0;
  const real = ctx.sync.bind(ctx);
  ctx.sync = async <T>(v?: T) => {
    const handed = slide.pending.length;
    const onSlide = liveShapes(slide);
    const out = real(v);
    // Writes to shapes already on the slide hand over no new shape: every sync costs the same, whatever it carries.
    if (mode === "slow-writes") {
      virtual += 9_000;
      return out;
    }
    if (!handed || !mode) return out;
    sizes.push(handed);
    if (mode === "silent") return out.then(() => new Promise<T>(() => {}));
    const ms = mode === "fast" ? 300 : handed * PER_SHAPE_MS * Math.max(1, onSlide);
    longest = Math.max(longest, ms);
    // The host takes a sync of 45 s or more and never answers it (the shapes may still land).
    if (ms >= LIMIT_MS) return out.then(() => new Promise<T>(() => {}));
    virtual += ms;
    return out;
  };
  return { slide, sizes, longest: () => longest, costly: (m) => void (mode = m) };
}

async function insertStacked(title: string): Promise<{ error?: unknown }> {
  const R = await import("../src/render/powerpoint");
  const cfg = clone(sampleConfig("stacked")) as ChartConfig;
  cfg.title = title;
  try {
    await R.insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), left: 20, top: 20, slideId: "s1" });
    return {};
  } catch (error) {
    return { error };
  }
}

/** A slide of about 120 shapes, drawn before the host is given a cost. */
async function crowd(h: Host): Promise<void> {
  for (const t of ["A", "B", "C"]) expect((await insertStacked(t)).error).toBeUndefined();
  expect(liveShapes(h.slide)).toBeGreaterThanOrEqual(100);
  // What the crowding draws measured (fast, before the slide was this full) is the past: the draw under test knows nothing of this slide.
  slideDrawRate.clear();
}

describe("a draw onto a crowded slide", () => {
  it("lands: the first sync is small, so it is not the one the host never answers", async () => {
    const h = await host();
    await crowd(h);
    h.costly("crowded");
    _setBatchTimeoutForTest(150);
    const before = liveShapes(h.slide);
    const { error } = await insertStacked("D");
    // Ten shapes at about 5 s each would be 48 s: never answered. Three are 14 s, and the size follows what that took.
    expect(error, String(error)).toBeUndefined();
    expect(h.sizes[0]).toBeLessThanOrEqual(FIRST_BATCH);
    expect(Math.max(...h.sizes)).toBeLessThanOrEqual(FIRST_BATCH);
    expect(h.longest()).toBeLessThan(LIMIT_MS / 2);
    expect(liveShapes(h.slide) - before, "every shape of the 40-shape chart is on the slide").toBe(40);
  }, 120_000);

  it("a second draw on the same slide starts from what the first measured, not from three", async () => {
    const h = await host();
    await crowd(h);
    h.costly("crowded");
    _setBatchTimeoutForTest(150);
    expect((await insertStacked("D")).error).toBeUndefined();
    const first = h.sizes.length;
    expect((await insertStacked("E")).error).toBeUndefined();
    // About 5 s a shape: the size that takes 10 s with room to spare is two, and a second chart starts there.
    expect(h.sizes[first]).toBe(MIN_BATCH);
  }, 120_000);
});

describe("a draw onto a fast host", () => {
  it("CONTROL: grows to ten, and costs at most two syncs more than ten a sync", async () => {
    const h = await host();
    h.costly("fast");
    const { error } = await insertStacked("A");
    expect(error, String(error)).toBeUndefined();
    const total = h.sizes.reduce((a, n) => a + n, 0);
    expect(h.sizes[0]).toBe(FIRST_BATCH);
    expect(h.sizes[1]).toBe(FIRST_BATCH * GROWTH_STEP);
    expect(h.sizes[2]).toBe(10);
    expect(Math.max(...h.sizes), "never above ten").toBe(10);
    expect(h.sizes.length).toBeLessThanOrEqual(Math.ceil(total / 10) + 2);
  }, 120_000);

  it("CONTROL: a second draw on a slide measured fast starts at six, not ten: a fast measurement may be stale", async () => {
    const h = await host();
    h.costly("fast");
    expect((await insertStacked("A")).error).toBeUndefined();
    const first = h.sizes.length;
    expect((await insertStacked("B")).error).toBeUndefined();
    expect(h.sizes[first]).toBe(KNOWN_START_MAX);
  }, 120_000);
});

describe("a host that never answers", () => {
  it("CONTROL: ends at the limit, with the same note, at the first sync of three", async () => {
    const h = await host();
    h.costly("silent");
    _setBatchTimeoutForTest(150);
    const { error } = await insertStacked("A");
    expect(String(error)).toMatch(/PowerPoint did not respond while drawing shapes 1-3 of 40/);
    expect(h.sizes, "the draw stopped at the first sync").toHaveLength(1);
  }, 120_000);
});

describe("an in-place write on a slow host", () => {
  async function inPlaceSyncs(mode: "fast" | "slow-writes"): Promise<number> {
    const h = await host();
    h.costly("fast");
    expect((await insertStacked("A")).error).toBeUndefined();
    const R = await import("../src/render/powerpoint");
    const target = (await R.listChartsInDeck()).charts[0].target;
    const from = clone(sampleConfig("stacked")) as ChartConfig;
    from.title = "A";
    const to = clone(from);
    for (const s of to.data.series) s.values = s.values.map((v) => Math.round((v ?? 0) * 0.8));
    h.costly(mode);
    setTracing(true);
    await R.updateChartsInSlides([{ scene: buildChart(to), target, opts: { tagData: JSON.stringify(to) } }]);
    const line = traceLog().entries.find((e) => e.message === "updated only the shapes that changed");
    expect(line, "the update went in place").toBeTruthy();
    return Number((line!.data as { syncs: number }).syncs);
  }

  it("CONTROL: a fast host takes at most three syncs more than six a sync", async () => {
    const syncs = await inPlaceSyncs("fast");
    expect(syncs).toBeGreaterThan(0);
    expect(syncs).toBeLessThanOrEqual(Math.ceil(34 / 6) + 3);
  }, 120_000);

  it("a sync of 9 s sends two shapes a sync after the first three, not six", async () => {
    const syncs = await inPlaceSyncs("slow-writes");
    // 34 changed shapes: three, then two at a time is 17 syncs and the tags; six at a time would be 6 or 7.
    expect(syncs).toBeGreaterThanOrEqual(15);
  }, 120_000);
});

describe("the size rule", () => {
  it("starts at three, and at the ceiling when the ceiling is lower", () => {
    expect(startBatchSize(undefined, 10)).toBe(3);
    expect(startBatchSize("(visible)", 10)).toBe(3);
    expect(startBatchSize(undefined, 2)).toBe(2);
  });

  it("fits the batch to the time per shape: ten at 0.3 s, five at 1.3 s, the floor at 4 s", () => {
    expect(sizeForRate(300, 10)).toBe(10);
    expect(sizeForRate(1300, 10)).toBe(Math.floor(TARGET_SYNC_MS / (1300 * RATE_MARGIN)));
    expect(sizeForRate(4000, 10)).toBe(MIN_BATCH);
    expect(sizeForRate(0, 10)).toBe(10);
  });

  it("shrinks at once and grows by at most three times, never over the ceiling", () => {
    expect(nextBatchSize(10, 10, 29_000, 10)).toBe(MIN_BATCH);
    expect(nextBatchSize(3, 3, 900, 10)).toBe(9);
    expect(nextBatchSize(9, 9, 900, 10)).toBe(10);
    expect(nextBatchSize(3, 3, 900, 6)).toBe(6);
  });
});
