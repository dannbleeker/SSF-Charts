// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { faults, hostSlideSize, installHost, makeSlide, type FakeSlide } from "./helpers/office-host";

/**
 * A SLOW BATCH SHRINKS THE NEXT ONE.
 *
 * Real PowerPoint for the web, 2026-12-23 (trace t1): batches of ten took 27 s and then passed the 45 s limit on a slide that already
 * held 42 shapes, and the next chart on the same slide took 16.6, 17.8, 20.9, 22.6 s a batch. A slow or crowded slide gets fewer
 * shapes a sync, never fewer than 2. A quick host is not slowed.
 *
 * (This file was "a batch over 12 s halves the next one", with a first batch of ten. A draw now starts at three and the size follows
 * the time per shape the last batch measured (`src/render/batch-pace.ts`; `a-draw-starts-small-and-grows.test.ts` has the rule and
 * the crowded slide), so the sizes asserted here changed: the first is three, not ten, and a 15 s batch of three is five seconds a shape,
 * which fits two, where the old rule halved ten to five to two.)
 */
afterEach(() => {
  vi.restoreAllMocks();
  faults.groupHidesChildren = false;
});

async function draw(secondsPerBatch: number): Promise<number[]> {
  const slides: FakeSlide[] = [makeSlide("s1")];
  const ctx = installHost(slides, [], slides[0]) as { sync: <T>(v?: T) => Promise<T> };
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
  const real = ctx.sync.bind(ctx);
  ctx.sync = async <T>(v?: T) => {
    const handed = slides.reduce((a, s) => a + s.pending.length, 0);
    const out = await real(v);
    if (handed) {
      sizes.push(handed);
      virtual += secondsPerBatch * 1000;
    }
    return out;
  };
  const cfg = JSON.parse(JSON.stringify(sampleConfig("heatmap")));
  cfg.title = "A";
  await R.insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), left: 20, top: 20, slideId: "s1" });
  return sizes;
}

describe("the batch size after a slow batch", () => {
  it("starts at three, then sends two after a batch of 15 s, never under 2, and the shapes all still go", async () => {
    const sizes = await draw(15);
    expect(sizes[0]).toBe(3);
    expect(sizes[1]).toBe(2);
    expect(sizes[2]).toBe(2);
    expect(Math.min(...sizes)).toBeGreaterThanOrEqual(1);
    expect(sizes.slice(1, 6).every((n) => n <= 2)).toBe(true);
    // Every shape of the chart was drawn: only the last sync (the group) may be under two.
    expect(sizes.slice(0, -1).every((n) => n >= 2)).toBe(true);
  }, 120_000);

  it("CONTROL: a quick host (1 s a sync) grows from three to nine to ten", async () => {
    const sizes = await draw(1);
    expect(sizes[0]).toBe(3);
    expect(sizes[1]).toBe(9);
    expect(sizes[2]).toBe(10);
  }, 120_000);
});
