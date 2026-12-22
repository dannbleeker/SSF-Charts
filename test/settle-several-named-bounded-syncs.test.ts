// @vitest-environment jsdom
/**
 * With several groups named `PowerChart` on a slide and no id, the settle looks for one that already carries its config. It used to
 * read each group's config value, up to 32 MiB, in a sync of its own and before looking at where the group is: 12 charts on a slide
 * cost 78 syncs, and 400 groups named `PowerChart` cost 402 syncs and 1.68 GB asked for. The look is now two syncs however many
 * charts there are, a value is loaded only for a group in the chart's box, once for the whole run (`settle-values-loaded-once-per-run.test.ts`)
 * and within the run's cap, and a slide with more named groups than the look allows is not looked at.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { drawnChartBox, settleUntaggedCharts } from "../src/render/settle";
import type { ChartConfig } from "../src/core/types";
import { installHost, makeShape, makeSlide, trips } from "./helpers/office-host";

afterEach(() => vi.unstubAllGlobals());

const TAG = "POWERCHART_CONFIG";
const BOX = { left: 100, top: 80, width: 400, height: 300 };

/** A group named `PowerChart`; every read of its config value is counted. */
function named(slide: ReturnType<typeof makeSlide>, reads: { n: number }, at: typeof BOX, config?: string) {
  const s = makeShape("group", undefined, at);
  (s as unknown as { name: string }).name = "PowerChart";
  if (config) s.tagStore.set(TAG, config);
  const get = s.tagStore.get.bind(s.tagStore);
  s.tagStore.get = (k: string) => {
    if (k === TAG) reads.n++;
    return get(k);
  };
  slide.created.push(s);
  return s;
}

async function chartsOnASlide(count: number): Promise<{ syncs: number; settled: boolean }> {
  const R = await import("../src/render/powerpoint");
  const slides = [makeSlide("s1")];
  installHost(slides, [], slides[0]);
  let last: { cfg: ChartConfig; at: { left: number; top: number } } | undefined;
  for (let i = 0; i < count; i++) {
    const cfg = JSON.parse(JSON.stringify(sampleConfig("clustered"))) as ChartConfig;
    (cfg as { title?: string }).title = `Chart ${i}`;
    const at = { left: 20 + (i % 4) * 230, top: 20 + Math.floor(i / 4) * 170 };
    await R.insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), slideId: "s1", ...at } as never);
    last = { cfg, at };
  }
  const { cfg, at } = last!;
  const before = trips.syncs;
  const settled = await settleUntaggedCharts([
    { key: "k", slideId: "s1", tagData: JSON.stringify(cfg), box: drawnChartBox(at, buildChart(cfg)) },
  ]);
  return { syncs: trips.syncs - before, settled: settled.has("k") };
}

describe("several charts named PowerChart on a slide: the look costs a constant number of syncs", () => {
  it("12 charts cost the same as 3, and the chart is found", async () => {
    const few = await chartsOnASlide(3);
    const many = await chartsOnASlide(12);
    expect(many.settled, "the chart that already carries its config is settled").toBe(true);
    expect(few.settled).toBe(true);
    expect(many.syncs, "not one sync per named chart").toBe(few.syncs);
    expect(many.syncs).toBeLessThanOrEqual(4);
  }, 60000);

  it("charts far from the box are never asked for their config value", async () => {
    const slide = makeSlide("s1");
    const reads = { n: 0 };
    for (let i = 0; i < 20; i++) named(slide, reads, { left: 1000 + i, top: 1000, width: 50, height: 50 }, "{}");
    installHost([slide], [], slide);
    const before = trips.syncs;
    const settled = await settleUntaggedCharts([{ key: "k", slideId: "s1", tagData: "{}", box: BOX }]);
    expect(settled.has("k")).toBe(false);
    expect(reads.n, "no value loaded for a group that is not in the chart's box").toBe(0);
    expect(trips.syncs - before).toBeLessThanOrEqual(3);
  });

  it("more named groups than the cap are not looked at: no value loads, no per-shape syncs", async () => {
    for (const n of [401, 600]) {
      const slide = makeSlide("s1");
      const reads = { n: 0 };
      for (let i = 0; i < n; i++) named(slide, reads, BOX, "x".repeat(1024));
      installHost([slide], [], slide);
      const before = trips.syncs;
      const settled = await settleUntaggedCharts([{ key: "k", slideId: "s1", tagData: "{}", box: BOX }]);
      expect(settled.has("k"), `${n} groups`).toBe(false);
      expect(reads.n, `${n} groups: no config value loaded`).toBe(0);
      expect(trips.syncs - before, `${n} groups: a constant number of syncs`).toBeLessThanOrEqual(3);
    }
  });

  it("with many groups in the box the one carrying the config is found, and loading stops at it", async () => {
    const slide = makeSlide("s1");
    const reads = { n: 0 };
    const own = JSON.stringify({ kind: "pie", title: "own" });
    named(slide, reads, BOX, own);
    for (let i = 0; i < 15; i++) named(slide, reads, BOX, JSON.stringify({ kind: "pie", title: `other ${i}` }));
    installHost([slide], [], slide);
    const settled = await settleUntaggedCharts([{ key: "k", slideId: "s1", tagData: own, box: BOX }]);
    expect(settled.has("k"), "the group that carries exactly this config settles it").toBe(true);
    expect(reads.n, "the counter sees the loads").toBeGreaterThan(0);
    expect(reads.n, "it is the first, so it is the only one read").toBeLessThanOrEqual(1);
  });

  it("with the config on the 12th of 16 groups in the box it is found, in a few syncs", async () => {
    const slide = makeSlide("s1");
    const reads = { n: 0 };
    const own = JSON.stringify({ kind: "pie", title: "own" });
    for (let i = 0; i < 16; i++)
      named(slide, reads, BOX, i === 11 ? own : JSON.stringify({ kind: "pie", title: `other ${i}` }));
    installHost([slide], [], slide);
    const before = trips.syncs;
    const settled = await settleUntaggedCharts([{ key: "k", slideId: "s1", tagData: own, box: BOX }]);
    expect(settled.has("k")).toBe(true);
    expect(reads.n, "no group is read twice").toBeLessThanOrEqual(16);
    expect(trips.syncs - before, "batches of 1, 2, 4, 4: not a sync per group").toBeLessThanOrEqual(8);
  });
});
