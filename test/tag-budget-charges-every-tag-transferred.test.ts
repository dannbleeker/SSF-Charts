// @vitest-environment jsdom
/**
 * The deck scan's and the selection reads' budget charges EVERY tag value the host transferred, at the real 32 MiB
 * tag cap. It charged a chart's config (and a parts list under 2 MiB) only: a shape with a tiny config and 32 MiB
 * parts and origin tags moved 192 MiB, 60 of them 3,840 MiB for a 64 MiB budget, and a shape with an EMPTY config
 * was never charged at all. A 32 MiB tag of repeated bytes is about 32 KB in a .pptx.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { CHART_ORIGIN_TAG, CHART_PARTS_TAG, CHART_TAG, DECK_SCAN_CONFIG_BUDGET } from "../src/render/chart-tags";
import { listChartsInDeck, listChartsInSelection, loadChartFromSelection } from "../src/render/powerpoint";
import { installHost, makeShape, makeSlide, tagValueLoads, trips } from "./helpers/office-host";

afterEach(() => {
  vi.resetModules();
  vi.unstubAllGlobals();
});

const MIB = 1024 * 1024;
const BIG = "1".repeat(32 * MIB);
const ONE_BATCH = 4 * 3 * 32 * MIB;

/** Shapes with a tiny config (or `config`) and hostile 32 MiB parts and origin tags; `seen` records each distinct value asked. */
function hostile(n: number, config: string, seen: Map<string, number>) {
  return Array.from({ length: n }, (_, i) => {
    const s = makeShape("geometric", "rectangle", { left: i, top: i, width: 5, height: 5 });
    s.tagStore.set(CHART_TAG, config);
    s.tagStore.set(CHART_PARTS_TAG, BIG);
    s.tagStore.set(CHART_ORIGIN_TAG, BIG);
    const get = s.tagStore.get.bind(s.tagStore);
    s.tagStore.get = (k: string) => {
      const v = get(k);
      if (v && k !== CHART_TAG) seen.set(`${i}|${k}`, v.length);
      return v;
    };
    return s;
  });
}

describe("the tag budget charges every tag a read transfers", () => {
  it("deck scan: 60 shapes with a tiny config and 32 MiB parts and origin tags stay within budget + one batch", async () => {
    const seen = new Map<string, number>();
    const bytes = () => [...seen.values()].reduce((a, b) => a + b, 0);
    const slide = makeSlide("s1");
    for (const s of hostile(60, '{"v":1}', seen)) slide.created.push(s);
    installHost([slide], [], slide);
    const r = await listChartsInDeck();
    expect(bytes()).toBeLessThanOrEqual(DECK_SCAN_CONFIG_BUDGET + ONE_BATCH);
    // Not called absent: the charts it could not read are counted.
    expect(r.charts.length + (r.overBudget ?? 0)).toBe(60);
    expect(r.overBudget).toBeGreaterThan(0);
  }, 120000);

  it("selection (Same Scale): the same bound, and the shapes left out are counted", async () => {
    const seen = new Map<string, number>();
    const bytes = () => [...seen.values()].reduce((a, b) => a + b, 0);
    const slide = makeSlide("s1");
    installHost([slide], hostile(60, '{"v":1}', seen));
    const r = await listChartsInSelection();
    expect(bytes()).toBeLessThanOrEqual(DECK_SCAN_CONFIG_BUDGET + ONE_BATCH);
    expect(r.charts.length + r.overBudget).toBe(60);
    expect(r.overBudget).toBeGreaterThan(0);
  }, 120000);

  it("Ctrl+A over 40 shapes with 32 MiB parts and origin tags is refused on their keys, and moves no tag value", async () => {
    // It read at most one shape past the budget until 2026-12-24; several charts selected are now refused before any value is asked.
    const seen = new Map<string, number>();
    installHost([makeSlide("s1")], hostile(40, "", seen));
    await expect(loadChartFromSelection()).rejects.toThrow(/40 charts are selected/);
    expect(seen.size).toBe(0);
  }, 120000);

  it("one selected shape whose tags pass the budget says it is too large to read", async () => {
    const shapes = hostile(1, BIG, new Map());
    installHost([makeSlide("s1")], shapes);
    await expect(loadChartFromSelection()).rejects.toThrow(/too large to read/);
  }, 120000);

  it("a selection whose slide id cannot be resolved asks for no tag value at all", async () => {
    const slide = makeSlide("s1");
    const shapes = Array.from({ length: 30 }, (_, i) => {
      const s = makeShape("geometric", "rectangle", { left: 10 + i, top: 10, width: 50, height: 50 });
      s.tagStore.set(CHART_TAG, '{"kind":"clustered"}');
      return s;
    });
    // The selected slide is one the deck does not list, so no target can be built for any of them.
    installHost([slide], shapes, makeSlide("zzz"), (v) => v !== "1.8");
    tagValueLoads.length = 0;
    expect(await loadChartFromSelection()).toBeNull();
    expect((await listChartsInSelection()).charts).toHaveLength(0);
    expect(tagValueLoads.filter((k) => k === CHART_TAG)).toHaveLength(0);
  });

  it("100 slides of one ordinary chart each are scanned in a bounded number of syncs, every chart found", async () => {
    const slides = Array.from({ length: 100 }, (_, n) => {
      const slide = makeSlide(`d${n}`);
      const c = makeShape("geometric", "rectangle", { left: 100, top: 100, width: 50, height: 50 });
      c.tagStore.set(CHART_TAG, '{"kind":"clustered"}');
      slide.created.push(c);
      return slide;
    });
    installHost(slides, [], slides[0], (v) => v !== "1.8");
    trips.syncs = 0;
    const scan = await listChartsInDeck();
    expect(scan.charts).toHaveLength(100);
    // Two a page of 20 and the counts: one before the first page, one after the last (a slide may have come in meanwhile).
    expect(trips.syncs).toBeLessThanOrEqual(18);
  });
});
