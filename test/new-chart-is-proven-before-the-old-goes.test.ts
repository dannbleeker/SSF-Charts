// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import {
  CHART_TAG,
  insertSceneIntoSlide,
  listChartsInDeck,
  untouchedOf,
  updateChartInSlide,
  updateChartsInSlides,
} from "../src/render/powerpoint";
import { _setBatchTimeoutForTest, _setReadbackTimeoutForTest } from "../src/render/host-timing";
import { settleTiming } from "../src/render/draw-first";
import { faults, installHost, makeSlide, resetDrawBatchCount, trips, type FakeShape } from "./helpers/office-host";

/**
 * THE OLD CHART IS DELETED ONLY WHEN A FRESH READ DOES NOT CONTRADICT THE NEW ONE (`render/new-chart-proof.ts`).
 *
 * A redraw used to delete the old chart once the grouping and tag syncs were ANSWERED. Two hosts that answered and did not keep it:
 *  - the addGroup sync answered and the group never landed (`loseDrawBatches`): 40 loose, untagged shapes, the old chart gone;
 *  - the config tag's sync answered, the origin tag's stalled and the host rolled the earlier write back (`writeFates`): one group, no tags.
 * Evidence is positive only: a late listing, a refused read or a short one must not turn a good Update into a failure.
 */
/** A chart is drawn in five batches, so the one sync that groups every chart of an Update is the sixth of one chart, the eleventh of two. */
const GROUP_BATCH = 6;

beforeEach(() => {
  _setBatchTimeoutForTest(60);
  _setReadbackTimeoutForTest(60);
  settleTiming.pauses = [0, 5, 5];
  settleTiming.late = [];
  settleTiming.none = [];
  faults.groupHidesChildren = true;
});

afterEach(() => {
  faults.loseDrawBatches = [];
  faults.lateDrawBatches = [];
  faults.writeFates = [];
  faults.hollowReads = 0;
  faults.readsMissing = 0;
  faults.slideReadsEmpty = null;
  faults.listsEmptyInTheContextThatChangedTheSlide = false;
  faults.groupHidesChildren = false;
  _setBatchTimeoutForTest(45_000);
  _setReadbackTimeoutForTest(90_000);
  settleTiming.pauses = [0, 500, 1000, 2000, 3000, 4000];
  vi.resetModules();
});

const live = (slide: { created: FakeShape[] }) => slide.created.filter((s) => !s.deleted);
/** The shapes on the slide that carry a config tag: one per chart that can be re-opened. */
const configured = (slide: { created: FakeShape[] }) => live(slide).filter((s) => s.tagStore.has(CHART_TAG));
const groups = (slide: { created: FakeShape[] }) => live(slide).filter((s) => s.type === "group");
const clone = <T>(v: T): T => JSON.parse(JSON.stringify(v)) as T;
const edited = (cfg: any) => ({ ...cfg, title: `${cfg.title ?? "T"}!`, width: (cfg.width ?? 480) - 40 });

/** `n` charts, `perSlide` of them to a slide, drawn and found again: the slides and the targets an Update is given. */
async function deck(n: number, o: { slides?: number; group?: boolean } = {}) {
  const slides = Array.from({ length: o.slides ?? 1 }, (_, i) => makeSlide(`s${i + 1}`));
  installHost(slides, [], slides[0]);
  const cfgs: any[] = [];
  for (let i = 0; i < n; i++) {
    const cfg: any = clone(sampleConfig("stacked"));
    cfg.title = `T${i}`;
    cfgs.push(cfg);
    await insertSceneIntoSlide(buildChart(cfg), {
      tagData: JSON.stringify(cfg),
      slideId: `s${(i % slides.length) + 1}`,
      left: 20 + Math.floor(i / slides.length) * 300,
      top: 40,
      ...(o.group === false ? { group: false } : {}),
    });
  }
  const found = (await listChartsInDeck()).charts.map((c) => c.target);
  const items = cfgs.map((c, i) => {
    const next = edited(c);
    return { scene: buildChart(next), target: found[i], opts: { tagData: JSON.stringify(next) } };
  });
  return { slides, items, found };
}

describe("Insert: a group the host answered for and never kept", () => {
  it("is said to be loose shapes, and its anchor is tagged by the settle", async () => {
    const slide = makeSlide("s1");
    installHost([slide], [], slide);
    resetDrawBatchCount();
    faults.loseDrawBatches = [GROUP_BATCH];
    const cfg: any = clone(sampleConfig("stacked"));
    const t = await insertSceneIntoSlide(buildChart(cfg), {
      tagData: JSON.stringify(cfg),
      slideId: "s1",
      left: 20,
      top: 40,
    });
    expect(groups(slide)).toHaveLength(0);
    expect(live(slide)).toHaveLength(40);
    expect(t?.looseShapes, "the 39 shapes no group holds are said").toBe(39);
    expect(t?.looseUngrouped).toBe(true);
    // The target names a shape that IS on the slide, and it carries the config.
    const anchor = live(slide).find((s) => s.id === t?.shapeId);
    expect(anchor, "the pane's target is not on the slide").toBeTruthy();
    expect(anchor!.tagStore.has(CHART_TAG)).toBe(true);
    expect(t?.lost).toBeUndefined();
  });

  it("a group the host shows late is a good Insert, not loose shapes", async () => {
    const slide = makeSlide("s1");
    installHost([slide], [], slide);
    resetDrawBatchCount();
    faults.lateDrawBatches = [{ batch: GROUP_BATCH, syncs: 3 }];
    const cfg: any = clone(sampleConfig("stacked"));
    const t = await insertSceneIntoSlide(buildChart(cfg), {
      tagData: JSON.stringify(cfg),
      slideId: "s1",
      left: 20,
      top: 40,
    });
    expect(t?.looseShapes).toBeUndefined();
    expect(groups(slide)).toHaveLength(1);
  });
});

describe("Update: the addGroup sync answered and the group never landed", () => {
  for (const [charts, slidesN] of [
    [1, 1],
    [2, 1],
    [2, 2],
  ] as const) {
    it(`${charts} chart(s) on ${slidesN} slide(s): every old chart stays, no loose shape is left, the failure says nothing was changed`, async () => {
      const { slides, items } = await deck(charts, { slides: slidesN });
      const before = slides.map((s) => live(s).length);
      const olds = slides.map((s) => configured(s).map((x) => x.id));
      resetDrawBatchCount();
      faults.loseDrawBatches = [GROUP_BATCH * charts - (charts - 1)];
      let err: unknown;
      await updateChartsInSlides(items).catch((e: unknown) => (err = e));
      expect(err, "no chart landed: the Update fails").toBeTruthy();
      expect(untouchedOf(err), "and says the old chart was not changed").toBeTruthy();
      slides.forEach((s, k) => {
        expect(live(s).length, `slide ${k + 1} holds what it held`).toBe(before[k]);
        expect(configured(s).map((x) => x.id)).toEqual(olds[k]);
      });
    }, 60_000);
  }

  it("a group the host shows late is a good Update, one chart", async () => {
    const { slides, items } = await deck(1);
    resetDrawBatchCount();
    faults.lateDrawBatches = [{ batch: GROUP_BATCH, syncs: 3 }];
    const out = await updateChartsInSlides(items);
    expect(out[0].lost).toBeUndefined();
    expect(configured(slides[0])).toHaveLength(1);
    expect(groups(slides[0])).toHaveLength(1);
  }, 60_000);

  it("a chart the host does not group is judged by its anchor: with its config it stays a good Update", async () => {
    const { slides, items } = await deck(1, { group: false });
    const out = await updateChartsInSlides(items);
    expect(out[0].lost).toBeUndefined();
    expect(configured(slides[0])).toHaveLength(1);
  }, 60_000);
});

describe("Update: the config tag was answered, the origin tag stalled, and the earlier write was rolled back", () => {
  const fate = (extra: number) => [
    { nth: 2, fate: "dropped" as const, earlier: 1 },
    ...Array.from({ length: extra }, (_, k) => ({ nth: 3 + k, fate: "dropped" as const })),
  ];

  for (const [charts, slidesN] of [
    [1, 1],
    [2, 1],
    [2, 2],
  ] as const) {
    it(`${charts} chart(s) on ${slidesN} slide(s): the settle writes the config before the old chart goes`, async () => {
      const { slides, items } = await deck(charts, { slides: slidesN });
      faults.writeFates = fate(0);
      const out = await updateChartsInSlides(items);
      for (const t of out) expect(t.lost, "a chart with no config was called done").toBeUndefined();
      // One configured group per chart, and no old one beside it.
      expect(slides.reduce((n, s) => n + configured(s).length, 0)).toBe(charts);
      expect(slides.reduce((n, s) => n + groups(s).length, 0)).toBe(charts);
    }, 60_000);
  }

  it("when the settle cannot write either, the old chart stays and the new group is cleared", async () => {
    const { slides, items } = await deck(1);
    const before = live(slides[0]).length;
    const old = configured(slides[0]).map((x) => x.id);
    faults.writeFates = fate(40);
    let err: unknown;
    await updateChartsInSlides(items).catch((e: unknown) => (err = e));
    expect(err).toBeTruthy();
    expect(untouchedOf(err)).toBeTruthy();
    expect(configured(slides[0]).map((x) => x.id)).toEqual(old);
    expect(live(slides[0]).length).toBe(before);
  }, 60_000);
});

describe("Update: no answer is no evidence", () => {
  for (const [what, arm] of [
    ["a listing that comes back empty (hollowReads)", () => (faults.hollowReads = 6)],
    ["a listing that comes back short (readsMissing)", () => (faults.readsMissing = 2)],
    ["a slide that reads empty (slideReadsEmpty)", () => (faults.slideReadsEmpty = "now")],
    [
      "a listing that is cold in the context that changed the slide",
      () => (faults.listsEmptyInTheContextThatChangedTheSlide = true),
    ],
  ] as const) {
    it(`${what} does not fail an Update that landed`, async () => {
      const { slides, items } = await deck(1);
      arm();
      let err: unknown;
      const out = await updateChartInSlide(items[0].scene, items[0].target, items[0].opts).catch(
        (e: unknown) => (err = e),
      );
      faults.hollowReads = 0;
      faults.readsMissing = 0;
      faults.slideReadsEmpty = null;
      expect(untouchedOf(err), "a read that said nothing failed the Update").toBeUndefined();
      expect(err, "the Update threw").toBeUndefined();
      expect(out).toBeTruthy();
      expect(configured(slides[0]).length).toBeGreaterThanOrEqual(1);
    }, 60_000);
  }
});

describe("an ordinary Update's cost", () => {
  it("costs four contexts and fewer than 30 syncs for a chart's redraw", async () => {
    const { items } = await deck(1);
    const [syncs, contexts] = [trips.syncs, trips.contexts];
    await updateChartsInSlides(items);
    // Resolve, draw the new chart, delete the old one: 3 before the proof; the proof is the fourth.
    expect(trips.contexts - contexts).toBe(4);
    expect(trips.syncs - syncs, "a read per shape would show here").toBeLessThan(30);
  }, 60_000);
});
