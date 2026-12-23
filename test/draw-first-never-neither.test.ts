// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import {
  CHART_TAG,
  listChartsInDeck,
  updateChartInSlide,
  updateChartsInSlides,
  untouchedOf,
} from "../src/render/powerpoint";
import { insertSceneIntoSlide } from "../src/render/powerpoint";
import {
  faults,
  failSyncsOn,
  installHost,
  makeSlide,
  resetDrawBatchCount,
  trips,
  type FakeShape,
} from "./helpers/office-host";

/**
 * THE SLIDE HOLDS THE OLD CHART WHOLE, OR THE NEW ONE WHOLE, OR BOTH WITH A NOTE: NEVER NEITHER.
 *
 * A redraw draws the new chart beside the old one and deletes the old one last (`render/draw-first.ts`). Whatever single fault the host
 * throws at it, at whichever sync, the slide must still hold a chart, and a redraw that fails before the old chart is touched says so
 * (`untouchedOf`) and leaves the slide exactly as it was. Faults: a refused sync at every sync number of the run, a draw batch answered
 * and never landed, a closing sync refused, grouping refused, config tags refused; for Update and for Same scale (two charts).
 */
afterEach(() => {
  failSyncsOn.clear();
  faults.loseDrawBatches = [];
  faults.closingSyncRefused = false;
  faults.refuseGroups = 0;
  faults.refuseTagNames = [];
  vi.resetModules();
});

const charts = (slide: { created: FakeShape[] }) =>
  slide.created.filter((s) => !s.deleted && s.tagStore.has(CHART_TAG));
const live = (slide: { created: FakeShape[] }) => slide.created.filter((s) => !s.deleted).length;

async function oneChart(n = 1) {
  const slides = [makeSlide("s1")];
  installHost(slides, [], slides[0]);
  const cfgs: any[] = [];
  for (let i = 0; i < n; i++) {
    const cfg: any = JSON.parse(JSON.stringify(sampleConfig("clustered")));
    cfg.title = `T${i}`;
    cfgs.push(cfg);
    await insertSceneIntoSlide(buildChart(cfg), {
      tagData: JSON.stringify(cfg),
      slideId: "s1",
      left: 20 + i * 300,
      top: 40,
    });
  }
  const found = (await listChartsInDeck()).charts.map((c) => c.target);
  return { slide: slides[0], cfgs, targets: found };
}
const edited = (cfg: any) => ({ ...cfg, title: cfg.title + "!", width: (cfg.width ?? 480) - 40 });

describe("Update: a sync refused anywhere never leaves the slide without its chart", () => {
  it("every sync of the redraw, one at a time", async () => {
    const bad: string[] = [];
    let untouched = 0;
    for (let k = 1; k <= 45; k++) {
      failSyncsOn.clear();
      const { slide, cfgs, targets } = await oneChart();
      const before = live(slide);
      failSyncsOn.add(trips.syncs + k);
      resetDrawBatchCount();
      const next = edited(cfgs[0]);
      let err: unknown;
      await updateChartInSlide(buildChart(next), targets[0], { tagData: JSON.stringify(next) }).catch(
        (e: unknown) => (err = e),
      );
      failSyncsOn.clear();
      if (charts(slide).length < 1) bad.push(`sync ${k}: no chart left on the slide`);
      if (untouchedOf(err)) {
        untouched++;
        if (live(slide) !== before)
          bad.push(`sync ${k}: said untouched but the slide holds ${live(slide)} shapes, was ${before}`);
      }
    }
    expect(bad).toEqual([]);
    expect(untouched, "set-up: no sync cut the draw before the delete").toBeGreaterThan(1);
  }, 120000);

  it("a draw batch answered and never landed is repaired once; two of them leave the old chart untouched", async () => {
    for (const lost of [[1], [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12]]) {
      const { slide, cfgs, targets } = await oneChart();
      const before = live(slide);
      resetDrawBatchCount();
      faults.loseDrawBatches = lost;
      const next = edited(cfgs[0]);
      let err: unknown;
      await updateChartInSlide(buildChart(next), targets[0], { tagData: JSON.stringify(next) }).catch(
        (e: unknown) => (err = e),
      );
      expect(charts(slide).length, `lost ${lost}: no chart left`).toBeGreaterThanOrEqual(1);
      if (lost.length === 1) expect(err, "one lost batch is repaired").toBeUndefined();
      else {
        expect(untouchedOf(err), "a chart that is not whole twice leaves the old one untouched").toBeTruthy();
        expect(live(slide)).toBe(before);
      }
    }
  }, 60000);

  for (const [name, set] of [
    ["the closing sync refused", () => (faults.closingSyncRefused = "writes" as never)],
    ["grouping refused", () => (faults.refuseGroups = 100000)],
    ["config tags refused", () => (faults.refuseTagNames = ["POWERCHART_CONFIG"])],
  ] as const) {
    it(`${name}: a chart is on the slide, and a failure says what it left`, async () => {
      const { slide, cfgs, targets } = await oneChart();
      set();
      const next = edited(cfgs[0]);
      let err: unknown;
      const out = await updateChartInSlide(buildChart(next), targets[0], { tagData: JSON.stringify(next) }).catch(
        (e: unknown) => (err = e),
      );
      expect(live(slide), "the slide was left empty").toBeGreaterThan(0);
      if (err) expect(untouchedOf(err) || (err as Error).message, "a failure with nothing said").toBeTruthy();
      else expect(out).toBeTruthy();
    }, 60000);
  }
});

describe("Same scale (two charts, one call each): a failing chart stays, the other goes on", () => {
  it("every sync of the second chart's redraw", async () => {
    const bad: string[] = [];
    for (let k = 1; k <= 45; k++) {
      failSyncsOn.clear();
      const { slide, cfgs, targets } = await oneChart(2);
      const items = cfgs.map((c, i) => {
        const n = edited(c);
        return { scene: buildChart(n), target: targets[i], opts: { tagData: JSON.stringify(n) } };
      });
      // chart A first, on its own, then chart B under the fault
      await updateChartsInSlides([items[0]]);
      failSyncsOn.add(trips.syncs + k);
      const afterA = charts(slide).length;
      let err: unknown;
      await updateChartsInSlides([items[1]], (_i, e) => (err ??= e)).catch((e: unknown) => (err ??= e));
      failSyncsOn.clear();
      if (charts(slide).length < afterA)
        bad.push(`sync ${k}: a chart was lost (had ${afterA}, have ${charts(slide).length})`);
    }
    expect(bad).toEqual([]);
  }, 120000);
});
