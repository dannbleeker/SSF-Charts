// @vitest-environment jsdom
/**
 * A slide missing from the deck's slide list is gone only when the list is WHOLE.
 *
 * `slideIdsListed` read a slide missing from the list as gone without checking the list against the deck's own slide count. A
 * short list (or a count the host did not answer) now answers undefined, so the caller says the chart is unconfirmed, never
 * deleted. The count rides the same sync, and only on the null-answer path.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { faults, hostSlideSize, installHost, makeSlide } from "./helpers/office-host";
import { bootPane } from "./helpers/pane-boot";

afterEach(() => {
  vi.resetModules();
  faults.newSlideRefusedForFirst = 0;
});

type Cfg = ReturnType<typeof sampleConfig>;

async function chartOnAnAddedSlide() {
  const slides = [makeSlide("s1")];
  installHost(slides, [], slides[0]);
  hostSlideSize.cx = 12192000;
  hostSlideSize.cy = 6858000;
  await bootPane();
  const R = await import("../src/render/powerpoint");
  R._resetSlideSizeCache();
  await (globalThis as unknown as { PowerPoint: { run(f: (c: any) => Promise<void>): Promise<void> } }).PowerPoint.run(
    async (c) => {
      c.presentation.slides.add();
      await c.sync();
    },
  );
  const added = slides[slides.length - 1];
  const cfg = JSON.parse(JSON.stringify(sampleConfig("clustered"))) as Cfg;
  cfg.title = "A";
  await R.insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), slideId: added.id, left: 30, top: 30 });
  const found = (await R.listChartsInDeck()).charts.find((c) => c.target.slideId === added.id)!;
  const next = JSON.parse(found.configJson) as Cfg;
  next.title = "A2";
  return { R, slides, added, found, next };
}

describe("slideIdsListed", () => {
  it("a list shorter than the deck's count does not call the missing slide gone", async () => {
    const { R, slides, added, found, next } = await chartOnAnAddedSlide();
    // The slide really is deleted, but the list is short: it is missing from a list that cannot be the whole deck.
    slides.splice(slides.indexOf(added), 1);
    faults.slideListOmits = [slides[0].id];
    const ans: { unconfirmed?: boolean } = {};
    const back = await R.updateChartInSlide(buildChart(next), found.target, { tagData: JSON.stringify(next) }, ans);
    faults.slideListOmits = [];
    expect(back).toBeNull();
    expect(ans.unconfirmed, "a short list shows nothing about the slide").toBe(true);
  }, 60000);

  it("a count the host did not answer does not call the missing slide gone", async () => {
    const { R, slides, added, found, next } = await chartOnAnAddedSlide();
    slides.splice(slides.indexOf(added), 1);
    faults.slideCountUnanswered = true;
    const ans: { unconfirmed?: boolean } = {};
    const back = await R.updateChartInSlide(buildChart(next), found.target, { tagData: JSON.stringify(next) }, ans);
    faults.slideCountUnanswered = false;
    expect(back).toBeNull();
    expect(ans.unconfirmed).toBe(true);
  }, 60000);

  it("CONTROL: a whole list that does not name the slide still reads as gone", async () => {
    const { R, slides, added, found, next } = await chartOnAnAddedSlide();
    slides.splice(slides.indexOf(added), 1);
    const ans: { unconfirmed?: boolean } = {};
    const back = await R.updateChartInSlide(buildChart(next), found.target, { tagData: JSON.stringify(next) }, ans);
    expect(back).toBeNull();
    expect(ans.unconfirmed, "the slide really was deleted").toBeUndefined();
  }, 60000);
});
