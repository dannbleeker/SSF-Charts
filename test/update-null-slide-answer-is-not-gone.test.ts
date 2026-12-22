// @vitest-environment jsdom
/**
 * A slide the host answers null for by id is gone only when the deck's own slide list agrees.
 *
 * The host's resolution of a slide added this session comes and goes (CLAUDE.md). Update read a null answer as "deleted" and
 * returned no chart with nothing said, which the pane prints as "That chart is no longer on the slide" over a chart the deck
 * scan had just listed. A listed slide makes the chart unconfirmed, the honest "could not identify"; a slide the list does
 * not name still reads as gone.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { faults, hostSlideSize, installHost, makeSlide } from "./helpers/office-host";
import { bootPane } from "./helpers/pane-boot";

afterEach(() => {
  vi.resetModules();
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

describe("an update whose slide the host answers null for", () => {
  it("is unconfirmed, not gone, while the deck's slide list names the slide", async () => {
    const { R, found, next } = await chartOnAnAddedSlide();
    faults.newSlideRefusedForFirst = 5;
    const ans: { unconfirmed?: boolean } = {};
    const back = await R.updateChartInSlide(buildChart(next), found.target, { tagData: JSON.stringify(next) }, ans);
    faults.newSlideRefusedForFirst = 0;
    expect(back).toBeNull();
    expect(ans.unconfirmed, "the chart is not gone: the deck lists its slide").toBe(true);
  }, 60000);

  it("CONTROL: is gone, with nothing unconfirmed, when the slide really was deleted", async () => {
    const { R, slides, added, found, next } = await chartOnAnAddedSlide();
    slides.splice(slides.indexOf(added), 1);
    const ans: { unconfirmed?: boolean } = {};
    const back = await R.updateChartInSlide(buildChart(next), found.target, { tagData: JSON.stringify(next) }, ans);
    expect(back).toBeNull();
    expect(ans.unconfirmed).toBeUndefined();
  }, 60000);
});
