// @vitest-environment jsdom
/**
 * The listing taken behind an Update's delete says which of the old chart's shapes the host really took. An EMPTY one (the
 * slide read came back with nothing, though the old anchor was there a moment ago) counted as "none left", so a host that
 * ignored the delete got "Done." with the old chart under the new one. A listing that cannot be the whole slide clears
 * nothing: the update says the old chart's shapes may still be there. A truthful listing, including the empty one of a slide
 * that held only the chart, stays silent.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { faults, hostSlideSize, installHost, makeSlide } from "./helpers/office-host";
import { bootPane } from "./helpers/pane-boot";

afterEach(() => {
  vi.resetModules();
});

async function update(arm: () => void) {
  const slides = [makeSlide("s1")];
  installHost(slides, [], slides[0]);
  hostSlideSize.cx = 12192000;
  hostSlideSize.cy = 6858000;
  await bootPane();
  const R = await import("../src/render/powerpoint");
  R._resetSlideSizeCache();
  const cfg = JSON.parse(JSON.stringify(sampleConfig("combo")));
  cfg.title = "A";
  await R.insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), slideId: "s1", left: 30, top: 30 });
  const found = (await R.listChartsInDeck()).charts[0];
  const before = slides[0].created.filter((s) => !s.deleted).length;
  const next = JSON.parse(found.configJson);
  next.title = "A2";
  next.width = 400;
  arm();
  const back = await R.updateChartInSlide(buildChart(next), found.target, { tagData: JSON.stringify(next) });
  faults.refuseShapeDelete = false;
  faults.refuseGroups = 0;
  faults.slideReadsEmpty = null;
  return { back, grew: slides[0].created.filter((s) => !s.deleted).length > before };
}

const ignoreDelete = () => {
  faults.refuseShapeDelete = true;
  faults.refuseGroups = 100000;
};

describe("a verifying listing that cannot be the whole slide", () => {
  it("does not clear the delete: an empty read over an ignored delete says the old chart may still be there", async () => {
    const r = await update(() => {
      ignoreDelete();
      faults.slideReadsEmpty = "now";
    });
    expect(r.grew, "precondition: the old chart is under the new one").toBe(true);
    expect(r.back?.leftBehindUnknown ?? r.back?.oldNotRemoved).toBeTruthy();
  }, 60000);

  it("CONTROL: the same ignored delete with a truthful listing still reports what stayed", async () => {
    const r = await update(ignoreDelete);
    expect(r.grew).toBe(true);
    expect(r.back?.oldNotRemoved).toBeGreaterThan(0);
  }, 60000);

  it("CONTROL: a normal Update with a truthful listing says nothing about leftovers", async () => {
    const r = await update(() => {});
    expect(r.grew).toBe(false);
    expect(r.back?.oldNotRemoved).toBeUndefined();
    expect(r.back?.leftBehindUnknown).toBeUndefined();
    expect(r.back?.leftBehind).toBeUndefined();
    expect(r.back?.leftKept).toBeUndefined();
  }, 60000);
});
