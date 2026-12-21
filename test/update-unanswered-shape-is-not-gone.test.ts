// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { faults, hostSlideSize, installHost, makeSlide } from "./helpers/office-host";
import { bootPane } from "./helpers/pane-boot";

/**
 * A SHAPE THE HOST WOULD NOT ANSWER FOR IS NOT A SHAPE THAT IS GONE.
 *
 * The update drops a chart whose shape is not on the slide. A host that refuses the by-id lookup and then the slide's
 * own listing (or whose tags will not queue) never said the shape was gone, and the pane said "That chart is no longer
 * on the slide - insert it again" over a chart nothing had touched: inserting it made a duplicate. Such a chart is
 * unconfirmed (`UpdatedTargets.unconfirmed`): left as it is, with its target, and the pane says to try again.
 */
afterEach(() => {
  vi.resetModules();
  faults.tagsUndefinedOn = 0;
  faults.refuseShapeById = false;
  faults.refuseGroupReadTimes = 0;
  faults.faultShapeCollectionLoad = false;
  faults.refuseGroups = 0;
});
const note = () => document.getElementById("host-note")?.textContent ?? "";
const PNG = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";

async function chartOnSlide(opts: { ungrouped?: boolean; picture?: boolean }) {
  const slides = [makeSlide("s1")];
  installHost(slides, [], slides[0]);
  hostSlideSize.cx = 12192000;
  hostSlideSize.cy = 6858000;
  await bootPane();
  const R = await import("../src/render/powerpoint");
  const U = await import("../src/taskpane/update-chart");
  const { state } = await import("../src/taskpane/pane-state");
  R._resetSlideSizeCache();
  const cfg = { ...JSON.parse(JSON.stringify(sampleConfig("clustered"))), title: "G0", width: 260, height: 180 };
  if (opts.ungrouped) faults.refuseGroups = 100000;
  await R.insertSceneIntoSlide(buildChart(cfg), {
    tagData: JSON.stringify(cfg),
    slideId: "s1",
    left: 20,
    top: 20,
    ...(opts.picture ? { pictureBase64: PNG } : {}),
  });
  faults.refuseGroups = 0;
  const found = (await R.listChartsInDeck()).charts[0];
  state.editTarget = found.target as never;
  const next = { ...cfg, _m: "new" };
  const update = () => U.updateChartOnSlide(next, found.target as never, { width: 260, height: 180 });
  return { R, state, found, update };
}

describe("an update of a chart the host would not answer for", () => {
  for (const ungrouped of [false, true]) {
    it(`does not call a chart whose tags will not queue gone (${ungrouped ? "ungrouped" : "grouped"})`, async () => {
      const { R, state, found, update } = await chartOnSlide({ ungrouped });
      faults.tagsUndefinedOn = 2;
      await update();
      faults.tagsUndefinedOn = 0;
      expect((await R.listChartsInDeck()).charts, "the chart is on the slide").toHaveLength(1);
      expect(note()).not.toMatch(/no longer on the slide|insert it again/i);
      expect(state.editTarget === null || state.editTarget.slideId === found.target.slideId).toBe(true);
    }, 60000);
  }

  // BOTH READS REFUSED, honestly. `refuseShapeById` makes every by-id lookup poison its sync (the shape read), and
  // `faultShapeCollectionLoad` makes the slide's own listing refuse to queue (the re-read that would have recovered
  // the shape): the host answered neither, so the resolve is unanswerable and the chart unconfirmed. A refused GROUP
  // read (`refuseGroupReadTimes`) is not a knob for this: with the fake's error kept inside the sync that queued it
  // it no longer reaches the re-read, which then answers and the update succeeds and redraws. Armed only around the
  // update, so the draw and the checks below read a healthy host.
  for (const picture of [false, true]) {
    it(`does not call a chart whose shape and slide listing were both refused gone (${picture ? "picture" : "grouped"})`, async () => {
      const { R, state, found, update } = await chartOnSlide({ picture });
      faults.refuseShapeById = true;
      faults.faultShapeCollectionLoad = true;
      await update();
      faults.refuseShapeById = false;
      faults.faultShapeCollectionLoad = false;
      expect((await R.listChartsInDeck()).charts, "the chart is on the slide").toHaveLength(1);
      expect(note()).not.toMatch(/no longer on the slide|insert it again/i);
      expect(note(), "the pane said it could not confirm the chart").toMatch(/would not confirm/i);
      expect(state.editTarget, "the pane let go of a chart that is still there").toBe(found.target);
    }, 60000);
  }
});
