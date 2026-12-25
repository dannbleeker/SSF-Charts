// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { faults, hostSlideSize, installHost, makeShape, makeSlide } from "./helpers/office-host";
import { bootPane } from "./helpers/pane-boot";

/**
 * The old chart is deleted LAST now, after the new one is whole, so a Stop never comes after the delete: it comes during the draw, and
 * the note says nothing was changed (every shape of the old chart still on the slide). What a delete that takes only the anchor of an
 * ungrouped chart with no list leaves behind is said by the redraw that finishes: how many of the old chart's other shapes stay.
 */

async function ungroupedChartWithoutAList() {
  const slides = [makeSlide("s1")];
  installHost(slides);
  faults.groupHidesChildren = true;
  hostSlideSize.cx = 12192000;
  hostSlideSize.cy = 6858000;
  const R = await import("../src/render/powerpoint");
  R._resetSlideSizeCache();
  const cfg = JSON.parse(JSON.stringify(sampleConfig("clustered")));
  cfg.title = "A";
  faults.refuseGroups = 100000;
  await R.insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), slideId: "s1", left: 20, top: 20 });
  faults.refuseGroups = 0;
  slides[0].created.push(makeShape("geometric", "rect", { left: 600, top: 400, width: 50, height: 50 }) as never);
  await bootPane();
  for (const sh of slides[0].created as { tagStore?: Map<string, string> }[]) sh.tagStore?.delete("POWERCHART_PARTS");
  const found = (await R.listChartsInDeck()).charts[0];
  const next = JSON.parse(JSON.stringify(cfg));
  next.title = "B";
  next.width = (cfg.width ?? 480) - 20;
  return { slides, target: found.target, next, R };
}

describe("the Stop note after the delete", () => {
  afterEach(() => vi.unstubAllGlobals());

  it("a Stop during the draw leaves the whole old chart, and says nothing was changed", async () => {
    const { slides, target, next, R } = await ungroupedChartWithoutAList();
    const { stopNote } = await import("../src/taskpane/write-turn");
    const old = slides[0].created.filter((x) => !x.deleted);
    const realPush = slides[0].created.push.bind(slides[0].created);
    let n = 0;
    (slides[0].created as unknown as { push: (...a: unknown[]) => number }).push = (...a) => {
      if (++n === 5) R.requestStop();
      return realPush(...(a as never[]));
    };
    let thrown: unknown;
    try {
      await R.updateChartInSlide(buildChart(next), target, { tagData: JSON.stringify(next), shapesPerSync: 3 });
    } catch (e) {
      thrown = e;
    } finally {
      R.resetStop();
    }
    expect(R.isStopped(thrown)).toBe(true);
    expect(R.wreckageOf(thrown), "nothing was deleted, so there is no wreckage of a deleted chart").toBeUndefined();
    expect(
      old.filter((x) => x.deleted),
      "every shape of the old chart is still on the slide",
    ).toEqual([]);
    expect(stopNote(thrown)).toMatch(/^Stopped — nothing was changed: the chart on the slide is as it was\./);
    expect(stopNote(thrown)).not.toMatch(/Undo|removed/);
  }, 60000);

  it("a redraw that finishes says how many of the old chart's other shapes stay", async () => {
    const { target, next, R } = await ungroupedChartWithoutAList();
    const { shapesLeftSentences } = await import("../src/taskpane/failed-draw");
    const done = await R.updateChartInSlide(buildChart(next), target, { tagData: JSON.stringify(next) });
    expect(done?.leftBehind, "the delete took the anchor only: its other shapes stay").toBe(23);
    expect(shapesLeftSentences(done!).join(" ")).toMatch(/23 other old shapes/);
  }, 60000);

  it("is unchanged when the delete took the whole chart", async () => {
    const { stopNote } = await import("../src/taskpane/write-turn");
    expect(stopNote()).toBe("Stopped — anything already drawn was kept.");
  });
});
