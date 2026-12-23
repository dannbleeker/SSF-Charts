// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { faults, hostSlideSize, installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane } from "./helpers/pane-boot";

/**
 * A HOST THAT STOPS ANSWERING CAN LOSE CHANGES IT HAD ALREADY ACKNOWLEDGED.
 *
 * Seen on the real PowerPoint for the web, 2026-12-22, twice in two tries: an Explode whose delete sync answered, and whose listing
 * behind it was whole and did not name the picture. The draw then got no answer for 45 s and PowerPoint crashed ("Sorry, we ran into a
 * problem"). The pane said "The chart was removed and not redrawn. Undo (Ctrl+Z) restores it." and "Up to 35 shapes from the failed
 * draw remain"; every later read listed the picture under its ORIGINAL id and none of the 35 new shapes, and after a refresh the saved
 * file still had the picture, with Undo greyed out. The listing taken before the silence was stale after it.
 *
 * `faults.hostCrashesInDraw` models it: the delete is acknowledged, the draw never answers, and the slide then shows the state from
 * before the delete ("stale") or nothing answers at all ("silent"). The redraw's failure path re-reads the slide after a timeout and
 * decides from THAT read; it does not promise Undo, and says what helps.
 *
 * A redraw now draws FIRST and deletes last, so there is no acknowledged delete before the draw for the host to lose: a draw that never
 * answers leaves the old chart exactly where it was (on a crashed host too), and the note says nothing was changed, never that anything
 * was removed or can be undone, and ends with what helps. The sentences for a delete that the host may have lost stay pinned below
 * (they still word what a delete that came back or went unanswered says).
 */
afterEach(async () => {
  (await import("../src/render/host-timing"))._setBatchTimeoutForTest(45_000);
  vi.unstubAllGlobals();
  faults.hostCrashesInDraw = false;
  faults.refuseShapeDelete = false;
  faults.groupHidesChildren = false;
  (await import("../src/render/host-timing"))._setReadbackTimeoutForTest(45_000);
});

const PNG = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";
const HELP = /refresh the page, then check the slide/;
const UNDO = /Undo \(Ctrl\+Z\)/;

/** Update (a grouped chart) or Explode (a picture chart) through the pane's guard, then the note it printed. */
async function run(o: { picture: boolean; crash: false | "stale" | "silent" }) {
  const slides = [makeSlide("s1")];
  const ctx = installHost(slides, [], slides[0]) as { presentation: { setSelectedSlides(ids: string[]): void } };
  faults.groupHidesChildren = true;
  hostSlideSize.cx = 12192000;
  hostSlideSize.cy = 6858000;
  await bootPane();
  const R = await import("../src/render/powerpoint");
  R._resetSlideSizeCache();
  const cfg = JSON.parse(JSON.stringify(sampleConfig("heatmap")));
  cfg.title = "A";
  if (o.picture) cfg.render = "image";
  const target = (await R.insertSceneIntoSlide(buildChart(cfg), {
    tagData: JSON.stringify(cfg),
    slideId: "s1",
    left: 20,
    top: 20,
    ...(o.picture ? { pictureBase64: PNG } : {}),
  })) as { shapeId: string };
  const sl = slides[0];
  const { createGuard } = await import("../src/taskpane/action-guard");
  const guard = createGuard(document.createElement("button"));
  const anchor = sl.created.find((s) => s.id === target.shapeId)!;
  (await import("../src/render/host-timing"))._setBatchTimeoutForTest(40);
  // A page that answers nothing: every read of the deck gives up as fast as the draw did.
  (await import("../src/render/host-timing"))._setReadbackTimeoutForTest(40);
  faults.hostCrashesInDraw = o.crash;
  if (o.picture) {
    const EX = await import("../src/taskpane/explode");
    ctx.presentation.setSelectedSlides(["s1"]);
    (sl as unknown as { setSelectedShapes(ids: string[]): void }).setSelectedShapes([target.shapeId]);
    await guard(() => EX.doExplode())();
  } else {
    const UP = await import("../src/taskpane/update-chart");
    const next = JSON.parse(JSON.stringify(cfg));
    next.title = "B";
    next.width = (cfg.width ?? 480) - 20;
    await guard(() => UP.updateChartOnSlide(next, target as never, { width: next.width, height: 300 }))();
  }
  return { note: $("host-note").textContent ?? "", anchorStillThere: !anchor.deleted };
}

describe("a redraw whose draw never answered after its delete did", () => {
  for (const picture of [true, false]) {
    const what = picture ? "Explode of a picture chart" : "Update of a grouped chart";

    it(`${what}: the draw never answered, the old chart was never touched, so the note says nothing was changed and promises no Undo`, async () => {
      const { note, anchorStillThere } = await run({ picture, crash: "stale" });
      expect(anchorStillThere, "the old chart is on the slide").toBe(true);
      expect(note).not.toMatch(/was removed and not redrawn/);
      expect(note).not.toMatch(UNDO);
      expect(note).toMatch(/Nothing was changed: the chart on the slide is as it was\./);
      expect(note).toMatch(HELP);
    }, 60000);

    it(`${what}: no later read answers either, and the old chart (never deleted) is not called removed, with no Undo`, async () => {
      const { note, anchorStillThere } = await run({ picture, crash: "silent" });
      expect(anchorStillThere, "nothing deleted the old chart").toBe(true);
      expect(note).not.toMatch(/was removed and not redrawn/);
      expect(note).not.toMatch(UNDO);
      expect(note).toMatch(/Nothing was changed: the chart on the slide is as it was\./);
      expect(note).toMatch(HELP);
    }, 60000);

    it(`${what}, control: a host that is not stalled says what it always did, and no refresh advice`, async () => {
      const { note } = await run({ picture, crash: false });
      expect(note).not.toMatch(HELP);
      expect(note).not.toMatch(/stopped answering/);
    }, 60000);
  }
});

describe("the same stall when the host keeps everything it acknowledged", () => {
  it("a draw that never answers is no wreckage: the old chart is whole and the failure says so", async () => {
    // Control: the draw is silent and every acknowledged change stands.
    const slides = [makeSlide("s1")];
    installHost(slides, [], slides[0]);
    hostSlideSize.cx = 12192000;
    hostSlideSize.cy = 6858000;
    const R = await import("../src/render/powerpoint");
    R._resetSlideSizeCache();
    const cfg = JSON.parse(JSON.stringify(sampleConfig("heatmap")));
    cfg.title = "A";
    const t0 = (await R.insertSceneIntoSlide(buildChart(cfg), {
      tagData: JSON.stringify(cfg),
      slideId: "s1",
      left: 20,
      top: 20,
    })) as { shapeId: string };
    const before = slides[0].created.filter((x) => !x.deleted);
    (await import("../src/render/host-timing"))._setBatchTimeoutForTest(40);
    faults.hostCrashesInDraw = "kept";
    const next = JSON.parse(JSON.stringify(cfg));
    next.title = "B";
    next.width = (cfg.width ?? 480) - 20;
    const err = await R.updateChartInSlide(buildChart(next), t0 as never, { tagData: JSON.stringify(next) }).then(
      () => undefined,
      (e: unknown) => e,
    );
    const { wreckageOf, untouchedOf } = await import("../src/render/run-state");
    expect(wreckageOf(err), "no wreckage: nothing of the old chart was deleted").toBeUndefined();
    expect(untouchedOf(err), "the failure says the old chart was left alone").toBeDefined();
    expect(
      before.filter((x) => x.deleted),
      "every shape of the old chart is still on the slide",
    ).toEqual([]);
    const { untouchedSentences } = await import("../src/taskpane/failed-draw");
    const said = untouchedSentences(err).join(" ");
    expect(said).toMatch(/^Nothing was changed: the chart on the slide is as it was\./);
    expect(said).not.toMatch(UNDO);
  }, 60000);
});

describe("what a stall's note says, sentence by sentence", () => {
  it("every lead says what is known of the old chart, none promises Undo, each ends with what helps; a Stop is worded alike", async () => {
    const { chartGoneSentences } = await import("../src/taskpane/failed-draw");
    const base = { slideId: "s1", at: { left: 0, top: 0 }, strayIds: [], hostTimedOut: true as const };
    const cases = [
      [{}, /was removed and not redrawn/],
      [{ oldNotRemoved: 3, oldNoneRemoved: true as const }, /did not remove the old one: it is still on the slide/],
      [{ oldNotRemoved: 2 }, /removed only part of the old chart/],
      [{ oldNotRemoved: 2, oldUnconfirmed: true as const }, /At least 2 shape/],
      [{ oldUnconfirmed: true as const }, /did not confirm the old chart was removed/],
    ] as const;
    for (const [extra, lead] of cases)
      for (const stopped of [false, true]) {
        const said = chartGoneSentences({ ...base, ...extra }, stopped).join(" ");
        expect(said).toMatch(lead);
        expect(said).not.toMatch(UNDO);
        expect(said).toMatch(HELP);
        expect(said.startsWith("Stopped.")).toBe(stopped);
      }
    // Control: without a timeout every one of them still promises Undo where it always did.
    expect(chartGoneSentences({ ...base, hostTimedOut: undefined }, false).join(" ")).toMatch(UNDO);
  });

  it("a deck-wide run says its stalled charts apart, without Undo, and what helps once", async () => {
    const { failedChartsSentences } = await import("../src/taskpane/failed-draw");
    const w = (x: object) => ({
      slideId: "s1",
      at: { left: 0, top: 0 },
      strayIds: [],
      hostTimedOut: true as const,
      ...x,
    });
    const said = failedChartsSentences([
      w({}),
      w({ oldUnconfirmed: true }),
      w({ oldNotRemoved: 2, oldNoneRemoved: true }),
    ]).join(" ");
    expect(said).not.toMatch(UNDO);
    expect(said.match(/refresh the page/g)).toHaveLength(1);
    expect(said).toMatch(/1 chart was removed and not redrawn/);
    expect(said).toMatch(/may still be on the slide/);
    // Control: charts that did not stall keep the sentence they always had.
    const plain = failedChartsSentences([{ slideId: "s1", at: { left: 0, top: 0 }, strayIds: [] }]).join(" ");
    expect(plain).toMatch(/undo \(Ctrl\+Z\)/i);
    expect(plain).not.toMatch(HELP);
  });

  it("the render layer's help is the pane's, word for word", async () => {
    const { HOST_STALLED_HELP } = await import("../src/render/host-deadline");
    const { hostStalledHelp } = await import("../src/taskpane/failed-draw");
    expect(hostStalledHelp()).toBe(HOST_STALLED_HELP);
  });
});
