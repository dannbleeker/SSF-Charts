// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { faults, hostSlideSize, installHost, makeSlide, trips, userClicksShape } from "./helpers/office-host";
import { $, bootPane } from "./helpers/pane-boot";

/**
 * A Stop pressed while a call waits for the view to settle (view-settle.ts) does not send that call.
 *
 * The wait is where the call has not gone yet, and sending it at once put it into the very window the wait protects: PowerPoint
 * on the web does not answer a call made within about a second of a view move, and the call may be a draw the Stop was pressed to
 * prevent. So an ordinary waiting call ends with the ordinary "Stopped." and is never sent. The calls that UNWIND a Stop (deleting
 * the scratch slide, putting the view back, sweeping a failed draw) are marked (`unwinding`) and finish the wait, then go. A pane
 * read that belongs to no action (the selection banner) is marked too and is neither failed nor left hanging by a Stop.
 *
 * Real timers and small real numbers, as in view-settle.test.ts: the wait is 200 ms and the fake host's hang window 120 ms.
 * Everything is imported after `bootPane`, which resets the module registry, so the test and the pane share one copy of the
 * view-settle state and of the stop flag.
 */
const SETTLE = 200;
const WINDOW = 120;
const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms));

type Render = typeof import("../src/render/powerpoint");
type Stop = typeof import("../src/render/run-stop");
type Deadline = typeof import("../src/render/host-deadline");
let R: Render;
let S: Stop;
let D: Deadline;

beforeEach(async () => {
  const slides = [makeSlide("s1"), makeSlide("s2")];
  installHost(slides, [], slides[0]);
  hostSlideSize.cx = 12192000;
  hostSlideSize.cy = 6858000;
  await bootPane();
  R = await import("../src/render/powerpoint");
  S = await import("../src/render/run-stop");
  D = await import("../src/render/host-deadline");
  R._setViewSettleForTest(SETTLE, 800);
  R._resetViewSettleForTest();
  R._setBatchTimeoutForTest(1_500);
  R._setSelectionTimeoutForTest(1_500);
  R._setReadbackTimeoutForTest(1_500);
  faults.hangWithinMsOfSelectionChange = WINDOW;
});
afterEach(() => {
  R._setViewSettleForTest(0, 0);
  R._setBatchTimeoutForTest(45_000);
  R._setSelectionTimeoutForTest(4_000);
  R._setReadbackTimeoutForTest(90_000);
  faults.hangWithinMsOfSelectionChange = null;
  S.resetStop();
});

const readSlides = () =>
  D.boundedRun("reading the slides", async (context) => {
    const slides = context.presentation.slides;
    slides.load("items/id");
    await context.sync();
    return slides.items.map((s) => s.id);
  });

const outcome = (p: Promise<unknown>) =>
  p.then(
    () => "answered",
    (e: unknown) => (S.isStopped(e) ? "stopped" : `rejected: ${String((e as Error)?.message ?? e)}`),
  );

describe("a Stop during the view-settle wait", () => {
  it("ends an ordinary waiting call with Stopped, and the call is never sent", async () => {
    await R.showSlide("s2");
    const at = Date.now();
    const read = outcome(readSlides());
    await sleep(30);
    const sent = trips.syncs;
    S.requestStop();
    expect(await read).toBe("stopped");
    expect(trips.syncs, "a sync was sent after the Stop").toBe(sent);
    expect(trips.hungSyncs, "a call was sent into the window").toBe(0);
    expect(Date.now() - at, "the Stop ends the wait at once").toBeLessThan(SETTLE - 40);
  });

  it("does not send a call that begins its wait with a Stop already standing", async () => {
    await R.showSlide("s2");
    S.requestStop();
    const sent = trips.syncs;
    expect(await outcome(readSlides())).toBe("stopped");
    expect(trips.syncs).toBe(sent);
    expect(trips.hungSyncs).toBe(0);
  });

  it("lets a call that unwinds the Stop wait out the settle and then go (deleting a slide)", async () => {
    await R.showSlide("s2");
    const at = Date.now();
    const del = R.deleteSlideById("s2");
    await sleep(30);
    S.requestStop();
    expect(await del, "the delete was not confirmed").toBe(true);
    expect(trips.hungSyncs, "the delete was sent into the window").toBe(0);
    expect(Date.now() - at, "it did not wait the settle out").toBeGreaterThanOrEqual(SETTLE - 40);
  });

  it("lets a call inside `unwinding` finish its wait, with the Stop standing before it or pressed during it", async () => {
    for (const before of [true, false]) {
      R._resetViewSettleForTest();
      S.resetStop();
      await R.showSlide("s2");
      const at = Date.now();
      if (before) S.requestStop();
      const read = outcome(R.unwinding(readSlides));
      if (!before) {
        await sleep(30);
        S.requestStop();
      }
      expect(await read, `Stop ${before ? "standing" : "pressed during"}`).toBe("answered");
      expect(Date.now() - at).toBeGreaterThanOrEqual(SETTLE - 40);
    }
    expect(trips.hungSyncs).toBe(0);
  });

  it("control: with no Stop the call waits the settle out and is answered", async () => {
    await R.showSlide("s2");
    const at = Date.now();
    expect(await outcome(readSlides())).toBe("answered");
    expect(Date.now() - at).toBeGreaterThanOrEqual(SETTLE - 40);
    expect(trips.hungSyncs).toBe(0);
  });

  it("control: a Stop with no wait pending adds nothing, and the next action still waits the view out", async () => {
    const sent = trips.syncs;
    S.requestStop();
    expect(await outcome(readSlides()), "no move, so nothing to abort").toBe("answered");
    expect(trips.syncs - sent, "one sync for the read, none added").toBe(1);
    S.resetStop();
    await R.showSlide("s2");
    S.requestStop();
    expect(await outcome(readSlides())).toBe("stopped");
    S.resetStop();
    const at = Date.now();
    expect(await outcome(readSlides()), "the aborted call left the settle state intact").toBe("answered");
    expect(trips.hungSyncs).toBe(0);
    expect(Date.now() - at).toBeGreaterThanOrEqual(SETTLE - 120);
  });
});

describe("a pane read that belongs to no action", () => {
  it("is neither failed nor left hanging by a Stop pressed during its wait", async () => {
    const cfg = JSON.parse(JSON.stringify(sampleConfig("heatmap")));
    faults.hangWithinMsOfSelectionChange = null;
    const target = (await R.insertSceneIntoSlide(buildChart(cfg), {
      tagData: JSON.stringify(cfg),
      slideId: "s1",
      left: 20,
      top: 20,
    })) as { shapeId: string };
    faults.hangWithinMsOfSelectionChange = WINDOW;
    R._resetViewSettleForTest();
    await R.showSlide("s2");
    userClicksShape(target.shapeId);
    await sleep(40);
    S.requestStop();
    await sleep(SETTLE + 400);
    expect($("selection-banner").style.display, "the banner read was cut short or failed").toBe("");
    expect(trips.hungSyncs, "the banner's read was sent into the window").toBe(0);
    expect($("host-note").textContent ?? "", "a visible error from a read the Stop does not own").not.toMatch(
      /Stopped|did not respond|Failed/,
    );
  });
});
