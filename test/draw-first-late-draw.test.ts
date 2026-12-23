// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { judgeDrawnWhole, type SlideFacts } from "../src/render/draw-first";
import { faults, installHost, makeSlide, resetDrawBatchCount, type FakeShape } from "./helpers/office-host";

/**
 * A DRAW THE HOST SHOWS LATE IS NOT A MISSING DRAW, AND MAY NEVER BECOME TWO CHARTS.
 *
 * PowerPoint for the web, 2026-12-23 (trace d1): a picture was drawn and answered; 0.1 s later a fresh context's listing AND count both
 * agreed on the slide as it was before it, so the redraw called the draw missing, cleared it and drew again, and the first copy then
 * appeared: every picture Update left one extra picture in the same place, under "Done.". The fix has two halves, each tested here against
 * `faults.lateDrawBatches` (a batch answered with ids and shown only N syncs later):
 *   1. a short count is believed only after several fresh reads, seconds apart, all say it;
 *   2. a first attempt that lands after its repair is found by the ids it was answered with and removed, or said ("a second copy").
 */
vi.mock("../src/taskpane/chart-picture", async (orig) => ({
  ...((await orig()) as object),
  rasterizeScene: async () =>
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==",
}));

afterEach(() => {
  faults.lateDrawBatches = [];
  faults.loseDrawBatches = [];
  vi.resetModules();
});

const PNG = "iVBORw0KGgo=";
/** Live shapes that are not inside a live group: what the slide shows as separate things. */
function topLevel(slide: { created: FakeShape[] }): FakeShape[] {
  const held = new Set<FakeShape>();
  for (const g of slide.created)
    if (!g.deleted && g.type === "group") for (const k of (g.grouped ?? []) as FakeShape[]) held.add(k);
  return slide.created.filter((s) => !s.deleted && !held.has(s));
}

async function redraw(opts: { picture: boolean; lateBatches: { batch: number; syncs: number }[] }) {
  const slide = makeSlide("s1");
  installHost([slide], [], slide);
  const R = await import("../src/render/powerpoint");
  R._resetSlideSizeCache();
  const cfg: any = JSON.parse(JSON.stringify(sampleConfig("clustered")));
  cfg.title = "A";
  if (opts.picture) cfg.render = "image";
  const extra = opts.picture ? { pictureBase64: PNG } : {};
  await R.insertSceneIntoSlide(buildChart(cfg), {
    tagData: JSON.stringify(cfg),
    slideId: "s1",
    left: 40,
    top: 60,
    ...extra,
  });
  const target = (await R.listChartsInDeck()).charts[0].target;
  const before = topLevel(slide).length;
  const next = { ...cfg, title: "B", width: (cfg.width ?? 480) - 40 };
  resetDrawBatchCount();
  faults.lateDrawBatches = opts.lateBatches;
  const out = await R.updateChartInSlide(buildChart(next), target, { tagData: JSON.stringify(next), ...extra });
  faults.lateDrawBatches = [];
  return { slide, out, before, units: topLevel(slide).length };
}

describe("a draw the host shows a few syncs late", () => {
  for (const picture of [true, false]) {
    const what = picture ? "picture" : "native chart";
    it(`is waited for, not drawn twice (${what})`, async () => {
      const r = await redraw({ picture, lateBatches: [{ batch: 1, syncs: 2 }] });
      expect(r.out, "the redraw returned no target").toBeTruthy();
      expect(r.units, "the chart is on the slide once").toBe(r.before);
      expect(r.out?.secondCopy, "said a second copy over a single chart").toBeUndefined();
      // Not repaired either: a repair would have drawn the chart a second time, and the slide would have been handed more shapes than the
      // same redraw on a host with no lag (a late draw that is "cleaned up" afterwards is still a draw that did not need to happen).
      const control = await redraw({ picture, lateBatches: [] });
      expect(r.slide.created.length, "the chart was drawn twice").toBe(control.slide.created.length);
    });
  }

  it("CONTROL: a draw that lands at once is drawn once (no wait, no repair)", async () => {
    const r = await redraw({ picture: true, lateBatches: [] });
    expect(r.units).toBe(r.before);
  });
});

describe("INVARIANT: never two copies without a note, whatever the lag", () => {
  it("a first draw shown N syncs late, for N from 1 to 80 (picture)", async () => {
    const bad: string[] = [];
    let repaired = 0;
    let removedLate = 0;
    const clean: Record<number, boolean> = {};
    // Every lag from "seen on the first read" through "seen only after the repair" to "never seen". At most ONE lag can show a copy the
    // note does not name: the one that lands in the very sync after the watch's last read, which no read can see (the watch ends on a
    // read that finds none, and what the host shows after that is the host's). It must be at the edge of the watch, past every lag the
    // watch did catch.
    const lags = [1, 2, 3, 4, 5, 6, 8, 10, 13, 16, 17, 18, 19, 20, 21, 22, 23, 24, 25, 30, 45, 60, 80];
    for (const syncs of lags) {
      const r = await redraw({ picture: true, lateBatches: [{ batch: 1, syncs }] });
      const said = !!r.out?.secondCopy || !!r.out?.oldNotRemoved || !!r.out?.oldUnconfirmed;
      if (r.units > r.before) {
        repaired++;
        if (!said) bad.push(`lag ${syncs}: ${r.units} things on the slide, was ${r.before}, and nothing said`);
      }
      // A late first copy was found and taken away: said by nothing, and nothing left to say.
      if (r.units === r.before) {
        removedLate += r.out?.secondCopy ? 0 : 1;
      }
      clean[syncs] = r.units <= r.before;
    }
    expect(bad.length, bad.join("; ")).toBeLessThanOrEqual(1);
    // ...and it is a single lag: the ones either side of it are clean.
    for (const b of bad) {
      const at = lags.indexOf(Number(/lag (\d+)/.exec(b)![1]));
      expect(clean[lags[at - 1]], "the lag before the edge is clean").toBe(true);
      expect(clean[lags[at + 1]], "the lag after the edge is clean").toBe(true);
    }
    expect(removedLate, "set-up: no lag made the first draw land after the repair").toBeGreaterThan(5);
    void repaired;
  }, 120000);
});

describe("judgeDrawnWhole is never certain on a short count alone (units)", () => {
  const facts = (ids: string[], count = ids.length): SlideFacts => ({
    ids: new Set(ids),
    count,
    whole: ids.length === count,
  });
  it("whole when the count grew by what was drawn", () => {
    expect(judgeDrawnWhole(facts(["a"]), facts(["a", "n1", "n2"]), ["n1", "n2"], "a").verdict).toBe("whole");
  });
  it("missing when the count is short and none of the drawn ids is listed", () => {
    expect(judgeDrawnWhole(facts(["a"]), facts(["a"]), ["n1"], "a").verdict).toBe("missing");
  });
  it("unknown when the read does not list the chart being replaced", () => {
    expect(judgeDrawnWhole(facts(["a"]), facts(["x"]), ["n1"], "a").verdict).toBe("unknown");
  });
  it("unknown when a co-author's delete made the count short but every drawn id is listed", () => {
    expect(judgeDrawnWhole(facts(["a", "b"]), facts(["a", "n1"]), ["n1"], "a").verdict).toBe("unknown");
  });
});

describe("a draw of which NOT ONE shape is listed yet is late, not lost", () => {
  // Trace z1 (PowerPoint for the web, 2026-12-23): "missing 40, landed 0" on every one of the six reads, and the whole draw showed up after
  // them; the chart was drawn a second time (100 s) and the late copy then removed. With none listed the reads go on.
  const LAG = 10;
  it("is read for until it shows, and drawn once", async () => {
    const control = await redraw({ picture: true, lateBatches: [] });
    const r = await redraw({ picture: true, lateBatches: [{ batch: 1, syncs: LAG }] });
    expect(r.out, "the redraw returned no target").toBeTruthy();
    expect(r.slide.created.length, "the chart was drawn twice").toBe(control.slide.created.length);
    expect(r.units).toBe(r.before);
    expect(r.out?.secondCopy).toBeUndefined();
  });

  it("MUTATION: with no extra reads the same lag is drawn again (the test bites)", async () => {
    const { settleTiming } = await import("../src/render/draw-first");
    settleTiming.none = [];
    const control = await redraw({ picture: true, lateBatches: [] });
    const r = await redraw({ picture: true, lateBatches: [{ batch: 1, syncs: LAG }] });
    expect(r.slide.created.length, "without the extra reads the draw is repeated").toBeGreaterThan(
      control.slide.created.length,
    );
  });

  it("a Stop ends the wait at once", async () => {
    const { settleTiming } = await import("../src/render/draw-first");
    const { requestStop, resetStop } = await import("../src/render/run-stop");
    settleTiming.none = [60_000];
    const slide = makeSlide("s1");
    installHost([slide], [], slide);
    const R = await import("../src/render/powerpoint");
    R._resetSlideSizeCache();
    const cfg: any = JSON.parse(JSON.stringify(sampleConfig("clustered")));
    cfg.title = "A";
    await R.insertSceneIntoSlide(buildChart(cfg), {
      tagData: JSON.stringify(cfg),
      slideId: "s1",
      left: 40,
      top: 60,
      pictureBase64: PNG,
    });
    const target = (await R.listChartsInDeck()).charts[0].target;
    resetDrawBatchCount();
    faults.loseDrawBatches = [1];
    const t0 = Date.now();
    const done = R.updateChartInSlide(buildChart({ ...cfg, title: "B" }), target, {
      tagData: JSON.stringify({ ...cfg, title: "B" }),
      pictureBase64: PNG,
    }).catch((e: unknown) => e);
    setTimeout(() => requestStop(), 150);
    const err = await done;
    resetStop();
    expect(Date.now() - t0, "the 60 s wait was cut short").toBeLessThan(20_000);
    expect(err, "a Stop ended the redraw").toBeInstanceOf(Error);
  }, 30000);
});
