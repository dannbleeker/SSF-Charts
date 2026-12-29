// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import type { ChartConfig } from "../src/core/types";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { faults, installHost, makeShape, makeSlide, trips, userClicksShape } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * EVERY ACTION THAT MOVES THE VIEW, ON A HOST THAT DOES NOT ANSWER A CALL MADE STRAIGHT AFTER ONE.
 *
 * PowerPoint for the web answers `setSelectedSlides` and its sync in 0.3-0.6 s, and the NEXT call, whoever makes it, never
 * answers when it comes within about a second (docs/WHAT-WE-KNOW.md, "A call straight after a view or selection move gets no answer",
 * 2026-12-22). Update and Explode move the view away before they draw and back after; Insert, a batch and a template let go
 * of the selection first; Same Scale draws in place and does not move the view itself, but it is pressed straight after something
 * that did. The published build froze for 45 s on Explode 8 times in 8.
 *
 * `faults.hangWithinMsOfSelectionChange` is that host: a sync issued within 120 ms of a move's sync never settles. The renderer
 * waits 200 ms after a move (`view-settle.ts`), so a call that waited is outside the window; one that did not is inside it, and
 * on the parent of the fix each action below ends in its own deadline (set short here, so a hang is a failed ASSERTION and not a
 * test that hit vitest's clock). The budgets are SHORTER than the wait, which also pins that the wait is not taken out of them.
 */
const SETTLE = 200;
const GRACE = 800;
const WINDOW = 120;

// Explode refuses a chart that is not a picture, and the fake cannot rasterise one. The question those two functions answer is
// not under test here; the move, the redraw and the restore are, and they are the real ones.
vi.mock("../src/render/powerpoint", async (importOriginal) => {
  const real = await importOriginal<typeof import("../src/render/powerpoint")>();
  return {
    ...real,
    anchorIsPicture: async () => true,
    readChartShapes: async () => ({ isGroup: false }) as never,
  };
});

const cfg = (title: string): ChartConfig => ({ ...JSON.parse(JSON.stringify(sampleConfig("stacked"))), title });
const note = () => $("host-note").textContent ?? "";
const busy = (id: string) => $<HTMLButtonElement>(id).disabled;

/** Deck of `n` slides with the pane booted; real renderer; the wait and the short budgets set on the pane's own modules. */
async function boot(n: 1 | 2, selected: ReturnType<typeof makeShape>[] = []) {
  const slides = n === 2 ? [makeSlide("s1"), makeSlide("s2")] : [makeSlide("s1")];
  for (const s of selected) slides[0].created.push(s);
  installHost(slides, selected);
  // The fake's selected-slides collection cannot be loaded by default, so nothing has ever parked the view: see the knob.
  faults.selectedSlidesLoadable = true;
  await bootPane();
  const R = await import("../src/render/powerpoint");
  R._setViewSettleForTest(SETTLE, GRACE);
  R._resetViewSettleForTest();
  R._setBatchTimeoutForTest(1_500);
  R._setSelectionTimeoutForTest(1_500);
  R._setReadbackTimeoutForTest(2_500);
  return { slides, R };
}
const arm = () => {
  faults.hangWithinMsOfSelectionChange = WINDOW;
};
async function until(what: string, ok: () => boolean, ms = 12_000) {
  const end = Date.now() + ms;
  while (!ok()) {
    if (Date.now() > end) return what;
    await sleep(10);
  }
  return "";
}
/** What the fake counted: a call that came too soon after a move and never answered, however the caller took it. */
const noHungCall = () =>
  expect(trips.hungSyncs, "a call was made straight after a view move and never answered").toBe(0);
const FAILED = /did not respond|Failed|PowerPoint stopped|not confirm/i;

afterEach(() => {
  faults.hangWithinMsOfSelectionChange = null;
  faults.moveRaisesSelectionEvent = false;
  faults.selectedSlidesLoadable = false;
});
beforeEach(() => {
  faults.hangWithinMsOfSelectionChange = null;
});

async function chartOn(R: Awaited<ReturnType<typeof boot>>["R"], title: string, slideId = "s1") {
  const c = cfg(title);
  const target = await R.insertSceneIntoSlide(buildChart(c), { tagData: JSON.stringify(c), slideId });
  return { c, target: target! };
}
const titlesInDeck = async (R: Awaited<ReturnType<typeof boot>>["R"]) =>
  ((await R.listChartsInDeck()).charts as { configJson: string }[]).map(
    (x) => (JSON.parse(x.configJson) as ChartConfig).title,
  );

describe("Update", () => {
  for (const n of [2, 1] as const)
    it(`redraws the chart on a ${n}-slide deck and the view comes back`, async () => {
      const { R } = await boot(n);
      const { target } = await chartOn(R, "Before");
      const { updateChartOnSlide } = await import("../src/taskpane/update-chart");
      arm();
      // Bounded here as well, so an update that never comes back is a failed assertion and not a test that hit vitest's clock.
      const ended = await Promise.race([
        updateChartOnSlide(cfg("After"), target, { width: 400, height: 260 }).then(
          () => null,
          (e: Error) => e,
        ),
        sleep(25_000).then(() => new Error("no outcome in 25 s")),
      ]);
      expect(ended?.message ?? "").toBe("");
      expect(note()).not.toMatch(FAILED);
      noHungCall();
      faults.hangWithinMsOfSelectionChange = null;
      expect(await titlesInDeck(R)).toEqual(["After"]);
      expect(R.viewSettleStats.moves, "the view was never moved, so nothing here was exercised").toBeGreaterThanOrEqual(
        2,
      );
      expect(R.viewSettleStats.waits).toBeGreaterThanOrEqual(1);
    }, 45_000);
});

describe("Explode", () => {
  for (const n of [2, 1] as const)
    it(`explodes the selected chart on a ${n}-slide deck`, async () => {
      const { R } = await boot(n);
      const { target } = await chartOn(R, "Pic");
      userClicksShape(target.shapeId);
      arm();
      $("explode").click();
      const stuck = await until("note", () => /Exploded|Failed|Select an inserted|already native/.test(note()));
      expect(stuck, `no outcome: ${note()}`).toBe("");
      expect(note()).toMatch(/Exploded to native shapes/);
      expect(note()).not.toMatch(FAILED);
      noHungCall();
    }, 30_000);
});

describe("Same Scale", () => {
  for (const oneSlide of [true, false])
    it(`pins ${oneSlide ? "two charts on one slide" : "two charts on two slides"}`, async () => {
      const { R } = await boot(oneSlide ? 1 : 2);
      const a = await chartOn(R, "A", "s1");
      const second = cfg("B");
      await R.insertSceneIntoSlide(buildChart(second), {
        tagData: JSON.stringify(second),
        slideId: oneSlide ? "s1" : "s2",
        left: 420,
        top: 20,
      });
      expect(a.target).toBeTruthy();
      // Same Scale draws in place and does not park the view itself; what precedes it does (the restore at the end of an Update
      // or an Insert, a click on another slide), and the user can press it straight after.
      arm();
      await R.showSlide(oneSlide ? "s1" : "s2");
      $("same-scale").click();
      await sleep(30);
      const stuck = await until("same scale", () => !busy("same-scale") && /Same scale|Failed|did not/.test(note()));
      expect(stuck, `no outcome: ${note()}`).toBe("");
      expect(note()).toMatch(/^Same scale applied to 2 charts/);
      expect(note()).not.toMatch(FAILED);
      noHungCall();
    }, 30_000);
});

describe("Insert", () => {
  it("draws a new chart over a selected shape, after letting go of the selection", async () => {
    const picked = makeShape("textBox", "rectangle", { left: 50, top: 50, width: 300, height: 200 });
    const { R } = await boot(2, [picked]);
    arm();
    $("insert").click();
    const stuck = await until("insert", () => !busy("insert") && /Inserted|Failed|did not|Done|chart/i.test(note()));
    expect(stuck, `no outcome: ${note()}`).toBe("");
    expect(note()).not.toMatch(FAILED);
    noHungCall();
    faults.hangWithinMsOfSelectionChange = null;
    expect((await R.listChartsInDeck()).charts.length).toBe(1);
    expect(trips.slideSelects, "the selection was never let go of").toBeGreaterThanOrEqual(1);
  }, 30_000);
});

describe("batch insert", () => {
  it("draws every chart of a batch", async () => {
    const picked = makeShape("textBox", "rectangle", { left: 50, top: 50, width: 300, height: 200 });
    const { R } = await boot(1, [picked]);
    arm();
    ($("json-io") as HTMLTextAreaElement).value = JSON.stringify([cfg("One"), cfg("Two")]);
    $("json-insert-batch").click();
    await sleep(30);
    const stuck = await until("batch", () => !busy("json-insert-batch") && note().length > 0);
    expect(stuck, `no outcome: ${note()}`).toBe("");
    expect(note()).not.toMatch(FAILED);
    noHungCall();
    faults.hangWithinMsOfSelectionChange = null;
    expect((await titlesInDeck(R)).sort()).toEqual(["One", "Two"]);
  }, 30_000);
});

describe("Edit selected chart", () => {
  it("reads the chart the user clicked straight after the add-in moved the view", async () => {
    const { R } = await boot(2);
    const { target } = await chartOn(R, "Mine");
    faults.moveRaisesSelectionEvent = true;
    arm();
    // The add-in's own move (what Update and Insert do around their draw), and the click that follows it.
    await R.showSlide("s2");
    userClicksShape(target.shapeId);
    $("load-selection").click();
    const stuck = await until("load", () => ($("chart-title") as HTMLInputElement).value === "Mine");
    expect(stuck, `the chart was not loaded: ${note()}`).toBe("");
    noHungCall();
  }, 30_000);

  it("shows the selection banner for a chart clicked straight after a move (the pane's own read of the event)", async () => {
    const { R } = await boot(2);
    const { target } = await chartOn(R, "Mine");
    faults.moveRaisesSelectionEvent = true;
    arm();
    userClicksShape(target.shapeId);
    await R.showSlide("s2");
    const stuck = await until("banner", () => $("selection-banner").style.display !== "none");
    expect(stuck, "the pane never read the selection its own move changed").toBe("");
    noHungCall();
  }, 30_000);
});

describe("applying a template", () => {
  it("opens a starter in the pane and inserts it over a selected shape", async () => {
    // Picking a template opens it as a new chart in the pane (`applyConfig` with no target), so the host is reached by the
    // Insert that follows, which reads the selection and lets go of it before it draws.
    const picked = makeShape("textBox", "rectangle", { left: 50, top: 50, width: 300, height: 200 });
    const { R } = await boot(2, [picked]);
    const picker = $<HTMLSelectElement>("template-list");
    picker.value = picker.querySelector<HTMLOptionElement>("option[value^='builtin:']")!.value;
    picker.dispatchEvent(new Event("change"));
    await sleep(100);
    arm();
    $("insert").click();
    const stuck = await until("template insert", () => !busy("insert") && note().length > 0);
    expect(stuck, `no outcome: ${note()}`).toBe("");
    expect(note()).not.toMatch(FAILED);
    noHungCall();
    faults.hangWithinMsOfSelectionChange = null;
    expect((await R.listChartsInDeck()).charts.length).toBe(1);
    expect(
      R.viewSettleStats.waits,
      "the insert never moved the view and waited, so nothing was exercised",
    ).toBeGreaterThanOrEqual(1);
  }, 30_000);
});
