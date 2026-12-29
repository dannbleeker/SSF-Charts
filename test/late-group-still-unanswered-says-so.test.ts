// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { faults, installHost, makeSlide, stallSyncOn, trips } from "./helpers/office-host";

/**
 * A GROUPING SYNC STILL UNANSWERED WHEN THE RUN ENDS: THE CHART MAY NOT BE EDITABLE, AND IT IS TAGGED WHEN THE ANSWER COMES.
 *
 * The fake answers a stalled sync after 40 ms, which is before the run's own look at the slide, so "the group is not there yet and the
 * sync has not answered" is made by hand: the first look finds nothing and the wait says it timed out. The answer then says
 * `unknown-shape` (the pane's "if the pane can't reopen it, Undo and insert again"), and the look made again when the late answer
 * arrives finds the group and tags it. The modules are loaded after the mocks (the setup file loads the engine first).
 */
const hold = vi.hoisted(() => ({ looks: 0 }));

beforeEach(() => {
  hold.looks = 0;
  faults.groupHidesChildren = true;
});
afterEach(async () => {
  faults.groupHidesChildren = false;
  stallSyncOn.clear();
  const timing = await import("../src/render/host-timing");
  timing._setBatchTimeoutForTest(45_000);
  timing._setReadbackTimeoutForTest(90_000);
  vi.doUnmock("../src/render/host-deadline");
  vi.doUnmock("../src/render/group-late");
  vi.resetModules();
});

/** The modules, loaded after the mocks: the first look for the group finds nothing and the wait says the sync is unanswered. */
async function load() {
  vi.resetModules();
  vi.doMock("../src/render/host-deadline", async (importOriginal) => {
    const real = await importOriginal<typeof import("../src/render/host-deadline")>();
    return { ...real, settledWithin: async () => false };
  });
  vi.doMock("../src/render/group-late", async (importOriginal) => {
    const real = await importOriginal<typeof import("../src/render/group-late")>();
    return {
      ...real,
      adoptLateGroups: async (...args: Parameters<typeof real.adoptLateGroups>) => {
        hold.looks++;
        return hold.looks === 1 ? { found: new Map(), unsure: new Set<number>() } : real.adoptLateGroups(...args);
      },
    };
  });
  const timing = await import("../src/render/host-timing");
  const { settleTiming } = await import("../src/render/draw-first");
  const render = await import("../src/render/powerpoint");
  timing._setBatchTimeoutForTest(25);
  timing._setReadbackTimeoutForTest(25);
  settleTiming.pauses = [0, 5, 5];
  return render;
}

describe("a grouping sync still unanswered at the end of the run", () => {
  it("Insert says the chart may not be editable, and the group is tagged when the answer arrives", async () => {
    const { insertSceneIntoSlide, listChartsInDeck } = await load();
    const slides = [makeSlide("s1")];
    installHost(slides, [], slides[0]);
    const cfg: any = JSON.parse(JSON.stringify(sampleConfig("stacked")));
    stallSyncOn.add(trips.syncs + 16);
    const target: any = await insertSceneIntoSlide(buildChart(cfg), {
      tagData: JSON.stringify(cfg),
      slideId: "s1",
      left: 20,
      top: 40,
    });
    expect(target.lost, "nothing said the chart may not be editable").toBe("unknown-shape");
    await new Promise((r) => setTimeout(r, 300));
    expect(hold.looks, "the late answer did not look again").toBe(2);
    expect((await listChartsInDeck()).charts, "the late answer did not tag the group").toHaveLength(1);
  });

  it("Update says the chart may not be editable too", async () => {
    const { insertSceneIntoSlide, listChartsInDeck, updateChartInSlide } = await load();
    const cfg: any = JSON.parse(JSON.stringify(sampleConfig("stacked")));
    const next = { ...cfg, title: "B", width: (cfg.width ?? 480) - 40 };
    // The grouping sync is one of these, by its place in the redraw; the one that asked for the group is the one the look was made for.
    let stalledGrouping = 0;
    for (const k of [11, 12, 13, 14, 15]) {
      hold.looks = 0;
      const slides = [makeSlide("s1")];
      installHost(slides, [], slides[0]);
      await insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), slideId: "s1", left: 20, top: 40 });
      const t = (await listChartsInDeck()).charts[0].target;
      stallSyncOn.clear();
      stallSyncOn.add(trips.syncs + k);
      const out: any = await updateChartInSlide(buildChart(next), t, { tagData: JSON.stringify(next) });
      if (!hold.looks) continue;
      stalledGrouping++;
      expect(out.lost, `sync ${k}: nothing said the chart may not be editable`).toBe("unknown-shape");
      await new Promise((r) => setTimeout(r, 300));
      expect((await listChartsInDeck()).charts, `sync ${k}: the late answer did not tag the group`).toHaveLength(1);
    }
    expect(stalledGrouping, "no stalled sync was the grouping one").toBeGreaterThan(0);
  }, 30000);
});
