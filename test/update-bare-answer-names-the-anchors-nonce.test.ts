// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import {
  CHART_DRAW_TAG,
  CHART_ORIGIN_TAG,
  CHART_PARTS_TAG,
  CHART_SCENE_TAG,
  CHART_TAG,
  insertSceneIntoSlide,
  listChartsInDeck,
  updateChartsInSlides,
} from "../src/render/powerpoint";
import { _setBatchTimeoutForTest, _setReadbackTimeoutForTest } from "../src/render/host-timing";
import { settleTiming } from "../src/render/draw-first";
import { faults, installHost, makeSlide, stallSyncOn, trips, type FakeShape } from "./helpers/office-host";

/**
 * A REDRAWN CHART SETTLED BARE, WHOSE SECOND BY-ID WRITE WAS NOT TAKEN, ANSWERED WITH A NONCE THE ANCHOR DID NOT HOLD.
 *
 * The settle wrote the config and a draw nonce of its own; the grouping's answer still named the first draw's. The second by-id write (parts
 * list, origin, scene, the first nonce) was refused or never answered, so the anchor held the settle's nonce while the answer named the
 * other: the next Update found no chart, and the pane had said Done. The answer now names the nonce the anchor holds.
 */
beforeEach(() => {
  _setBatchTimeoutForTest(60);
  _setReadbackTimeoutForTest(60);
  settleTiming.pauses = [0, 5, 5];
  settleTiming.late = [];
  settleTiming.none = [];
  faults.groupHidesChildren = true;
});
afterEach(() => {
  faults.refuseGroups = 0;
  faults.groupHidesChildren = false;
  faults.writeFates = [];
  faults.refuseTagNames = [];
  stallSyncOn.clear();
  _setBatchTimeoutForTest(45_000);
  _setReadbackTimeoutForTest(90_000);
  settleTiming.pauses = [0, 500, 1000, 2000, 3000, 4000];
  vi.resetModules();
});

const live = (slide: { created: FakeShape[] }) => slide.created.filter((s) => !s.deleted);
const anchorOf = (slide: { created: FakeShape[] }) => live(slide).find((s) => s.tagStore.has(CHART_TAG))!;
const wide = (cfg: any) => ({ ...cfg, title: `${cfg.title ?? "T"}!`, width: (cfg.width ?? 480) - 40 });

/**
 * The third write of the scene tag (the by-id write after the settle) is refused, or never answered and never landed. The fake applies a
 * tag at once and cannot lose it, so the unanswered write is taken back by hand: the anchor goes back to what the settle left on it.
 */
function sceneWriteFails(how: "refused" | "unanswered" | "landed", slide: { created: FakeShape[] }) {
  let writes = 0;
  faults.refuseTagNames = {
    includes: (k: string) => {
      // The first draw writes one, and the settle one with the config.
      if (k !== CHART_SCENE_TAG || ++writes <= 2) return false;
      if (how === "refused") return true;
      const anchor = live(slide)
        .filter((s) => s.tagStore.has(CHART_TAG))
        .at(-1)!;
      const settled = anchor.tagStore.get(CHART_DRAW_TAG)!;
      _setBatchTimeoutForTest(15);
      stallSyncOn.add(trips.syncs + 1);
      if (how === "landed") return false;
      setTimeout(() => {
        for (const key of [CHART_PARTS_TAG, CHART_ORIGIN_TAG, CHART_SCENE_TAG]) anchor.tagStore.delete(key);
        anchor.tagStore.set(CHART_DRAW_TAG, settled);
      }, 0);
      return false;
    },
  } as unknown as string[];
}

async function bareUpdate(ungrouped: boolean, how: "refused" | "unanswered" | "landed") {
  const slides = [makeSlide("s1")];
  installHost(slides, [], slides[0]);
  const cfg: any = JSON.parse(JSON.stringify(sampleConfig("stacked")));
  if (ungrouped) faults.refuseGroups = 100000;
  await insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), slideId: "s1", left: 20, top: 40 });
  const target = (await listChartsInDeck()).charts[0].target;
  const run = async (next: any, t: any) =>
    updateChartsInSlides([{ scene: buildChart(next), target: t, opts: { tagData: JSON.stringify(next) } }]);
  const next = wide(cfg);
  const before = live(slides[0]).length;
  sceneWriteFails(how, slides[0]);
  faults.writeFates = [{ nth: 2, fate: "dropped", earlier: 1 }];
  const out: any = await run(next, target);
  faults.writeFates = [];
  faults.refuseTagNames = [];
  stallSyncOn.clear();
  return { slide: slides[0], out, before, run, next };
}

describe("a chart settled bare answers with the nonce its anchor holds", () => {
  for (const ungrouped of [true, false]) {
    for (const how of ["refused", "unanswered", "landed"] as const) {
      it(`${ungrouped ? "ungrouped" : "grouped"}, second write ${how}: the next Update finds the chart`, async () => {
        const { slide, out, before, run, next } = await bareUpdate(ungrouped, how);
        expect(out[0].lost).toBeUndefined();
        expect(out[0].nonce, "the answer names a nonce the anchor does not hold").toBe(
          anchorOf(slide).tagStore.get(CHART_DRAW_TAG),
        );
        if (ungrouped && how === "refused") expect(out[0].partsUnlisted).toBe(true);
        if (ungrouped && how === "unanswered") expect(out[0].partsUnlistedUnknown).toBe(true);
        // A read-back that shows the write landed clears the "may".
        if (ungrouped && how === "landed") expect(out[0].partsUnlistedUnknown).toBeUndefined();
        const again: any = await run({ ...next, title: "again" }, out[0]);
        expect(again[0].lost, "the next Update found no chart").toBeUndefined();
        expect(again[0].gone).toBeUndefined();
        if (!ungrouped) expect(live(slide).length, "a second chart was drawn").toBe(before);
      });
    }
  }
});

describe("several charts settled bare, the host silent", () => {
  it("their by-id writes wait out one deadline, not one each", async () => {
    const { _resetDeadlinesFiredForTest } = await import("../src/render/host-deadline");
    const slides = [makeSlide("s1")];
    installHost(slides, [], slides[0]);
    faults.refuseGroups = 100000;
    const cfgs: any[] = [];
    for (let k = 0; k < 6; k++) {
      const cfg: any = { ...JSON.parse(JSON.stringify(sampleConfig("stacked"))), title: `C${k}` };
      cfgs.push(cfg);
      await insertSceneIntoSlide(buildChart(cfg), {
        tagData: JSON.stringify(cfg),
        slideId: "s1",
        left: 20,
        top: 40 + k * 60,
      });
    }
    const targets = (await listChartsInDeck()).charts.map((c) => c.target);
    expect(targets.length).toBe(6);
    let writes = 0;
    faults.refuseTagNames = {
      includes: (k: string) => {
        // Every by-id write after the settle, answered by nobody (the six scene tags of the first run are the draw's own).
        if (k === CHART_SCENE_TAG && ++writes > 6) {
          _setBatchTimeoutForTest(15);
          stallSyncOn.add(trips.syncs + 1);
        }
        return false;
      },
    } as unknown as string[];
    faults.writeFates = [{ nth: 2, fate: "dropped", earlier: 1 }];
    _resetDeadlinesFiredForTest();
    const out: any = await updateChartsInSlides(
      targets.map((t, k) => ({
        scene: buildChart(wide(cfgs[k])),
        target: t,
        opts: { tagData: JSON.stringify(wide(cfgs[k])) },
      })),
    );
    const fired = (await import("../src/render/host-deadline")).deadlinesFired;
    expect(out.length).toBe(6);
    expect(fired, "each chart waited out its own deadline").toBeLessThanOrEqual(2);
  });
});
