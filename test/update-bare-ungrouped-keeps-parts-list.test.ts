// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import {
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
import { faults, installHost, makeSlide, type FakeShape } from "./helpers/office-host";

/**
 * A REDRAWN CHART THE HOST ROLLED BACK LOST MORE THAN ITS CONFIG, AND THE ANSWER DID NOT SAY.
 *
 * The redraw's config sync landed, the origin sync after it was never answered, and the host took both back (`faults.writeFates`,
 * `earlier: 1`). The new-chart proof read the chart "bare" and the settle wrote the config again, alone, and the answer said tagged. The parts
 * list, the origin and the scene tag rode the rolled-back syncs and stayed lost, and the parts already carried the owner tag of the first
 * draw nonce: the next Update deleted the anchor only, and a 40-shape chart became 79.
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
  _setBatchTimeoutForTest(45_000);
  _setReadbackTimeoutForTest(90_000);
  settleTiming.pauses = [0, 500, 1000, 2000, 3000, 4000];
  vi.resetModules();
});

const live = (slide: { created: FakeShape[] }) => slide.created.filter((s) => !s.deleted);
const anchorOf = (slide: { created: FakeShape[] }) => live(slide).find((s) => s.tagStore.has(CHART_TAG))!;
const wide = (cfg: any) => ({ ...cfg, title: `${cfg.title ?? "T"}!`, width: (cfg.width ?? 480) - 40 });

async function deckWithBareUpdate(ungrouped: boolean, armForUpdate?: () => void) {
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
  armForUpdate?.();
  faults.writeFates = [{ nth: 2, fate: "dropped", earlier: 1 }];
  const out: any = await run(next, target);
  faults.writeFates = [];
  return { slide: slides[0], out, before, run, next };
}

describe("a redrawn chart the host rolled back, settled bare", () => {
  it("an ungrouped chart gets its parts list, origin and scene back, and its next Update leaves one chart", async () => {
    const { slide, out, before, run, next } = await deckWithBareUpdate(true);
    expect(out[0].lost).toBeUndefined();
    expect(out[0].partsUnlisted).toBeUndefined();
    const tags = anchorOf(slide).tagStore;
    expect(tags.has(CHART_PARTS_TAG), "no parts list on the anchor").toBe(true);
    expect(tags.has(CHART_ORIGIN_TAG), "no origin on the anchor").toBe(true);
    expect(tags.has(CHART_SCENE_TAG), "no scene tag on the anchor").toBe(true);
    await run({ ...next, title: "again" }, out[0]);
    expect(live(slide).length, "the second Update left the first one's shapes beside the new chart").toBe(before);
  });

  it("a grouped chart gets its origin and scene tag back", async () => {
    const { slide, out } = await deckWithBareUpdate(false);
    expect(out[0].lost).toBeUndefined();
    const tags = anchorOf(slide).tagStore;
    expect(tags.has(CHART_ORIGIN_TAG), "no origin on the group").toBe(true);
    expect(tags.has(CHART_SCENE_TAG), "no scene tag on the group").toBe(true);
  });

  it("says so when the parts list cannot be written again", async () => {
    // The update's own draw writes the list; every later write of it is refused.
    const { out } = await deckWithBareUpdate(true, () => {
      let writes = 0;
      faults.refuseTagNames = { includes: (k: string) => k === CHART_PARTS_TAG && ++writes > 1 } as unknown as string[];
    });
    expect(out[0].lost).toBeUndefined();
    expect(out[0].partsUnlisted, "the answer says nothing of a list it could not save").toBe(true);
  });
});
