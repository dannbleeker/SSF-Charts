// @vitest-environment jsdom
/**
 * The write of an ungrouped chart's parts list, when its sync never ANSWERED.
 *
 * `keepPartsListed` answered `partsUnlisted` ("PowerPoint would not save the list of this chart's shapes, so the next Update
 * will leave the old shapes") for a write whose sync timed out, which may have landed. A refusal is a fact about the request,
 * silence is a fact about the host: silence is `partsUnlistedUnknown` ("did not confirm ... may leave the old shapes").
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";
import { CHART_PARTS_TAG } from "../src/render/chart-tags";
import { _setBatchTimeoutForTest } from "../src/render/host-timing";
import { keepPartsListed } from "../src/render/parts-list-kept";
import { insertSceneIntoSlide } from "../src/render/powerpoint";
import { shapesLeftSentences } from "../src/taskpane/failed-draw";
import { faults, installHost, makeSlide, stallSyncOn, trips } from "./helpers/office-host";

afterEach(() => {
  _setBatchTimeoutForTest(45_000);
  stallSyncOn.clear();
  faults.refuseGroups = 0;
  faults.refuseTagNames = [];
  vi.unstubAllGlobals();
});

const heat: ChartConfig = { ...sampleConfig("heatmap"), title: "t0" };

async function ungroupedChart() {
  const slide = makeSlide("s1");
  installHost([slide], [], slide);
  faults.refuseGroups = 100000;
  const target = await insertSceneIntoSlide(buildChart(heat), { tagData: JSON.stringify(heat), left: 43, top: 28 });
  faults.refuseGroups = 0;
  const anchor = slide.created.find((s) => !s.deleted && s.id === target!.shapeId)!;
  anchor.tagStore.delete(CHART_PARTS_TAG);
  return { slide, target: target!, anchor };
}

describe("keepPartsListed", () => {
  it("a write whose sync timed out (and landed) is unknown, not 'would not save'", async () => {
    const { target, anchor } = await ungroupedChart();
    _setBatchTimeoutForTest(15);
    stallSyncOn.add(trips.syncs + 1);
    const out = await keepPartsListed(target);
    await new Promise((r) => setTimeout(r, 100));
    expect(anchor.tagStore.has(CHART_PARTS_TAG), "precondition: the stalled write landed").toBe(true);
    expect(out.partsUnlisted, "the host never answered: it did not refuse").toBeUndefined();
    expect(out.partsUnlistedUnknown).toBe(true);
    const said = shapesLeftSentences(out).join(" ");
    expect(said).toMatch(/did not confirm the list/);
    expect(said).toMatch(/may leave the old shapes/);
    expect(said).not.toMatch(/would not save/);
  }, 60000);

  it("CONTROL: a write the host refused still says it would not save the list", async () => {
    const { target } = await ungroupedChart();
    faults.refuseTagNames = [CHART_PARTS_TAG];
    const out = await keepPartsListed(target);
    expect(out.partsUnlisted).toBe(true);
    expect(out.partsUnlistedUnknown).toBeUndefined();
    expect(shapesLeftSentences(out).join(" ")).toMatch(/would not save the list of this chart's shapes/);
  }, 60000);

  it("CONTROL: a write that is answered lists the parts and says nothing", async () => {
    const { target, anchor } = await ungroupedChart();
    const out = await keepPartsListed(target);
    expect(anchor.tagStore.has(CHART_PARTS_TAG)).toBe(true);
    expect(out.partsUnlisted).toBeUndefined();
    expect(out.partsUnlistedUnknown).toBeUndefined();
  }, 60000);
});
