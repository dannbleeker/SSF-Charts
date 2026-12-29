// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { settleTiming } from "../src/render/draw-first";
import { _setBatchTimeoutForTest, _setReadbackTimeoutForTest } from "../src/render/host-timing";
import {
  CHART_DRAW_TAG,
  CHART_OWNER_TAG,
  CHART_PARTS_TAG,
  CHART_TAG,
  insertSceneIntoSlide,
  listChartsInDeck,
  updateChartInSlide,
  updateChartsInSlides,
} from "../src/render/powerpoint";
import { setTracing, traceLog } from "../src/core/trace";
import { faults, installHost, makeSlide, stallSyncOn, trips, type FakeShape } from "./helpers/office-host";

/**
 * A GROUPING SYNC THAT TIMED OUT, AND THE GROUP THAT LANDED LATE, LEFT A CHART NOTHING COULD FIND.
 *
 * The grouping sync gave no answer, the chart was treated as ungrouped and its config written on the anchor, and then the group landed:
 * the anchor with the only config sat inside an untagged group, `listChartsInDeck` found nothing, and no note said so. Insert, Update and
 * Same scale draw through the same grouping, so all three are asked. The stalled sync is named by the trace, not by its number alone.
 */
beforeEach(() => {
  _setBatchTimeoutForTest(25);
  _setReadbackTimeoutForTest(25);
  settleTiming.pauses = [0, 5, 5];
  faults.groupHidesChildren = true;
  setTracing(true);
});
afterEach(() => {
  faults.groupHidesChildren = false;
  stallSyncOn.clear();
  _setBatchTimeoutForTest(45_000);
  _setReadbackTimeoutForTest(90_000);
  settleTiming.pauses = [0, 500, 1000, 2000, 3000, 4000];
});

const live = (slide: { created: FakeShape[] }) => slide.created.filter((s) => !s.deleted);
const topGroups = (slide: { created: FakeShape[] }) => {
  const inside = new Set(
    slide.created.flatMap((s) => ((s.grouped ?? []) as { id?: string }[]).map((c) => String(c.id))),
  );
  return live(slide).filter((s) => s.type === "group" && !inside.has(String(s.id)));
};
const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms));

/** The chart is one group holding the config and a nonce, whose members hold none of the chart's tags. */
function expectOneGroupThatIsTheChart(slide: { created: FakeShape[] }, members: number) {
  const groups = topGroups(slide);
  expect(groups, "the chart is not one group").toHaveLength(1);
  const g = groups[0];
  expect(g.tagStore.get(CHART_TAG), "the group holds no config").toBeTruthy();
  expect(g.tagStore.get(CHART_DRAW_TAG), "the group holds no nonce").toBeTruthy();
  expect(g.tagStore.get(CHART_PARTS_TAG), "a grouped chart has no parts list").toBeUndefined();
  expect((g.grouped as unknown[]).length).toBe(members);
  for (const m of g.grouped as FakeShape[])
    for (const key of [CHART_TAG, CHART_PARTS_TAG, CHART_DRAW_TAG, CHART_OWNER_TAG])
      expect(m.tagStore.get(key), `a member still holds ${key}`).toBeUndefined();
  return g;
}

const stackedConfig = () => JSON.parse(JSON.stringify(sampleConfig("stacked"))) as any;

/** Whether the sync stalled in the run just made was the grouping one. */
function stalledTheGrouping(since: number): boolean {
  return traceLog(0)
    .entries.slice(since)
    .some(
      (e) => /gave up waiting/.test(e.message) && /grouping the chart's shapes/.test(String((e.data as any)?.what)),
    );
}

describe("a grouping sync that timed out", () => {
  it("Insert: the late group is the chart, tagged, found, and the next Update leaves one chart", async () => {
    const slides = [makeSlide("s1")];
    installHost(slides, [], slides[0]);
    const cfg = stackedConfig();
    const scene = buildChart(cfg);
    const mark = traceLog(0).entries.length;
    stallSyncOn.add(trips.syncs + 16);
    const target: any = await insertSceneIntoSlide(scene, {
      tagData: JSON.stringify(cfg),
      slideId: "s1",
      left: 20,
      top: 40,
    });
    expect(stalledTheGrouping(mark), "the stall was not on the grouping sync").toBe(true);
    await sleep(300);
    const group = expectOneGroupThatIsTheChart(slides[0], scene.nodes.length);
    expect(live(slides[0]).length, "a second copy was drawn").toBe(scene.nodes.length + 1);
    const found = (await listChartsInDeck()).charts;
    expect(found).toHaveLength(1);
    expect(found[0].target.shapeId).toBe(group.id);
    expect(target.shapeId, "the answer names the anchor inside the group").toBe(group.id);
    expect(target.lost).toBeUndefined();
    expect(target.partIds).toBeUndefined();
    expect(target.looseShapes).toBeUndefined();
    const next = { ...cfg, title: "B", width: (cfg.width ?? 480) - 40 };
    await updateChartInSlide(buildChart(next), found[0].target, { tagData: JSON.stringify(next) });
    expect(topGroups(slides[0])).toHaveLength(1);
    expect(live(slides[0]).length, "the Update left the old shapes beside the new chart").toBe(scene.nodes.length + 1);
  });

  it("Update: the redrawn chart is the late group, and the old chart is gone", async () => {
    const slides = [makeSlide("s1")];
    installHost(slides, [], slides[0]);
    const cfg = stackedConfig();
    await insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), slideId: "s1", left: 20, top: 40 });
    const t = (await listChartsInDeck()).charts[0].target;
    const next = { ...cfg, title: "B", width: (cfg.width ?? 480) - 40 };
    const scene = buildChart(next);
    const mark = traceLog(0).entries.length;
    stallSyncOn.add(trips.syncs + 13);
    const out: any = await updateChartInSlide(scene, t, { tagData: JSON.stringify(next) });
    expect(stalledTheGrouping(mark), "the stall was not on the grouping sync").toBe(true);
    await sleep(300);
    const group = expectOneGroupThatIsTheChart(slides[0], scene.nodes.length);
    expect(live(slides[0]).length, "two copies on the slide").toBe(scene.nodes.length + 1);
    const found = (await listChartsInDeck()).charts;
    expect(found).toHaveLength(1);
    expect(found[0].target.shapeId).toBe(group.id);
    expect(out.lost).toBeUndefined();
    expect(out.shapeId).toBe(group.id);
    // The next Update works on what the answer named.
    await updateChartInSlide(buildChart({ ...next, title: "C" }), out, {
      tagData: JSON.stringify({ ...next, title: "C" }),
    });
    expect(live(slides[0]).length).toBe(scene.nodes.length + 1);
  });

  it("Same scale (one chart per call): the late group is the chart, and its neighbour is untouched", async () => {
    const slides = [makeSlide("s1")];
    installHost(slides, [], slides[0]);
    const cfg = stackedConfig();
    await insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), slideId: "s1", left: 20, top: 40 });
    const other = { ...cfg, title: "Neighbour" };
    await insertSceneIntoSlide(buildChart(other), {
      tagData: JSON.stringify(other),
      slideId: "s1",
      left: 520,
      top: 40,
    });
    const charts = (await listChartsInDeck()).charts;
    expect(charts).toHaveLength(2);
    const mine = charts.find((c) => String(c.target.left) === "20")!.target;
    const next = { ...cfg, width: (cfg.width ?? 480) - 40 };
    const scene = buildChart(next);
    const mark = traceLog(0).entries.length;
    stallSyncOn.add(trips.syncs + 13);
    const out: any = await updateChartsInSlides([{ scene, target: mine, opts: { tagData: JSON.stringify(next) } }]);
    expect(stalledTheGrouping(mark), "the stall was not on the grouping sync").toBe(true);
    await sleep(300);
    expect(topGroups(slides[0]), "the neighbour or the chart is not one group").toHaveLength(2);
    expect(live(slides[0]).length, "two copies on the slide").toBe(2 * (scene.nodes.length + 1));
    expect((await listChartsInDeck()).charts).toHaveLength(2);
    expect(out[0].lost).toBeUndefined();
  });

  it("an answered grouping costs no extra round trip", async () => {
    // Counted: insert 20 syncs, 8 of them to find the named slide again before a step (`followSlide`), Update 21 (22 when the host lists a group's members), the same each way.
    // The extra listing a traced run takes after its tags is not what is counted.
    setTracing(false);
    const slides = [makeSlide("s1")];
    installHost(slides, [], slides[0]);
    faults.groupHidesChildren = false;
    const cfg = stackedConfig();
    let start = trips.syncs;
    await insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), slideId: "s1", left: 20, top: 40 });
    expect(trips.syncs - start).toBe(20);
    const t = (await listChartsInDeck()).charts[0].target;
    const next = { ...cfg, title: "B", width: (cfg.width ?? 480) - 40 };
    start = trips.syncs;
    await updateChartInSlide(buildChart(next), t, { tagData: JSON.stringify(next) });
    expect(trips.syncs - start).toBe(22);
  });
});
