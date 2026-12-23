// @vitest-environment jsdom
import { afterEach, describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { faults, hostSlideSize, installHost, makeSlide, type FakeShape } from "./helpers/office-host";
import { bootPane } from "./helpers/pane-boot";

/**
 * A CHART THE DRAWING CONTEXT COULD NOT LIST IS GROUPED LATER, IN A CONTEXT OF ITS OWN.
 *
 * Real PowerPoint for the web, 2026-12-23: after a redraw (delete, then ten shapes a sync) the slide listed as EMPTY in the context that
 * deleted, four tries over 5.6 s, so grouping was given up ("no member handle this host will accept") and the chart was left loose.
 * Two seconds later, after the tags, the same slide listed all 40 of the chart's shapes. `faults.listsEmptyInTheContextThatChangedTheSlide`
 * is that host. Insert, Update, Explode and Same scale all draw through `groupAndTagAll`, so all four are asked.
 *
 * The group must be the anchor exactly as an ordinary grouped chart's: it holds the config, a draw nonce and the origin, the members
 * hold none of them, and the target handed back names the group.
 */
afterEach(async () => {
  faults.selectedSlidesLoadable = false;
  faults.groupHidesChildren = false;
  (await import("../src/render/host-timing"))._setBatchTimeoutForTest(45_000);
});

const PNG = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";
const CONFIG = "POWERCHART_CONFIG";
const DRAW = "POWERCHART_DRAW";
const OWNER = "POWERCHART_OWNER";
const PARTS = "POWERCHART_PARTS";

async function setup(cold: boolean) {
  const slides = [makeSlide("s1"), makeSlide("s2")];
  installHost(slides, [], slides[0]);
  faults.groupHidesChildren = false;
  faults.selectedSlidesLoadable = true;
  faults.listsEmptyInTheContextThatChangedTheSlide = cold;
  hostSlideSize.cx = 12192000;
  hostSlideSize.cy = 6858000;
  await bootPane();
  const R = await import("../src/render/powerpoint");
  R._resetSlideSizeCache();
  const cfg = JSON.parse(JSON.stringify(sampleConfig("heatmap")));
  cfg.title = "A";
  return { R, slides, cfg };
}

/** The slide's live top-level groups, and whether they hold exactly what was drawn. */
function liveGroups(sl: { created: FakeShape[] }): FakeShape[] {
  const inside = new Set(sl.created.flatMap((s) => ((s.grouped ?? []) as { id?: string }[]).map((c) => String(c.id))));
  return sl.created.filter((s) => !s.deleted && s.type === "group" && !inside.has(String(s.id)));
}

function expectOrdinaryGroup(sl: { created: FakeShape[] }, nodes: number, shapeId: string | undefined) {
  const groups = liveGroups(sl);
  expect(groups, "the chart was not grouped").toHaveLength(1);
  const g = groups[0];
  expect(g.id).toBe(shapeId);
  expect((g.grouped as unknown[]).length).toBe(nodes);
  expect(g.tagStore.get(CONFIG), "the group carries the config").toBeTruthy();
  expect(g.tagStore.get(DRAW), "the group carries a draw nonce").toBeTruthy();
  expect(g.tagStore.get(PARTS), "a grouped chart has no parts list").toBeUndefined();
  for (const m of g.grouped as FakeShape[]) {
    for (const key of [CONFIG, PARTS, DRAW, OWNER])
      expect(m.tagStore.get(key), `a member still holds ${key}`).toBeUndefined();
  }
}

describe("a chart the drawing context could not list is grouped late", () => {
  it("Insert: the chart ends as one group holding its config, and the target is the group", async () => {
    const { R, slides, cfg } = await setup(true);
    const scene = buildChart(cfg);
    const target = (await R.insertSceneIntoSlide(scene, {
      tagData: JSON.stringify(cfg),
      slideId: "s1",
      left: 20,
      top: 20,
    })) as { shapeId: string; looseShapes?: number; lost?: string; partIds?: string[] };
    expectOrdinaryGroup(slides[0], scene.nodes.length, target?.shapeId);
    expect(target.looseShapes).toBeUndefined();
    expect(target.lost).toBeUndefined();
    expect(target.partIds).toBeUndefined();
  }, 60000);

  it("Update: a redraw after the delete ends grouped too, with the config on the group", async () => {
    const { R, slides, cfg } = await setup(false);
    const t0 = (await R.insertSceneIntoSlide(buildChart(cfg), {
      tagData: JSON.stringify(cfg),
      slideId: "s1",
      left: 20,
      top: 20,
    })) as never;
    faults.listsEmptyInTheContextThatChangedTheSlide = true;
    faults.groupHidesChildren = true; // a redraw, not an in-place edit
    const next = JSON.parse(JSON.stringify(cfg));
    next.title = "B";
    next.width = (cfg.width ?? 480) - 20;
    const scene = buildChart(next);
    const target = (await R.updateChartInSlide(scene, t0, { tagData: JSON.stringify(next) })) as {
      shapeId: string;
      looseShapes?: number;
      lost?: string;
    };
    faults.groupHidesChildren = false;
    expectOrdinaryGroup(slides[0], scene.nodes.length, target.shapeId);
    expect(target.looseShapes).toBeUndefined();
    expect(target.lost).toBeUndefined();
  }, 60000);

  it("Explode: the exploded shapes end grouped, and Same scale: each redrawn chart does", async () => {
    const { R, slides, cfg } = await setup(false);
    cfg.render = "image";
    const picture = (await R.insertSceneIntoSlide(buildChart(cfg), {
      tagData: JSON.stringify(cfg),
      slideId: "s1",
      left: 20,
      top: 20,
      pictureBase64: PNG,
    })) as never;
    faults.listsEmptyInTheContextThatChangedTheSlide = true;
    const shapes = JSON.parse(JSON.stringify(cfg));
    delete shapes.render;
    const scene = buildChart(shapes);
    const [exploded] = (await R.updateChartsInSlides([
      { scene, target: picture, opts: { tagData: JSON.stringify(shapes) } },
    ])) as { shapeId: string; looseShapes?: number }[];
    expectOrdinaryGroup(slides[0], scene.nodes.length, exploded.shapeId);
    expect(exploded.looseShapes).toBeUndefined();
  }, 60000);

  it("control: a host that lists at once groups it the ordinary way, in the same number of contexts", async () => {
    const { R, slides, cfg } = await setup(false);
    const { trips } = await import("./helpers/office-host");
    const before = trips.contexts;
    const scene = buildChart(cfg);
    const target = (await R.insertSceneIntoSlide(scene, {
      tagData: JSON.stringify(cfg),
      slideId: "s1",
      left: 20,
      top: 20,
    })) as { shapeId: string };
    expectOrdinaryGroup(slides[0], scene.nodes.length, target.shapeId);
    expect(trips.contexts - before, "a healthy host paid for a late stage").toBeLessThanOrEqual(3);
  }, 60000);

  it("a shape the draw cannot prove is its own keeps the chart loose, as today", async () => {
    const { R, slides, cfg } = await setup(true);
    const scene = buildChart(cfg);
    // The host refuses the owner tags of the parts: nothing proves a part is this draw's.
    faults.refuseTagNames = [OWNER];
    const target = (await R.insertSceneIntoSlide(scene, {
      tagData: JSON.stringify(cfg),
      slideId: "s1",
      left: 20,
      top: 20,
    })) as { shapeId: string; looseShapes?: number };
    faults.refuseTagNames = [];
    expect(liveGroups(slides[0]), "grouped shapes nothing proved were ours").toHaveLength(0);
    expect(target.looseShapes).toBeGreaterThan(0);
  }, 60000);
});
