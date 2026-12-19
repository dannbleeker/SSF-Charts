// @vitest-environment jsdom
/**
 * An identical parts list is owned by ONE chart, and that chart cannot be picked
 * by the one who writes the list.
 *
 * The proof used to be "the listed shapes sit around MY anchor where MY stored
 * scene puts them". Both halves are the claimant's own: its config tag is
 * attacker-controlled, and a scene is only as honest as the config it was built
 * from. A chart A whose config is B's plus gridlines draws every named node where
 * B's does, but its FIRST node (the origin the proof measures from) is a gridline,
 * so every offset is shifted by the same 71.5 pt; dragging A's anchor 71.5 pt up
 * made B's own shapes fit A's scene, and A's Update deleted B's parts.
 *
 * The rule now: A owns an identical list only when A's parts fit A's stored scene
 * AND no peer sharing that list fits ITS OWN stored scene. A real Ctrl+D copy is
 * offset, so it does not fit its own scene and the original owns; the victim
 * fits its own, so a forger is refused. When nobody qualifies, nothing is deleted.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import {
  CHART_PARTS_TAG,
  CHART_TAG,
  insertSceneIntoSlide,
  listChartsInDeck,
  updateChartsInSlides,
} from "../src/render/powerpoint";
import { buildChart, DEFAULT_SIZE } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { faults, installHost, makeSlide } from "./helpers/office-host";

afterEach(() => {
  vi.unstubAllGlobals();
  faults.refuseGroups = 0;
});

const cfgB = {
  kind: "stacked",
  ...DEFAULT_SIZE,
  data: {
    categories: ["A", "B", "C"],
    series: [
      { name: "S1", values: [3, 4, 5] },
      { name: "S2", values: [1, 2, 3] },
    ],
  },
} as ChartConfig;
/** B's own config plus gridlines: every named node lands where B's does, and node 0 does not. */
const cfgA = { ...cfgB, decorations: { gridlines: true } } as ChartConfig;

const corner = (n: { kind: string } & Record<string, number>): [number, number] =>
  n.kind === "ellipse"
    ? [n.cx - n.rx, n.cy - n.ry]
    : n.kind === "line"
      ? [Math.min(n.x1, n.x2), Math.min(n.y1, n.y2)]
      : [n.x, n.y];

/** A loose chart drawn onto an empty slide: the host refuses to group, as it does on the web. */
async function drawLoose(slide: ReturnType<typeof makeSlide>, config: ChartConfig, at?: { left: number; top: number }) {
  const before = slide.created.length;
  faults.refuseGroups = 1000;
  await insertSceneIntoSlide(buildChart(config), { tagData: JSON.stringify(config), ...at });
  faults.refuseGroups = 0;
  const shapes = slide.created.slice(before);
  return { shapes, anchor: shapes.find((s) => s.tagStore.get(CHART_TAG))! };
}

async function updateOf(anchorId: string, config: ChartConfig) {
  const found = (await listChartsInDeck()).charts.filter((c) => c.target.shapeId === anchorId);
  expect(found, "the chart was not found").toHaveLength(1);
  await updateChartsInSlides([
    { scene: buildChart(config), target: found[0].target, opts: { tagData: JSON.stringify(config) } },
  ]);
}

describe("a forged ownership proof", () => {
  it("a config that shifts node 0 and an anchor dragged to match does not make B's parts A's", async () => {
    const slide = makeSlide("s1");
    installHost([slide], [], slide, (v) => v !== "1.8");
    const b = await drawLoose(slide, cfgB);
    const a = await drawLoose(slide, cfgA);
    const bParts = b.shapes.filter((s) => s !== b.anchor);
    // How far A's scene puts a bar from ITS node 0, against how far B's does from its own.
    const sceneA = buildChart(cfgA);
    const sceneB = buildChart(cfgB);
    const rel = (scene: typeof sceneA) => {
      const bar = scene.nodes.findIndex((n) => n.name === "seg-0-0");
      const [x, y] = corner(scene.nodes[bar] as never);
      const [x0, y0] = corner(scene.nodes[0] as never);
      return [x - x0, y - y0];
    };
    const dx = rel(sceneA)[0] - rel(sceneB)[0];
    const dy = rel(sceneA)[1] - rel(sceneB)[1];
    expect(Math.hypot(dx, dy), "the fixture needs node 0 to move").toBeGreaterThan(10);
    (a.anchor as unknown as { left: number }).left = (b.anchor as unknown as { left: number }).left - dx;
    (a.anchor as unknown as { top: number }).top = (b.anchor as unknown as { top: number }).top - dy;
    a.anchor.tagStore.set(CHART_PARTS_TAG, b.anchor.tagStore.get(CHART_PARTS_TAG)!);
    await updateOf(a.anchor.id, cfgA);
    expect(
      bParts.filter((s) => s.deleted).map((s) => s.name),
      "B's parts were deleted by an update of A",
    ).toEqual([]);
  });

  it("the honest control: A's own scene is B's, and an anchor 71.5 pt off is refused as before", async () => {
    const slide = makeSlide("s1");
    installHost([slide], [], slide, (v) => v !== "1.8");
    const b = await drawLoose(slide, cfgB);
    const a = await drawLoose(slide, cfgB);
    (a.anchor as unknown as { top: number }).top = (b.anchor as unknown as { top: number }).top - 71.5;
    a.anchor.tagStore.set(CHART_PARTS_TAG, b.anchor.tagStore.get(CHART_PARTS_TAG)!);
    await updateOf(a.anchor.id, cfgB);
    expect(b.shapes.filter((s) => s !== b.anchor && s.deleted)).toEqual([]);
  });

  it("a peer whose config the host would not read counts as fitting: what is not known blocks", async () => {
    const slide = makeSlide("s1");
    installHost([slide], [], slide, (v) => v !== "1.8");
    const b = await drawLoose(slide, cfgB);
    const a = await drawLoose(slide, cfgA);
    const bParts = b.shapes.filter((s) => s !== b.anchor);
    const sceneA = buildChart(cfgA);
    const sceneB = buildChart(cfgB);
    const rel = (scene: typeof sceneA) => {
      const bar = scene.nodes.findIndex((n) => n.name === "seg-0-0");
      const [x, y] = corner(scene.nodes[bar] as never);
      const [x0, y0] = corner(scene.nodes[0] as never);
      return [x - x0, y - y0];
    };
    (a.anchor as unknown as { left: number }).left =
      (b.anchor as unknown as { left: number }).left - (rel(sceneA)[0] - rel(sceneB)[0]);
    (a.anchor as unknown as { top: number }).top =
      (b.anchor as unknown as { top: number }).top - (rel(sceneA)[1] - rel(sceneB)[1]);
    a.anchor.tagStore.set(CHART_PARTS_TAG, b.anchor.tagStore.get(CHART_PARTS_TAG)!);
    // B's config is now too large to be one: B cannot show that it fits its own scene.
    b.anchor.tagStore.set(CHART_TAG, " ".repeat(33 * 1024 * 1024) + JSON.stringify(cfgB));
    await updateOf(a.anchor.id, cfgA);
    expect(bParts.filter((s) => s.deleted).length, "B's parts were deleted by an update of A").toBe(0);
  });

  it("the victim still updates cleanly beside the forger", async () => {
    const slide = makeSlide("s1");
    installHost([slide], [], slide, (v) => v !== "1.8");
    const b = await drawLoose(slide, cfgB, { left: 20, top: 20 });
    const a = await drawLoose(slide, cfgA, { left: 330, top: 200 });
    a.anchor.tagStore.set(CHART_PARTS_TAG, b.anchor.tagStore.get(CHART_PARTS_TAG)!);
    const next = { ...cfgB, data: { ...cfgB.data, categories: ["A", "B", "C", "D"] } } as ChartConfig;
    next.data.series = cfgB.data.series.map((s) => ({ ...s, values: [...s.values, 2] }));
    await updateOf(b.anchor.id, next);
    expect(
      b.shapes.filter((s) => s !== b.anchor && !s.deleted),
      "an old part of B was left under its redraw",
    ).toEqual([]);
    expect(
      a.shapes.filter((s) => s.deleted),
      "the other chart's shapes were touched",
    ).toEqual([]);
  });
});
