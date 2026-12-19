// @vitest-environment jsdom
/**
 * A chart drawn by the build before nonces: its parts' owner is the bare anchor id and its
 * anchor holds no `POWERCHART_DRAW`.
 *
 * With no nonce to compare, the bare id equal to the updating anchor's own id IS the proof it
 * was before nonces existed ("mine"), and it stays so after an ordinary Ctrl+D: the copy has a
 * new id, so it never matches, and the original deletes its own old parts whatever the
 * copy's identical list says. A bare id on an anchor that DOES hold a nonce is no proof.
 * Residual, as it was before nonces: a freed id plus a bare owner can be taken by a forger.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import {
  CHART_DRAW_TAG,
  CHART_OWNER_TAG,
  CHART_TAG,
  insertSceneIntoSlide,
  listChartsInDeck,
  updateChartsInSlides,
} from "../src/render/powerpoint";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";
import { ctrlD } from "./helpers/ctrl-d";
import { faults, installHost, makeSlide } from "./helpers/office-host";

afterEach(() => {
  vi.unstubAllGlobals();
  faults.refuseGroups = 0;
});

type Slide = ReturnType<typeof makeSlide>;
type Shape = Slide["created"][number];
const alive = (shapes: Shape[]) => shapes.filter((s) => !s.deleted).length;
// A different kind is redrawn; a title edit alone is taken in place and deletes nothing.
const SWAP = { clustered: "pie", pie: "doughnut", line: "pie", stacked: "pie" } as const;
const KINDS = ["clustered", "pie", "line", "stacked"] as const;

async function previousBuildChart(kind: (typeof KINDS)[number], nonce: boolean) {
  const cfg = { ...sampleConfig(kind), title: "T" } as ChartConfig;
  const slide = makeSlide("s1");
  installHost([slide], [], slide);
  faults.refuseGroups = 1000;
  await insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), left: 20, top: 20 });
  faults.refuseGroups = 0;
  const shapes = slide.created.slice();
  const anchor = shapes.find((s) => s.tagStore.get(CHART_TAG))!;
  for (const s of shapes) if (s.tagStore.get(CHART_OWNER_TAG)) s.tagStore.set(CHART_OWNER_TAG, anchor.id);
  if (!nonce) anchor.tagStore.delete(CHART_DRAW_TAG);
  const next = { ...cfg, title: "Edited", kind: SWAP[kind] } as ChartConfig;
  return { slide, shapes, anchor, cfg, next };
}

async function update(anchorId: string, config: ChartConfig) {
  const found = (await listChartsInDeck()).charts.filter((c) => c.target.shapeId === anchorId);
  expect(found, "the chart was not found").toHaveLength(1);
  faults.refuseGroups = 1000;
  await updateChartsInSlides([
    { scene: buildChart(config), target: found[0].target, opts: { tagData: JSON.stringify(config) } },
  ]);
  faults.refuseGroups = 0;
}

describe.each(KINDS)("%s drawn by the build before nonces", (kind) => {
  it("the original, copied with Ctrl+D, deletes its own old parts and none of the copy's", async () => {
    const { slide, shapes, anchor, next } = await previousBuildChart(kind, false);
    const copy = ctrlD(slide, shapes, 330, 180).map((p) => p.copy) as unknown as Shape[];
    await update(anchor.id, next);
    expect(alive(copy), "the copy lost shapes").toBe(copy.length);
    expect(alive(shapes), "old parts of the original left behind").toBe(0);
  });

  it("the copy first leaves the original whole, then the original deletes its own", async () => {
    const { slide, shapes, anchor, next } = await previousBuildChart(kind, false);
    const pairs = ctrlD(slide, shapes, 330, 180);
    const copyAnchor = pairs.find((p) => p.from === anchor)!.copy as unknown as Shape;
    await update(copyAnchor.id, next);
    expect(alive(shapes), "the copy's update reached the original").toBe(shapes.length);
    await update(anchor.id, { ...next, title: "Edited twice" });
    expect(alive(shapes), "old parts of the original left behind").toBe(0);
  });

  it("with no copy it updates cleanly, as before", async () => {
    const { shapes, anchor, next } = await previousBuildChart(kind, false);
    await update(anchor.id, next);
    expect(alive(shapes)).toBe(0);
  });

  it("a bare id on an anchor that holds a nonce is no proof: nothing is deleted on a copy's say-so", async () => {
    const { slide, shapes, anchor, next } = await previousBuildChart(kind, true);
    const copy = ctrlD(slide, shapes, 330, 180).map((p) => p.copy) as unknown as Shape[];
    await update(anchor.id, next);
    expect(alive(copy), "the copy lost shapes").toBe(copy.length);
    expect(alive(shapes), "bare ids deleted under a nonce").toBeGreaterThan(0);
  });
});
