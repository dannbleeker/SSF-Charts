/**
 * A hostile parts list that names ANOTHER chart's anchor id must not stop that
 * chart's own parts tag from being read.
 *
 * `partsNamedByAnotherChart` reads the parts tag of every top-level shape on the
 * slide that is not one of the updated chart's own. It used to take "own" to be
 * every id the updated chart's (attacker-controlled) list named, so a list that
 * included victim B's anchor id skipped B's tag, `overlapVerdict` never ran, and
 * B's parts were deleted with A's. The set of shapes that are never read is now
 * the update entries' own anchors, and nothing a tag says.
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
import { installHost, makeSlide } from "./helpers/office-host";

afterEach(() => vi.unstubAllGlobals());

const config: ChartConfig = {
  kind: "stacked",
  ...DEFAULT_SIZE,
  data: {
    categories: ["A", "B"],
    series: [
      { name: "S1", values: [3, 4] },
      { name: "S2", values: [1, 2] },
    ],
  },
};

async function twoCharts() {
  const slide = makeSlide("s1");
  installHost([slide], [], slide, (v) => v !== "1.8");
  const scene = buildChart(config);
  await insertSceneIntoSlide(scene, { tagData: "cfgB" });
  const nB = slide.created.length;
  const B = slide.created.slice(0, nB);
  const bAnchor = B.find((s) => s.tagStore.get(CHART_TAG))!;
  await insertSceneIntoSlide(scene, { tagData: "cfgA" });
  const aAnchor = slide.created.slice(nB).find((s) => s.tagStore.get(CHART_TAG))!;
  return { scene, B, bAnchor, aAnchor };
}

describe("a hostile chart A that lists victim B's parts", () => {
  it.each([false, true])("leaves B's parts alone (list also names B's anchor id: %s)", async (withAnchor) => {
    const w = await twoCharts();
    const bParts = w.B.filter((s) => s !== w.bAnchor);
    expect(bParts.length).toBeGreaterThan(2);
    expect(w.bAnchor.tagStore.get(CHART_PARTS_TAG)).toBeTruthy();
    w.aAnchor.tagStore.set(
      CHART_PARTS_TAG,
      JSON.stringify([...(withAnchor ? [w.bAnchor.id] : []), ...bParts.map((s) => s.id)]),
    );
    const found = (await listChartsInDeck()).charts.filter((c) => c.target.shapeId === w.aAnchor.id);
    await updateChartsInSlides([{ scene: w.scene, target: found[0].target, opts: { tagData: "cfgA" } }]);
    expect(bParts.filter((s) => s.deleted).map((s) => s.name)).toEqual([]);
    expect(w.bAnchor.deleted).toBeFalsy();
  });
});
