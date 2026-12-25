// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { estimateOfficeShapes } from "../src/core/scene";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";
import {
  _resetSlideSizeCache,
  insertSceneIntoSlide,
  listChartsInDeck,
  updateChartInSlide,
} from "../src/render/powerpoint";
import { shapesLeftSentences } from "../src/taskpane/failed-draw";
import { faults, installHost, makeSlide } from "./helpers/office-host";

/**
 * AN UPDATE WHOSE NEW SHAPE COULD NOT BE READ BACK LEFT THE OLD CHART'S OTHER SHAPES AND SAID NOTHING OF THEM.
 *
 * An ungrouped chart with no saved list of parts loses only its anchor at Update; the rest of it stays on the slide
 * and the answer says how many. When PowerPoint also would not return the new shape's id (`refuseIdLeftTopLoads`) and
 * grouping was refused, the answer was built by the branch for "no target", which returned before the leftovers were
 * worked out: 36 shapes became 71 and the note only said "would not say where the new chart landed". With one refused
 * read the new shape was found and the count was there, so the same slide read differently by how many reads failed.
 */
afterEach(() => {
  vi.unstubAllGlobals();
  faults.refuseGroups = 0;
  faults.refuseIdLeftTopLoads = 0;
});

const live = (s: { deleted?: boolean; type?: string }) => !s.deleted && s.type !== "group";
const cfgOf = (kind: string, title: string): ChartConfig => ({
  ...(JSON.parse(JSON.stringify(sampleConfig(kind as never))) as ChartConfig),
  title,
  width: 480,
  height: 300,
});

async function updateWithUnreadableIds(kind: string, idLoads: number) {
  const slide = makeSlide("s1");
  installHost([slide], [], slide);
  _resetSlideSizeCache();
  const c1 = cfgOf(kind, "A");
  faults.refuseGroups = 100000;
  await insertSceneIntoSlide(buildChart(c1), { tagData: JSON.stringify(c1), left: 20, top: 20, slideId: "s1" });
  faults.refuseGroups = 0;
  // No saved list of parts: the old chart is ungrouped and only its anchor can be proven its own.
  for (const s of slide.created) s.tagStore.delete("POWERCHART_PARTS");
  const found = (await listChartsInDeck()).charts[0]!;
  const c2 = cfgOf(kind, "B");
  const scene = buildChart(c2);
  faults.refuseIdLeftTopLoads = idLoads;
  faults.refuseGroups = 100000;
  const next = await updateChartInSlide(scene, found.target, { tagData: JSON.stringify(c2) });
  faults.refuseIdLeftTopLoads = 0;
  faults.refuseGroups = 0;
  return { next, extra: slide.created.filter(live).length - estimateOfficeShapes(scene) };
}

describe("an update whose new shape could not be read back still names the old chart's leftover", () => {
  for (const kind of ["line", "stacked", "clustered"]) {
    for (const idLoads of [1, 2, 3]) {
      it(`${kind}, ${idLoads} refused id read(s): the stated count is the shapes really left`, async () => {
        const { next, extra } = await updateWithUnreadableIds(kind, idLoads);
        expect(extra, "the fault was meant to leave the old chart's shapes").toBeGreaterThan(0);
        const said = shapesLeftSentences(next!).join(" ");
        expect(said).toContain(`${extra} other old shapes could not be identified and were left on the slide`);
      });
    }
  }
});
