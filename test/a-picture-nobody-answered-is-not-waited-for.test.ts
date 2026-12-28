// @vitest-environment jsdom
import { afterEach, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { settleTiming } from "../src/render/draw-first";
import { _setBatchTimeoutForTest, _setReadbackTimeoutForTest } from "../src/render/host-timing";
import { insertSceneIntoSlide, listChartsInDeck } from "../src/render/powerpoint";
import { scanIsComplete } from "../src/render/deck-scan";
import { watchForLateCopies } from "../src/render/shape-sweep";
import { CHART_TAG } from "../src/render/chart-tags";
import type { EditTarget } from "../src/render/render-types";
import { faults, installHost, makeShape, makeSlide } from "./helpers/office-host";

/** Three places where PowerPoint's silence was a wait without an end, or passed for "nothing there". */
afterEach(() => {
  vi.unstubAllGlobals();
  faults.neverSettlesBatchOver = null;
  faults.refuseShapeDelete = false;
  faults.faultShapeCollectionLoad = false;
  faults.groupHidesChildren = false;
  _setBatchTimeoutForTest(45_000);
  _setReadbackTimeoutForTest(90_000);
});

it("a picture PowerPoint never answers ends the insert, as shapes do, and nothing is drawn beside it", async () => {
  const slide = makeSlide("s1");
  installHost([slide], [], slide, () => true);
  _setBatchTimeoutForTest(50);
  _setReadbackTimeoutForTest(50);
  faults.neverSettlesBatchOver = 0;
  const scene = buildChart(sampleConfig("stacked"));
  const said = await Promise.race([
    insertSceneIntoSlide(scene, { tagData: "{}", pictureBase64: "AAAA" }).then(
      () => "inserted",
      (e: Error) => e.message,
    ),
    new Promise((r) => setTimeout(() => r("HUNG"), 5000)),
  ]);
  expect(said).toMatch(/did not respond while inserting the picture/);
  expect(slide.created.length).toBeLessThanOrEqual(1);
}, 20_000);

it("a second copy nobody could look for is said to be possible", async () => {
  settleTiming.late = [];
  const slide = makeSlide("s1");
  const s = makeShape("geometricShape", "rectangle", { left: 1, top: 1, width: 9, height: 9 });
  slide.created.push(s);
  installHost([slide], [], slide, () => true);
  faults.faultShapeCollectionLoad = true;
  const targets = [{ slideId: "s1", shapeId: "x" } as EditTarget];
  await watchForLateCopies(targets, new Map([[0, { slideId: "s1", ids: [s.id] }]]));
  expect(targets[0]).toMatchObject({ secondCopyUnknown: true });
});

it("a chart inside a group whose settings would not read is counted as unread", async () => {
  const slide = makeSlide("s1");
  const chart = makeShape("geometricShape", "rectangle", { left: 1, top: 1, width: 9, height: 9 });
  chart.tagStore.set(CHART_TAG, "a".repeat(32 * 1024 * 1024 + 1));
  const group = makeShape("group", undefined as never, { left: 1, top: 1, width: 9, height: 9 });
  (group as { grouped?: unknown }).grouped = [chart];
  slide.created.push(chart, group);
  faults.groupHidesChildren = true;
  installHost([slide], [], slide, () => true);
  expect(scanIsComplete(await listChartsInDeck())).toBe(false);
});
