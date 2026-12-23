// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";
import { insertSceneIntoSlide, listChartsInDeck, updateChartsInSlides } from "../src/render/powerpoint";
import { _setBatchTimeoutForTest } from "../src/render/host-timing";
import { setTracing, traceLog } from "../src/core/trace";
import { faults, installHost, makeSlide, type FakeShape, type FakeSlide } from "./helpers/office-host";

/**
 * A DRAW BATCH THAT TIMED OUT AND LANDED IS SWEPT WHEN THE DRAW IS GIVEN UP.
 *
 * Live, 2026-12-23 (trace f4, 1109-1158 s): the first batch of ten stalled, the ten shapes landed, and the sweep reported "added 10,
 * provenByBox 0, unidentified 10": none of them was proven by its box, so none was removed and ten loose shapes stayed beside the chart.
 * The batch whose sync timed out was never marked resolved, so the sweep had no queued boxes to compare the new shapes with.
 *
 * Here the same batch stalls past the timeout and lands afterwards. The shapes of the draw are removed; a shape that is NOT the draw's
 * (one the person had on the slide) is kept.
 */
afterEach(() => {
  faults.stallNextDrawBatch = false;
  faults.rollsBackOnStall = false;
  _setBatchTimeoutForTest(45_000);
  setTracing(false);
  vi.unstubAllGlobals();
});

const clone = <T>(v: T): T => JSON.parse(JSON.stringify(v));
const live = (slide: FakeSlide): FakeShape[] => slide.created.filter((s) => !s.deleted && s.type !== "group");
const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms));

async function stalledRedraw(extra?: (slide: FakeSlide) => void) {
  const from = clone(sampleConfig("stacked")) as ChartConfig;
  const to = clone(from);
  for (const s of to.data.series) s.values = s.values.map((v) => Math.round((v ?? 0) * 0.8));
  const slide = makeSlide("s1");
  installHost([slide], [], slide, () => true);
  await insertSceneIntoSlide(buildChart(from), { tagData: JSON.stringify(from), left: 60, top: 90 });
  const target = (await listChartsInDeck()).charts[0].target;
  const before = live(slide).length;
  // A real resize, so the in-place route declines and the chart is redrawn: the redraw's first batch stalls and lands late.
  for (const k of (slide.created.find((s) => s.type === "group")!.grouped as FakeShape[]).filter((m) => !m.deleted)) {
    k.width *= 1.5;
    k.height *= 1.5;
  }
  extra?.(slide);
  const known = new Set(slide.created.map((s) => s.id as string));
  faults.stallNextDrawBatch = true;
  _setBatchTimeoutForTest(15);
  setTracing(true);
  let error: unknown;
  try {
    await updateChartsInSlides([{ scene: buildChart(to), target, opts: { tagData: JSON.stringify(to) } }], (_i, e) => {
      error = e;
    });
  } catch (e) {
    error = e;
  }
  await sleep(300);
  return { slide, before, known, error };
}

describe("a stalled draw batch whose shapes landed", () => {
  it("is removed: no loose shape of the failed draw stays beside the chart", async () => {
    const { slide, before, known } = await stalledRedraw();
    const added = slide.created.filter((s) => !s.deleted && !known.has(s.id as string) && s.type !== "group");
    if (process.env.HALF_DEBUG)
      for (const e of traceLog().entries)
        console.log("T", e.scope, e.message, JSON.stringify(e.data ?? {}).slice(0, 420));
    const loose = live(slide).length - before;
    if (process.env.HALF_DEBUG) console.log("ADDED", added.length);
    expect(
      added.length,
      `${added.length} shapes of the failed draw stay on the slide (${loose} more than before)`,
    ).toBeLessThanOrEqual(
      // The redraw itself may have completed (the batch landed, so the chart is whole): then the old chart is gone instead.
      live(slide).length === before ? before : 0,
    );
    expect(live(slide).length, "the slide holds more shapes than one chart").toBeLessThanOrEqual(before);
    const entry = traceLog().entries.find((e) =>
      e.message.startsWith("sorted the shapes a failed draw may have added"),
    );
    if (entry) expect(entry.data).toHaveProperty("boxesUnanswered");
  }, 30_000);

  it("control: a shape the person had on the slide is never taken for the draw's", async () => {
    const { slide } = await stalledRedraw((sl) => {
      sl.created.push(...(installedShape(sl, "my-note", 500, 20, 90, 20) as unknown as FakeShape[]));
    });
    expect(
      live(slide).some((s) => s.name === "my-note"),
      "the person's own shape was removed",
    ).toBe(true);
  }, 30_000);
});

/** A text box of the person's own, added the way the host adds one. */
function installedShape(
  slide: FakeSlide,
  name: string,
  left: number,
  top: number,
  width: number,
  height: number,
): FakeShape[] {
  const donor = slide.created.find((s) => s.type !== "group" && !s.deleted)!;
  const copy = Object.create(Object.getPrototypeOf(donor), Object.getOwnPropertyDescriptors(donor)) as FakeShape;
  Object.assign(copy, { id: `user-${name}`, name, left, top, deleted: false });
  copy.box = { width, height } as FakeShape["box"];
  return [copy];
}
