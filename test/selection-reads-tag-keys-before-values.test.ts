// @vitest-environment jsdom
/**
 * THE SELECTION READS ASK FOR A TAG'S KEY FIRST AND ITS TEXT ONLY FOR A SHAPE THAT CARRIES A CONFIG.
 *
 * A tag may hold 32 MiB and a 32 MiB tag of repeated bytes is ~32 KB in a .pptx, so a small deck can make the
 * pane receive gigabytes if a read asks for the value of every selected shape before it charges its budget.
 * `listChartsInSelection` (Same Scale on a selection) did, three tags per shape; `loadChartFromSelection` (Edit,
 * Explode, the banner) was capped at the first 8 shapes to cope, which made it blind to a chart after them.
 * Counted by the value loads the fake host saw (`tagValueLoads`), never by the clock.
 */
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import {
  CHART_ORIGIN_TAG,
  CHART_PARTS_TAG,
  CHART_TAG,
  listChartsInSelection,
  loadChartFromSelection,
} from "../src/render/powerpoint";
import { TAG_VALUE_BATCH } from "../src/render/chart-tags";
import { installHost, makeShape, makeSlide, tagValueLoads } from "./helpers/office-host";

beforeEach(() => {
  tagValueLoads.length = 0;
});
afterEach(() => {
  vi.unstubAllGlobals();
});

const MIB = 1024 * 1024;
const CONFIG = JSON.stringify({ kind: "clustered", title: "x" });

/** A selection of `n` plain shapes; `carry` maps a position to the config its shape holds. */
function selectionOf(n: number, carry: Record<number, string>) {
  const slide = makeSlide("s1");
  const shapes = [];
  for (let i = 0; i < n; i++) {
    const s = makeShape("geometricShape", "rectangle", { left: 10 + i, top: 10, width: 50, height: 50 });
    // A decoy on every shape: the parts and origin tags of a non-chart are never asked for either.
    s.tagStore.set(CHART_PARTS_TAG, JSON.stringify(["decoy"]));
    s.tagStore.set(CHART_ORIGIN_TAG, "decoy");
    if (i in carry) s.tagStore.set(CHART_TAG, carry[i]);
    slide.created.push(s);
    shapes.push(s);
  }
  installHost([slide], shapes, slide, (v) => v !== "1.8");
  return shapes;
}

const loadsOf = (key: string) => tagValueLoads.filter((k) => k === key).length;

describe("listChartsInSelection reads keys first", () => {
  it("transfers a value only for the shapes that carry a config", async () => {
    selectionOf(40, { 5: CONFIG, 17: CONFIG, 33: CONFIG });
    const { charts, overBudget } = await listChartsInSelection();
    expect(charts).toHaveLength(3);
    expect(overBudget).toBe(0);
    expect(loadsOf(CHART_TAG)).toBe(3);
    expect(loadsOf(CHART_PARTS_TAG)).toBe(3);
    expect(loadsOf(CHART_ORIGIN_TAG)).toBe(3);
  });

  it("asks for no value at all when nothing selected carries a config", async () => {
    selectionOf(40, {});
    const { charts } = await listChartsInSelection();
    expect(charts).toHaveLength(0);
    expect(tagValueLoads).toEqual([]);
  });

  it("stops asking once its budget has closed: the charts past it are counted, never transferred", async () => {
    const big = JSON.stringify({ kind: "pie", pad: "a".repeat(20 * MIB) });
    selectionOf(12, Object.fromEntries(Array.from({ length: 12 }, (_, i) => [i, big])));
    const { charts, overBudget } = await listChartsInSelection();
    expect(charts).toHaveLength(3);
    expect(overBudget).toBe(9);
    // The budget (64 MiB) plus the one batch that closed it, not twelve shapes.
    expect(loadsOf(CHART_TAG)).toBe(TAG_VALUE_BATCH);
  });
});

describe("loadChartFromSelection reads keys first", () => {
  it("finds a chart late in the selection, however many shapes come before it", async () => {
    const shapes = selectionOf(200, { 150: CONFIG });
    const found = await loadChartFromSelection();
    expect(found?.target.shapeId).toBe(shapes[150].id);
    expect(loadsOf(CHART_TAG)).toBe(1);
  });

  it("transfers the first chart's text and no later one's", async () => {
    const shapes = selectionOf(50, { 9: CONFIG, 20: CONFIG, 30: CONFIG });
    const found = await loadChartFromSelection();
    expect(found?.target.shapeId).toBe(shapes[9].id);
    expect(loadsOf(CHART_TAG)).toBe(1);
  });

  it("transfers nothing when no shape carries a config", async () => {
    selectionOf(200, {});
    expect(await loadChartFromSelection()).toBeNull();
    expect(tagValueLoads).toEqual([]);
  });
});
