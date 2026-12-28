// @vitest-environment jsdom
import { expect, it } from "vitest";
import type { ChartConfig } from "../src/core/types";
import { afterWrite, recordChartSwap, resetHistory, teachHeld, undoStep } from "../src/taskpane/history";
import { followPressed, followTarget } from "../src/taskpane/edit-target";

/**
 * The undo and redo steps and the presses that wait hold copies of a chart from before a write. A write can change more than it
 * was asked to: it keeps a size the person gave the chart, turns a picture into shapes, puts a chart on a shared axis. A copy that
 * did not learn it undid it at the next Update.
 */
const chart = (over: Partial<ChartConfig> = {}): ChartConfig => ({
  kind: "stacked",
  title: "A",
  width: 400,
  height: 260,
  data: { categories: ["A", "B"], series: [{ name: "S", values: [1, 2] }] },
  ...over,
});
const at = { slideId: "s1", shapeId: "a", left: 0, top: 0 };
const size = { width: 400, height: 260 };

it("a held copy of a picture chart is shapes after an Explode, at the size it was kept at", () => {
  resetHistory();
  recordChartSwap(
    { json: JSON.stringify(chart({ render: "image" })), target: at },
    { json: JSON.stringify(chart({ title: "B" })), target: null },
  );
  const next = { ...at, shapeId: "b", size: { width: 600, height: 390 } };
  followTarget(at, next, { ...size, render: "image" }, { ...size, render: "shapes" });
  const back = undoStep()!.chart!;
  expect(back.target).toBe(next);
  expect(JSON.parse(back.json)).toMatchObject({ title: "A", width: 600, height: 390, render: "shapes" });
});

it("a waiting press learns the size, the render mode and the axis the write ahead of it left", () => {
  const press = followPressed({ target: at, config: chart({ title: "typed", render: "image" }) });
  const next = { ...at, shapeId: "b", size: { width: 600, height: 260 } };
  followTarget(at, next, { ...size, render: "image" }, { ...size, render: "shapes", scale: { min: 0, max: 80 } });
  expect(press.target).toBe(next);
  expect(press.config).toMatchObject({ title: "typed", width: 600, height: 260, render: "shapes" });
  expect(press.config!.scale).toMatchObject({ min: 0, max: 80 });
});

it("leaves what the person set since, field by field", () => {
  const was = { ...size, render: "image" as const, scale: { min: 5 } };
  const now = { width: 600, height: 390, render: "shapes" as const, scale: { min: 0, max: 80 } };
  const mine = afterWrite(chart({ width: 500, scale: { min: 5, max: 7 } }), was, now);
  expect([mine.width, mine.height, mine.render]).toEqual([500, 390, undefined]);
  expect(mine.scale).toMatchObject({ min: 0, max: 7 });
  resetHistory();
  teachHeld(at, was, now);
});
