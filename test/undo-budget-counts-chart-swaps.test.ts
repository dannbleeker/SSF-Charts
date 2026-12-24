// @vitest-environment jsdom
import { afterEach, describe, expect, it } from "vitest";
import {
  type HeldChart,
  historyBytes,
  recordChartSwap,
  redoStep,
  resetHistory,
  setHistoryByteBudgetForTest,
  undoStep,
} from "../src/taskpane/history";
import { state } from "../src/taskpane/pane-state";
import { dataToSheet } from "../src/taskpane/sheet-model";
import { sampleConfig } from "../src/core/samples";

/**
 * A chart swap (a type pick, a template, Edit selected chart) is one undo step that holds the chart on
 * both sides of it, each its config JSON and its cells. The byte budget counted only the snapshot text, so
 * swaps of a large chart were held without limit (195 MB against 64 MB at 256 x 4096), and the redo stack was
 * never trimmed at all.
 */
const MB = 1024 * 1024;
const held = (tag: string): HeldChart => ({ json: tag.repeat(MB), target: null, cells: tag.repeat(MB) });
const depth = (step: () => unknown) => {
  let n = 0;
  while (step()) n++;
  return n;
};

describe("the undo byte budget counts the charts a swap holds", () => {
  afterEach(() => setHistoryByteBudgetForTest());

  it("evicts old swaps once their held charts pass the budget, keeping the newest", () => {
    state.sheet = dataToSheet(sampleConfig("clustered").data);
    resetHistory();
    setHistoryByteBudgetForTest(10 * MB);
    for (let i = 0; i < 12; i++) recordChartSwap(held("a"), held("b")); // 4 MB each
    expect(historyBytes(), "the stacks stay within the budget, plus the newest step").toBeLessThanOrEqual(14 * MB);
    const undone = depth(undoStep);
    expect(undone, "the newest swap is still undoable").toBeGreaterThanOrEqual(1);
    expect(undone, "far fewer than the 12 recorded").toBeLessThanOrEqual(3);
  });

  it("trims the redo stack too, from its far end", () => {
    state.sheet = dataToSheet(sampleConfig("clustered").data);
    resetHistory();
    for (let i = 0; i < 6; i++) recordChartSwap(held("a"), held("b")); // 24 MB held
    setHistoryByteBudgetForTest(10 * MB);
    undoStep();
    undoStep();
    undoStep();
    expect(historyBytes(), "undoing does not leave the stacks over budget").toBeLessThanOrEqual(14 * MB);
    const redoable = depth(redoStep);
    expect(redoable, "the nearest redo is kept").toBeGreaterThanOrEqual(1);
    expect(redoable, "not all three").toBeLessThan(3);
  });
});
