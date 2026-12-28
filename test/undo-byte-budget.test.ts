// @vitest-environment jsdom
import { afterEach, describe, expect, it } from "vitest";
import {
  HISTORY_BYTE_BUDGET,
  historyBytes,
  redoStep,
  resetHistory,
  setHistoryByteBudgetForTest,
  snapshot,
  undoStep,
} from "../src/taskpane/history";
import { state } from "../src/taskpane/pane-state";
import { dataToSheet } from "../src/taskpane/sheet-model";
import { sampleConfig } from "../src/core/samples";

/** Every undo step is the whole sheet as text, so the stacks are held to a byte budget, oldest steps first. */
function bigSheet(series: number, categories: number) {
  const base = sampleConfig("clustered");
  state.sheet = dataToSheet({
    ...base.data,
    categories: Array.from({ length: categories }, (_, i) => "Category " + i),
    series: Array.from({ length: series }, (_, s) => ({
      name: "S" + s,
      values: Array.from({ length: categories }, (_, i) => (i * 7 + s) % 1000),
    })),
  });
}

describe("undo byte budget", () => {
  afterEach(() => setHistoryByteBudgetForTest());

  it("defaults to 64 MB", () => {
    expect(HISTORY_BYTE_BUDGET).toBe(64 * 1024 * 1024);
  });

  it("evicts the oldest steps once the stacks pass the budget, never the newest", () => {
    bigSheet(40, 200);
    resetHistory();
    const one = historyBytes();
    setHistoryByteBudgetForTest(one * 5);
    for (let i = 1; i <= 60; i++) {
      state.sheet.cells[1][1] = "edit" + i;
      snapshot();
    }
    expect(historyBytes(), "stacks stay within the budget (plus rounding)").toBeLessThanOrEqual(one * 5 + 200);
    let undone = 0;
    while (undoStep()) undone++;
    expect(undone, "depth is size-dependent but not a single step").toBeGreaterThanOrEqual(3);
    expect(undone, "far fewer than the 60 taken").toBeLessThan(10);
  });

  it("keeps one undo step however small the budget", () => {
    bigSheet(40, 200);
    resetHistory();
    setHistoryByteBudgetForTest(1);
    state.sheet.cells[1][1] = "changed";
    snapshot();
    const move = undoStep();
    expect(move).toBeDefined();
    expect(JSON.parse(move!.snap).cells[1][1]).not.toBe("changed");
    expect(redoStep()).toBeDefined();
  });

  it("a small sheet still gets the full 100-step history", () => {
    state.sheet = dataToSheet(sampleConfig("clustered").data);
    resetHistory();
    for (let i = 1; i <= 150; i++) {
      state.sheet.cells[1][1] = "e" + i;
      snapshot();
    }
    let undone = 0;
    while (undoStep()) undone++;
    expect(undone).toBe(100);
  });
});
