// @vitest-environment jsdom
import { expect, it, vi } from "vitest";
import type { ChartConfig } from "../src/core/types";
import { state, stateFromConfig } from "../src/taskpane/pane-state";
import { shiftIndexFields } from "../src/taskpane/index-shift";

/** The list of point columns is made once an edit, not once a nudge: 4,000 points with 50,000 nudges took 19 s. */
it("a column added before 200 nudged points reads the columns once", () => {
  const n = 200;
  const values = Array.from({ length: n }, (_, i) => i + 1);
  const labelOffsets = Object.fromEntries(values.map((_, i) => [`label-${i}`, { dx: i, dy: 0 }]));
  Object.assign(
    state,
    stateFromConfig({
      kind: "scatter",
      labelOffsets,
      data: { categories: values.map(String), series: ["X", "Y"].map((name) => ({ name, values })) },
    } as unknown as ChartConfig),
  );
  const spy = vi.spyOn(Array.prototype, "flatMap");
  shiftIndexFields({ kind: "category-remove", index: 0 });
  const calls = spy.mock.calls.length;
  spy.mockRestore();
  expect(calls).toBeLessThan(20);
  expect(state.extras.labelOffsets).toMatchObject({ "label-0": { dx: 1 }, "label-198": { dx: 199 } });
});
