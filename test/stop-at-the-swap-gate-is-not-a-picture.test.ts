// @vitest-environment jsdom
import { afterAll, beforeEach, describe, expect, it, vi } from "vitest";
import type { ChartConfig } from "../src/core/types";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * A STOP PRESSED WHILE THE SWAP GATE WAITED ENDS THE UPDATE: no swap, and not the picture rung below it either.
 * The gate answering "no" (as it now does the moment a Stop is requested) used to fall through to the picture, the one
 * thing a user who pressed Stop has said they do not want, and the note then said the chart was drawn.
 */
const calls = { inserts: 0, swaps: 0, gateStop: true };
const target = { slideId: "s1", shapeId: "a1", left: 10, top: 10 };

vi.mock("../src/render/powerpoint", async (importOriginal) => {
  const real = await importOriginal<typeof import("../src/render/powerpoint")>();
  return {
    ...real,
    updateChartInSlide: async () => {
      throw new Error("GeneralException: the host refused");
    },
    canInsertSlidesFromBase64: () => true,
    slideHoldsOnlyChart: async () => {
      if (calls.gateStop) real.requestStop(); // the user pressed Stop while the gate waited
      return false;
    },
    replaceSlideWithDeck: async () => {
      calls.swaps++;
      return "swapped";
    },
    insertSceneIntoSlide: async () => {
      calls.inserts++;
      return null;
    },
  };
});

afterAll(async () => {
  await sleep(250);
});
beforeEach(() => {
  calls.inserts = 0;
  calls.swaps = 0;
});

const cfg: ChartConfig = {
  kind: "stacked",
  title: "A",
  width: 400,
  height: 260,
  data: { categories: ["A", "B"], series: [{ name: "S", values: [3, 4] }] },
};

describe("Stop during the swap gate of an update", () => {
  it("says Stop, draws no picture and swaps nothing", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const { updateChartOnSlide } = await import("../src/taskpane/update-chart");
    const { createGuard } = await import("../src/taskpane/action-guard");
    const guard = createGuard(document.createElement("button"));
    await guard(() => updateChartOnSlide(cfg, target, { width: 400, height: 260 }))();
    expect($("host-note").textContent).toMatch(/^Stopped — anything already drawn was kept/);
    expect(calls.inserts, "a chart was drawn after Stop").toBe(0);
    expect(calls.swaps, "the slide was swapped after Stop").toBe(0);
  }, 60000);
});
