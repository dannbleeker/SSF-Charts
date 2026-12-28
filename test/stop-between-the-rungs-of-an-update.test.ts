// @vitest-environment jsdom
import { beforeEach, describe, expect, it, vi } from "vitest";
import type { ChartConfig } from "../src/core/types";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane } from "./helpers/pane-boot";

/** Stop pressed between two steps of an update that could not redraw in place: no slide is added and no picture is said to be drawn. */

const run = { stopAt: "deck" as "deck" | "raster", swaps: 0, updates: 0 };
const target = { slideId: "s1", shapeId: "a1", left: 10, top: 10 };

vi.mock("../src/render/powerpoint", async (importOriginal) => {
  const real = await importOriginal<typeof import("../src/render/powerpoint")>();
  return {
    ...real,
    updateChartInSlide: async () => {
      run.updates++;
      if (run.updates > 1) return target;
      throw new Error("GeneralException: the host refused");
    },
    canInsertSlidesFromBase64: () => run.stopAt === "deck",
    chartsOnSlide: async () => ({ fresh: undefined, oldThere: false, complete: true }),
    slideHoldsOnlyChart: async () => true,
    replaceSlideWithDeck: async () => {
      run.swaps++;
      return "swapped";
    },
  };
});
vi.mock("../src/render/pptx-deck", async (importOriginal) => {
  const real = await importOriginal<typeof import("../src/render/pptx-deck")>();
  return {
    ...real,
    buildDeckBase64: async () => {
      (await import("../src/render/powerpoint")).requestStop();
      return { base64: "" };
    },
  };
});
vi.mock("../src/taskpane/chart-picture", async (importOriginal) => ({
  ...(await importOriginal<object>()),
  rasterizeScene: async () => {
    if (run.stopAt === "raster") (await import("../src/render/powerpoint")).requestStop();
    return "iVBORw0KGgo=";
  },
}));

const cfg: ChartConfig = {
  kind: "stacked",
  width: 400,
  height: 260,
  data: { categories: ["A", "B"], series: [{ name: "S", values: [3, 4] }] },
};

beforeEach(() => Object.assign(run, { swaps: 0, updates: 0 }));

describe("Stop while an update takes another way", () => {
  it.each(["deck", "raster"] as const)(
    "is heeded before the next step after the %s",
    async (stopAt) => {
      run.stopAt = stopAt;
      installHost([makeSlide("s1")]);
      await bootPane();
      const { updateChartOnSlide } = await import("../src/taskpane/update-chart");
      const { createGuard } = await import("../src/taskpane/action-guard");
      await createGuard(document.createElement("button"))(() =>
        updateChartOnSlide(cfg, target, { width: 400, height: 260 }),
      )();
      expect($("host-note").textContent).toMatch(/^Stopped/);
      expect($("host-note").textContent).not.toContain("Drawn as a picture");
      expect([run.swaps, run.updates]).toEqual([0, 1]);
    },
    60000,
  );
});
