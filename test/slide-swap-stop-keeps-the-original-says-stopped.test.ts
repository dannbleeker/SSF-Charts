// @vitest-environment jsdom
import { describe, expect, it, vi } from "vitest";
import type { ChartConfig } from "../src/core/types";
import { wreck } from "../src/render/run-state";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane } from "./helpers/pane-boot";

const target = { slideId: "s1", shapeId: "a1", left: 10, top: 10 };
vi.mock("../src/render/powerpoint", async (importOriginal) => {
  const real = await importOriginal<typeof import("../src/render/powerpoint")>();
  return {
    ...real,
    updateChartInSlide: async () => {
      throw wreck(new Error("GeneralException: the host refused"), false, target, { left: 10, top: 10 }, [] as never);
    },
    canInsertSlidesFromBase64: () => true,
    slideHoldsOnlyChart: async () => true,
    // what the real swap does when Stop arrives after the new slide landed and before the delete
    replaceSlideWithDeck: async (...a: Parameters<typeof real.replaceSlideWithDeck>) => {
      real.requestStop();
      return real.replaceSlideWithDeck(...a);
    },
  };
});
const cfg: ChartConfig = {
  kind: "stacked",
  title: "A",
  width: 400,
  height: 260,
  data: { categories: ["A", "B"], series: [{ name: "S", values: [3, 4] }] },
};

describe("a Stop at the delete of the slide swap says it was the Stop", () => {
  it("does not blame PowerPoint or a co-author for the kept original", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const { updateChartOnSlide } = await import("../src/taskpane/update-chart");
    const { createGuard } = await import("../src/taskpane/action-guard");
    await createGuard(document.createElement("button"))(() =>
      updateChartOnSlide(cfg, target, { width: 400, height: 260 }),
    )();
    const note = $("host-note").textContent ?? "";
    expect(note, note).not.toMatch(/PowerPoint would not remove it|did not answer in time|someone changed it/);
    expect(note).toMatch(/Stopped before the original was removed — both slides are kept/);
    // said once: the guard's own Stop sentence is not appended to it
    expect(note).not.toMatch(/anything already drawn was kept/);
  }, 60000);
});
