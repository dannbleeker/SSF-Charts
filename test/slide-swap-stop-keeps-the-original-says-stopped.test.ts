// @vitest-environment jsdom
import { describe, expect, it, vi } from "vitest";
import type { ChartConfig } from "../src/core/types";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane } from "./helpers/pane-boot";

const target = { slideId: "s1", shapeId: "a1", left: 10, top: 10 };
vi.mock("../src/render/powerpoint", async (importOriginal) => {
  const real = await importOriginal<typeof import("../src/render/powerpoint")>();
  return {
    ...real,
    updateChartInSlide: async () => {
      throw new Error("GeneralException: the host refused");
    },
    canInsertSlidesFromBase64: () => true,
    slideHoldsOnlyChart: async () => true,
    // what the real swap does when Stop arrives after the new slide landed and before the delete
    replaceSlideWithDeck: async (...a: Parameters<typeof real.replaceSlideWithDeck>) => {
      const deck = (globalThis as any).__deck;
      const take = deck.insertSlidesFromBase64;
      deck.insertSlidesFromBase64 = (...b: unknown[]) => {
        real.requestStop();
        return take.apply(deck, b);
      };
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
    (globalThis as any).__deck = (installHost([makeSlide("s1")]) as any).presentation;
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
