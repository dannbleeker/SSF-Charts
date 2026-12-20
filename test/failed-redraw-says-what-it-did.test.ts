// @vitest-environment jsdom
import { afterAll, beforeEach, describe, expect, it, vi } from "vitest";
import type { ChartConfig } from "../src/core/types";
import { wreck } from "../src/render/run-state";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * The host, as far as these tests need it: a redraw that fails AFTER it deleted the chart (the error
 * carries the wreckage), and a clean-up that clears only part of what it is asked to. Driven through the
 * renderer's own entry points rather than a count of refused syncs, so what they hold does not depend on
 * WHEN the fake host applies a delete.
 */
const host = {
  swept: 0,
  strays: 2,
  scan: null as unknown,
  selected: null as unknown,
};
const target = { slideId: "s1", shapeId: "a1", left: 10, top: 10 };
const wrecked = (message = "GeneralException: the host refused") =>
  wreck(
    new Error(message),
    true,
    target,
    { left: 10, top: 10 },
    Array.from({ length: host.strays }, (_, i) => ({ id: `stray${i}` })) as never,
  );

vi.mock("../src/render/powerpoint", async (importOriginal) => {
  const real = await importOriginal<typeof import("../src/render/powerpoint")>();
  return {
    ...real,
    updateChartInSlide: async () => {
      throw wrecked();
    },
    updateChartsInSlides: async (items: { target: unknown }[], onFailed: (item: unknown, err: unknown) => void) => {
      let first: unknown;
      for (const item of items) {
        const err = wrecked();
        first ??= err;
        onFailed(item, err);
      }
      throw first;
    },
    insertSceneIntoSlide: async () => {
      throw new Error("insert refused");
    },
    deleteShapesById: async () => host.swept,
    canInsertSlidesFromBase64: () => false,
    loadChartFromSelection: async () => host.selected,
    // The selected chart is a picture (these tests are about what Explode says after its redraw). The slide here has no
    // such shape, so the real read would be unanswered, and Explode refuses a chart it cannot tell.
    anchorIsPicture: async () => true,
    listChartsInDeck: async () => host.scan,
  };
});

afterAll(async () => {
  await sleep(250);
});
beforeEach(() => {
  host.swept = 0;
  host.strays = 2;
});

const cfg = (title: string, values: number[], extra: Partial<ChartConfig> = {}): ChartConfig => ({
  kind: "stacked",
  title,
  width: 400,
  height: 260,
  data: { categories: values.map((_, i) => `C${i}`), series: [{ name: "S", values }] },
  ...extra,
});
const REMAINS = /partly drawn chart remains on the slide \((\d+) of its shapes could not be removed\)/;
const REMOVED = /chart was removed and not redrawn.*Ctrl\+Z/;
const noteText = () => $("host-note").textContent ?? "";
async function untilNote(re: RegExp) {
  for (let i = 0; i < 600 && !re.test(noteText()); i++) await sleep(10);
}

describe("Update", () => {
  it("says the partly drawn chart remains when the clean-up is refused, and that the chart was removed", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const { updateChartOnSlide } = await import("../src/taskpane/update-chart");
    const err = await updateChartOnSlide(cfg("A", [1, 2, 3]), target, { width: 400, height: 260 }).catch(
      (e: Error) => e,
    );
    expect(String((err as Error).message)).toMatch(REMAINS);
    expect(String((err as Error).message)).toMatch(/\(2 of its shapes/);
    expect(String((err as Error).message)).toMatch(REMOVED);
  });
  it("does not claim debris when the clean-up cleared everything, but still says the chart is gone", async () => {
    host.swept = 2;
    installHost([makeSlide("s1")]);
    await bootPane();
    const { updateChartOnSlide } = await import("../src/taskpane/update-chart");
    const err = await updateChartOnSlide(cfg("A", [1, 2, 3]), target, { width: 400, height: 260 }).catch(
      (e: Error) => e,
    );
    expect(String((err as Error).message)).not.toMatch(REMAINS);
    expect(String((err as Error).message)).toMatch(REMOVED);
  });
});

describe("Explode", () => {
  it("says both, in the note under the button", async () => {
    host.swept = 1;
    host.selected = {
      configJson: JSON.stringify(cfg("P", [1, 2, 3], { render: "image" })),
      target,
    };
    installHost([makeSlide("s1")]);
    await bootPane();
    $("explode").click();
    await untilNote(/Failed/);
    await sleep(50);
    expect(noteText()).toMatch(/Failed/);
    expect(noteText()).toMatch(/\(1 of its shapes could not be removed\)/);
    expect(noteText()).toMatch(REMOVED);
  });
});
