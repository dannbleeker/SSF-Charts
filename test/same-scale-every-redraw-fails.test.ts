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
const noteText = () => $("host-note").textContent ?? "";
async function untilNote(re: RegExp) {
  for (let i = 0; i < 600 && !re.test(noteText()); i++) await sleep(10);
}

describe("Same scale", () => {
  it("when EVERY redraw fails it still says the charts are now empty and undo restores them", async () => {
    host.swept = 2;
    const mk = (title: string, shapeId: string, values: number[]) => ({
      configJson: JSON.stringify(cfg(title, values)),
      target: { slideId: "s1", shapeId, left: 0, top: 0 },
    });
    host.scan = {
      charts: [mk("A", "a1", [1, 2, 3]), mk("B", "a2", [4, 5, 6]), mk("C", "a3", [7, 8, 9])],
      unread: 0,
      short: 0,
      tagsUnread: 0,
      slides: 1,
      nested: [],
    };
    installHost([makeSlide("s1")]);
    await bootPane();
    $("same-scale").click();
    await untilNote(/Failed/);
    await sleep(50);
    expect(noteText()).toMatch(/Failed/);
    expect(noteText(), "the note must say what the run did to the charts").toMatch(
      /3 chart\(s\) are now empty; undo \(Ctrl\+Z\) restores them/,
    );
  });
});
