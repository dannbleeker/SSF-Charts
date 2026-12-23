// @vitest-environment jsdom
import { readFileSync } from "node:fs";
import { afterAll, beforeEach, describe, expect, it, vi } from "vitest";
import type { ChartConfig } from "../src/core/types";
import { markUntouched } from "../src/render/run-state";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * A NOTE NEVER SHOWS THE HOST'S STATEMENTS.
 *
 * Real PowerPoint for the web, 2026-12-23: a failed action printed "Failed: InvalidParam passed to GetItem(id) | code=5010 | debugInfo={...}"
 * with the host's source statements, which can carry the chart's own text. The note says the message and the sentences the pane added; the
 * technical text is in the trace of the same failure ("action failed"). A long unbroken word wraps inside the pane.
 *
 * Two ways a failure reaches the note since a redraw draws first and deletes last: the old chart was left untouched (the error is marked so,
 * and the note adds what the guard knows after the host's message), or the slide could not be read to say what it holds (the error stands
 * alone). Both are run.
 */
const host = { selected: null as unknown, how: "untouched" as "untouched" | "unread" };
const target = { slideId: "s1", shapeId: "a1", left: 10, top: 10 };

vi.mock("../src/render/powerpoint", async (importOriginal) => {
  const real = await importOriginal<typeof import("../src/render/powerpoint")>();
  return {
    ...real,
    updateChartInSlide: async () => {
      const err = new Error("InvalidParam passed to GetItem(id)") as Error & { code: string; debugInfo: unknown };
      err.code = "5010";
      err.debugInfo = {
        code: "5010",
        message: "InvalidParam passed to GetItem(id)",
        statement: "var shape = shapes.getItem(...);",
        surroundingStatements: ["var fill = shape.fill;"],
      };
      // The renderer marks a failure before the old chart's delete; the double marks it the same way.
      throw host.how === "untouched" ? markUntouched(err, { slideId: "s1", mayRemain: 0 }) : err;
    },
    // The read after a throw that is not marked: a deck scan that did not come back whole proves nothing, so the error stands.
    chartsOnSlide: async () => ({ oldThere: false, complete: false }),
    canInsertSlidesFromBase64: () => false,
    loadChartFromSelection: async () => host.selected,
    anchorIsPicture: async () => true,
    readChartShapes: async () => ({ isGroup: false }) as never,
    slideOccupancy: async () => {
      throw new Error("unreadable");
    },
  };
});

afterAll(async () => {
  await sleep(250);
});
beforeEach(() => {
  host.how = "untouched";
  host.selected = {
    configJson: JSON.stringify({
      kind: "stacked",
      title: "P",
      width: 400,
      height: 260,
      render: "image",
      data: { categories: ["A", "B", "C"], series: [{ name: "S", values: [1, 2, 3] }] },
    } satisfies ChartConfig),
    target,
  };
});

describe("a failed action's note", () => {
  for (const how of ["untouched", "unread"] as const) {
    it(`is the message, with no code, location or statements of the host (${how})`, async () => {
      host.how = how;
      installHost([makeSlide("s1")]);
      await bootPane();
      $("explode").click();
      for (let i = 0; i < 600 && !/Failed/.test($("host-note").textContent ?? ""); i++) await sleep(10);
      const said = $("host-note").textContent ?? "";
      expect(said).toMatch(/^Failed: InvalidParam passed to GetItem\(id\)/);
      expect(said).not.toMatch(/debugInfo|code=|at=|statement|shape\.fill|surrounding/);
      // What the pane adds after the host's message: the old chart is as it was, or nothing at all.
      if (how === "untouched")
        expect(said).toBe(
          "Failed: InvalidParam passed to GetItem(id). Nothing was changed: the chart on the slide is as it was.",
        );
      else expect(said).toBe("Failed: InvalidParam passed to GetItem(id)");
    });
  }

  it("wraps a long unbroken word inside the pane", () => {
    const css = readFileSync("src/taskpane/taskpane.css", "utf8");
    expect(css).toMatch(/\.hint\s*\{[^}]*overflow-wrap:\s*anywhere/);
  });
});
