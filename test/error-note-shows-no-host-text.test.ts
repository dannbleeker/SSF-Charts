// @vitest-environment jsdom
import { readFileSync } from "node:fs";
import { afterAll, beforeEach, describe, expect, it, vi } from "vitest";
import type { ChartConfig } from "../src/core/types";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * A NOTE NEVER SHOWS THE HOST'S STATEMENTS.
 *
 * Real PowerPoint for the web, 2026-12-23: a failed action printed "Failed: InvalidParam passed to GetItem(id) | code=5010 | debugInfo={...}"
 * with the host's source statements, which can carry the chart's own text. The note says the message and the sentences the pane added; the
 * technical text is in the trace of the same failure ("action failed"). A long unbroken word wraps inside the pane.
 */
const host = { selected: null as unknown };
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
      throw err;
    },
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
  it("is the message, with no code, location or statements of the host", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    $("explode").click();
    for (let i = 0; i < 600 && !/Failed/.test($("host-note").textContent ?? ""); i++) await sleep(10);
    const said = $("host-note").textContent ?? "";
    expect(said).toMatch(/^Failed: InvalidParam passed to GetItem\(id\)/);
    expect(said).not.toMatch(/debugInfo|code=|at=|statement|shape\.fill|surrounding/);
  });

  it("wraps a long unbroken word inside the pane", () => {
    const css = readFileSync("src/taskpane/taskpane.css", "utf8");
    expect(css).toMatch(/\.hint\s*\{[^}]*overflow-wrap:\s*anywhere/);
  });
});
