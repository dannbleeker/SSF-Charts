// @vitest-environment jsdom
import { afterAll, describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, selectionListener, sleep } from "./helpers/pane-boot";

/**
 * Same scale redraws every chart it rescales under a new shape id. The undo entry made when a chart was opened for editing kept the
 * old id, so Ctrl+Z past the load and Ctrl+Y back named a shape that was gone (see undo-follows-a-redrawn-chart.test.ts).
 */
afterAll(async () => {
  await sleep(250);
});
const key = (k: string) =>
  document.dispatchEvent(new KeyboardEvent("keydown", { key: k, ctrlKey: true, bubbles: true, cancelable: true }));
const cfgOf = (title: string, values: number[]): ChartConfig => ({
  kind: "clustered",
  title,
  width: 400,
  height: 260,
  data: { categories: values.map((_, i) => `C${i}`), series: [{ name: "S", values }] },
});

describe("undo then redo of a chart that Same scale redrew", () => {
  it("an undo then a redo leave the open chart named by the id now on the slide", async () => {
    const slides = [makeSlide("s1")];
    const ctx: any = installHost(slides);
    const renderer = await import("../src/render/powerpoint");
    const mine = cfgOf("Mine", [1, 2]);
    const other = cfgOf("Other", [50, 90]);
    const a: any = await renderer.insertSceneIntoSlide(buildChart(mine), {
      tagData: JSON.stringify(mine),
      slideId: "s1",
    });
    await renderer.insertSceneIntoSlide(buildChart(other), { tagData: JSON.stringify(other), slideId: "s1" });
    await bootPane();
    ctx.presentation.setSelectedSlides(["s1"]);
    slides[0].setSelectedShapes([a.shapeId]);
    void selectionListener?.();
    $("load-selection").click();
    for (let i = 0; i < 200 && $("insert").textContent !== "Update chart"; i++) await sleep(10);
    const { state } = await import("../src/taskpane/pane-state");
    expect(state.editTarget?.shapeId).toBe(a.shapeId);
    $("same-scale").click();
    for (let i = 0; i < 300 && state.editTarget?.shapeId === a.shapeId; i++) await sleep(10);
    const now = state.editTarget;
    expect(now, "premise: Same scale redrew the open chart under a new id").toBeTruthy();
    expect(now!.shapeId).not.toBe(a.shapeId);
    await sleep(200);
    key("z");
    key("y");
    expect(state.editTarget?.shapeId, "the redo named the old shape id").toBe(now!.shapeId);
  });
});
