// @vitest-environment jsdom
import { afterAll, describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";
import type { ChartConfig } from "../src/core/types";

afterAll(async () => {
  await sleep(250);
});

const key = (k: string) =>
  document.dispatchEvent(new KeyboardEvent("keydown", { key: k, ctrlKey: true, bubbles: true, cancelable: true }));
const exported = (): ChartConfig => {
  $("json-export").click();
  return JSON.parse(($("json-io") as HTMLTextAreaElement).value) as ChartConfig;
};

/** Ctrl+Z after a chart swap puts the chart back whole: every field the pane holds, not the grid and the colours alone. */
describe("Ctrl+Z after a type pick gives back every field the pane holds", () => {
  const rich = {
    kind: "clustered",
    title: "Revenue",
    footnote: "Source: ERP",
    valueAxisTitle: "EUR m",
    width: 600,
    height: 300,
    logScale: true,
    segmentOrder: "sheet",
    scale: { min: 1, max: 50 },
    axisBreak: { from: 20, to: 30 },
    numberFormat: { decimals: 1, suffix: "m", locale: "da-DK", grouping: false },
    style: { palette: ["#112233", "#445566", "#778899"] },
    gapWidth: 40,
    overlap: 10,
    render: "image",
    labelOffsets: { "label-0-1": { dx: 4, dy: -6 } },
    decorations: {
      valueAxis: "datamarks",
      cagr: { from: 0, to: 2 },
      labelContent: ["value", "series"],
      callouts: [{ text: "Note", category: 1 }],
    },
    data: {
      categories: ["A", "B", "C"],
      series: [
        { name: "S1", values: [10, 20, 30], color: "#ff0000", colors: ["#111111", null, null], pattern: "diagonal" },
        { name: "S2", values: [12, 22, 32] },
      ],
    },
  } as unknown as ChartConfig;
  it("the exported chart is the same after pick and undo, and after redo and undo", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    ($("json-io") as HTMLTextAreaElement).value = JSON.stringify(rich);
    $("json-import").click();
    await sleep(60);
    const before = exported();
    expect(before.title, "set-up").toBe("Revenue");
    expect(before.numberFormat?.locale, "set-up").toBe("da-DK");
    (document.querySelector(`#gallery .thumb[data-kind="pie"]`) as HTMLElement).click();
    await sleep(100);
    expect(exported().title, "the pick changed nothing").not.toBe("Revenue");
    key("z");
    await sleep(60);
    expect(exported()).toEqual(before);
    key("y");
    await sleep(60);
    key("z");
    await sleep(60);
    expect(exported()).toEqual(before);
  });
  it("the axis a Datamark tick replaced is still given back by the untick after an undo", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    ($("json-io") as HTMLTextAreaElement).value = JSON.stringify({
      kind: "clustered",
      decorations: { valueAxis: true },
      data: { categories: ["A", "B"], series: [{ name: "S", values: [1, 2] }] },
    });
    $("json-import").click();
    await sleep(60);
    const box = () =>
      [...document.querySelectorAll("label")]
        .find((l) => l.textContent === "Datamark axis (ticks only)")!
        .querySelector("input") as HTMLInputElement;
    const flip = (on: boolean) => {
      box().checked = on;
      box().dispatchEvent(new Event("change", { bubbles: true }));
    };
    flip(true);
    expect(exported().decorations?.valueAxis, "set-up").toBe("datamarks");
    (document.querySelector(`#gallery .thumb[data-kind="pie"]`) as HTMLElement).click();
    await sleep(100);
    key("z");
    await sleep(60);
    expect(exported().decorations?.valueAxis, "undo").toBe("datamarks");
    flip(false);
    expect(exported().decorations?.valueAxis, "the plain axis it replaced").toBe(true);
  });
  it("the Same scale pin a second sparkline row set aside is back when that row goes after an undo", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const { drawPreview } = await import("../src/taskpane/preview");
    const pane = await import("../src/taskpane/pane-state");
    ($("json-io") as HTMLTextAreaElement).value = JSON.stringify({
      kind: "line",
      multiples: { columns: 1 },
      decorations: { sparkline: true },
      scale: { max: 120, autoMax: 120 },
      data: { categories: ["a", "b"], series: [{ name: "A", values: [10, 20] }] },
    });
    $("json-import").click();
    await sleep(60);
    pane.state.sheet.cells.push(["B", "3", "4"]);
    drawPreview();
    expect(pane.state.scaleMax, "set-up").toBe("");
    (document.querySelector(`#gallery .thumb[data-kind="pie"]`) as HTMLElement).click();
    await sleep(100);
    key("z");
    await sleep(60);
    pane.state.sheet.cells.pop();
    drawPreview();
    expect(pane.state.scaleMax).toBe("120");
  });
});
