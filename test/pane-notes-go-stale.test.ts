// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { buildChart } from "../src/core/chart";
import { $, bootPane, importText, selectionListener, sleep, typeInto } from "./helpers/pane-boot";

async function until(what: string, cond: () => boolean, ms = 8000) {
  const end = Date.now() + ms;
  while (!cond()) {
    if (Date.now() > end) throw new Error("timeout " + what + " note=" + $("host-note").textContent);
    await sleep(5);
  }
}
const pick = async (kind: string) => {
  (document.querySelector(`#gallery .thumb[data-kind="${kind}"]`) as HTMLElement).click();
  await sleep(200);
};

describe("a note whose premise no longer holds goes away", () => {
  it("'edits will update it in place' is dropped when a chart-type pick drops the target", async () => {
    const slides = [makeSlide("s1")];
    const ctx: any = installHost(slides);
    const renderer = await import("../src/render/powerpoint");
    const cfg: any = {
      kind: "stacked",
      title: "A",
      width: 400,
      height: 260,
      data: { categories: ["A", "B"], series: [{ name: "S", values: [1, 2] }] },
    };
    const target: any = await renderer.insertSceneIntoSlide(buildChart(cfg), {
      tagData: JSON.stringify(cfg),
      slideId: "s1",
    });
    await bootPane();
    ctx.presentation.setSelectedSlides(["s1"]);
    slides[0].setSelectedShapes([target.shapeId]);
    void selectionListener?.();
    $("load-selection").click();
    await until("load", () => $("insert").textContent === "Update chart");
    expect($("host-note").textContent).toMatch(/update it in place/);
    await pick("pie");
    expect($("insert").textContent).toBe("Insert into slide");
    expect($("host-note").textContent, "note still says edits update the chart in place").not.toMatch(
      /update it in place/,
    );
  });

  it("a red 'Invalid JSON' note is gone after the next edit", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importText("{");
    expect($("host-note").textContent).toMatch(/Invalid JSON/);
    expect($("host-note").className).toMatch(/status-err/);
    await typeInto($("chart-title") as HTMLInputElement, "x");
    expect($("host-note").textContent, "error note survived a later edit").toBe("");
    await importText("[]");
    expect($("host-note").className).toMatch(/status-err/);
    await pick("pie");
    expect($("host-note").textContent).toBe("");
  });
});
