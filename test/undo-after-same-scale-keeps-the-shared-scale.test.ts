// @vitest-environment jsdom
import { expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, selectionListener, sleep } from "./helpers/pane-boot";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

const cfgOf = (title: string, values: number[]): ChartConfig => ({
  kind: "clustered",
  title,
  width: 400,
  height: 260,
  data: { categories: ["A", "B"], series: [{ name: "S", values }] },
});
const settle = async () => {
  for (let i = 0; i < 300; i++) {
    await sleep(20);
    if (i > 3 && !$("host-note").className.includes("busy") && !($("insert") as HTMLButtonElement).disabled) break;
  }
};

/** The held chart followed the redraw but not its new axis: Update after Ctrl+Z took the shared scale off the slide and said "Done.". */
it("Ctrl+Z after a type pick and a Same scale brings the chart back with the shared scale", async () => {
  const slides = [makeSlide("s1"), makeSlide("s2")];
  const ctx: any = installHost(slides);
  const renderer = await import("../src/render/powerpoint");
  const ids: string[] = [];
  for (const [i, c] of [cfgOf("One", [1, 2]), cfgOf("Two", [3, 400])].entries()) {
    const at: any = await renderer.insertSceneIntoSlide(buildChart(c), {
      tagData: JSON.stringify(c),
      slideId: "s" + (i + 1),
    });
    ids.push(at.shapeId);
  }
  await bootPane();
  ctx.presentation.setSelectedSlides(["s1"]);
  slides[0].setSelectedShapes([ids[0]]);
  void selectionListener?.();
  await sleep(100);
  $("load-selection").click();
  await settle();
  const exported = (): ChartConfig => {
    $("json-export").click();
    return JSON.parse(($("json-io") as HTMLTextAreaElement).value) as ChartConfig;
  };
  expect(exported().title, "set-up").toBe("One");
  (document.querySelector('#gallery .thumb[data-kind="pie"]') as HTMLElement).click();
  await sleep(100);
  slides[0].setSelectedShapes([]);
  $("same-scale").click();
  await settle();
  expect($("host-note").textContent, "set-up").toContain("Same scale applied to 2 charts");
  document.dispatchEvent(new KeyboardEvent("keydown", { key: "z", ctrlKey: true, bubbles: true, cancelable: true }));
  await sleep(100);
  expect(exported().title).toBe("One");
  expect(exported().scale?.max).toBe(400);
});
