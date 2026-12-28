// @vitest-environment jsdom
import { expect, it } from "vitest";
import { installHost, makeSlide, type FakeShape } from "./helpers/office-host";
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
/** The group stretched by its handles: every member scales about its corner, and the group's box with them. */
function stretch(group: FakeShape, by: number): void {
  const { left, top } = group;
  for (const k of group.grouped as FakeShape[])
    Object.assign(k, {
      left: left + (k.left - left) * by,
      top: top + (k.top - top) * by,
      width: k.width * by,
      height: k.height * by,
    });
  Object.assign(group, { width: group.width * by, height: group.height * by });
}

/** The held chart followed the redraw but not the size it was kept at: Update after Ctrl+Z shrank the chart and said "Done.". */
it("Ctrl+Z after a Same scale brings a stretched chart back at the size it was stretched to", async () => {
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
  const load = async (i: number) => {
    ctx.presentation.setSelectedSlides([`s${i + 1}`]);
    slides[i].setSelectedShapes([ids[i]]);
    void selectionListener?.();
    await sleep(100);
    $("load-selection").click();
    await settle();
  };
  const exported = (): ChartConfig => {
    $("json-export").click();
    return JSON.parse(($("json-io") as HTMLTextAreaElement).value) as ChartConfig;
  };
  stretch(
    slides[0].created.find((s) => s.type === "group" && !s.deleted)!,
    1.5,
  );
  await load(0);
  await load(1);
  expect(exported().title, "set-up").toBe("Two");
  for (const s of slides) s.setSelectedShapes([]);
  $("same-scale").click();
  await settle();
  expect($("host-note").textContent, "set-up").toContain("Same scale applied to 2 charts");
  document.dispatchEvent(new KeyboardEvent("keydown", { key: "z", ctrlKey: true, bubbles: true, cancelable: true }));
  await sleep(100);
  const back = exported();
  expect([back.title, back.width, back.height]).toEqual(["One", 600, 390]);
}, 40000);
