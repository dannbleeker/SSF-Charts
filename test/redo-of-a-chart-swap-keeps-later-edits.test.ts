// @vitest-environment jsdom
import { afterAll, describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, exportCfg, importConfig, optionLabel, selectionListener, sleep } from "./helpers/pane-boot";

afterAll(async () => {
  await sleep(250);
});

const key = (k: string) =>
  document.dispatchEvent(new KeyboardEvent("keydown", { key: k, ctrlKey: true, bubbles: true, cancelable: true }));
const undo = () => key("z");
const redo = () => key("y");
const pickKind = async (kind: string) => {
  (document.querySelector(`#gallery .thumb[data-kind="${kind}"]`) as HTMLElement).click();
  await sleep(100);
};
const setTitle = (v: string) => {
  const t = $<HTMLInputElement>("chart-title");
  t.value = v;
  t.dispatchEvent(new Event("input", { bubbles: true }));
};
const valueAxis = () => optionLabel("Value axis").querySelector("input") as HTMLInputElement;
const tickValueAxis = (on: boolean) => {
  const box = valueAxis();
  box.checked = on;
  box.dispatchEvent(new Event("change", { bubbles: true }));
};

/** After the swap the person types a title and sets Value axis; neither is an undo step. */
async function editAfterSwap(): Promise<void> {
  setTitle("Set after the swap");
  tickValueAxis(true);
  await sleep(60);
}

describe("Ctrl+Y after Ctrl+Z over a chart swap returns the chart as it was when it was undone", () => {
  it("a kind pick: the title and the Value axis set after the pick survive undo and redo", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await pickKind("clustered");
    await editAfterSwap();
    const held = exportCfg();
    expect(held.title).toBe("Set after the swap");
    undo();
    expect(exportCfg().title).not.toBe("Set after the swap");
    redo();
    const back = exportCfg();
    expect(back.title, "redo lost the title typed after the swap").toBe("Set after the swap");
    expect(back.decorations.valueAxis, "redo lost the Value axis").toBe(held.decorations.valueAxis);
    expect(valueAxis().checked).toBe(true);
  });
  it("a JSON import", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importConfig({
      kind: "clustered",
      title: "Imported",
      data: { categories: ["A", "B"], series: [{ name: "S", values: [1, 2] }] },
    });
    await editAfterSwap();
    undo();
    redo();
    expect(exportCfg().title).toBe("Set after the swap");
    expect(valueAxis().checked).toBe(true);
  });
  it("a template", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const sel = $<HTMLSelectElement>("template-list");
    sel.value = sel.querySelector<HTMLOptionElement>("option[value^='builtin:']")!.value;
    sel.dispatchEvent(new Event("change"));
    await sleep(100);
    await editAfterSwap();
    undo();
    redo();
    expect(exportCfg().title).toBe("Set after the swap");
    expect(valueAxis().checked).toBe(true);
  });
  it("Edit selected chart", async () => {
    const slides = [makeSlide("s1")];
    const ctx: any = installHost(slides);
    const renderer = await import("../src/render/powerpoint");
    const cfg: any = {
      kind: "clustered",
      title: "On the slide",
      width: 400,
      height: 260,
      data: { categories: ["A", "B"], series: [{ name: "Slide series", values: [1, 2] }] },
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
    for (let i = 0; i < 200 && $("insert").textContent !== "Update chart"; i++) await sleep(10);
    await editAfterSwap();
    undo();
    redo();
    expect(exportCfg().title).toBe("Set after the swap");
    expect(valueAxis().checked).toBe(true);
  });
  it("the other way: what is set on the restored chart between undo and redo is kept by the second undo", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    setTitle("Before the pick");
    await pickKind("clustered");
    undo();
    setTitle("Changed on the restored chart");
    redo();
    undo();
    expect(exportCfg().title).toBe("Changed on the restored chart");
  });
});
