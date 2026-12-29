// @vitest-environment jsdom
import { afterAll, describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, selectionListener, sleep } from "./helpers/pane-boot";

afterAll(async () => {
  await sleep(250);
});
const cell = (r: number, c: number) =>
  document.querySelector<HTMLInputElement>(`#datasheet input[data-row="${r}"][data-col="${c}"]`)!;
const key = (k: string, shift = false) =>
  document.dispatchEvent(
    new KeyboardEvent("keydown", { key: k, ctrlKey: true, shiftKey: shift, bubbles: true, cancelable: true }),
  );
const undo = () => key("z");
const redo = () => key("y");
const typeCell = (r: number, c: number, v: string) => {
  const el = cell(r, c);
  el.value = v;
  el.dispatchEvent(new Event("input", { bubbles: true }));
};
const pickKind = async (kind: string) => {
  (document.querySelector(`#gallery .thumb[data-kind="${kind}"]`) as HTMLElement).click();
  await sleep(100);
};
const activeKind = () => document.querySelector<HTMLElement>("#gallery .thumb.active")?.dataset.kind;
const setTitle = (v: string) => {
  const t = $<HTMLInputElement>("chart-title");
  t.value = v;
  t.dispatchEvent(new Event("input", { bubbles: true }));
};

describe("a chart-type pick or template apply is one undoable step, not a one-way door for the user's data", () => {
  it("Ctrl+Z after picking another chart type brings back the typed data, the kind and the options", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const before = activeKind();
    typeCell(1, 1, "777");
    setTitle("My title");
    await pickKind("pie");
    expect(cell(1, 1).value).not.toBe("777"); // premise: the pie sample replaced it
    expect(activeKind()).toBe("pie");
    undo();
    expect(cell(1, 1).value, "the type pick destroyed the typed data").toBe("777");
    expect(activeKind(), "and Ctrl+Z left the new kind").toBe(before);
    expect($<HTMLInputElement>("chart-title").value).toBe("My title");
  });
  it("Ctrl+Y puts the picked type back, and Ctrl+Z again walks on through the earlier chart's own edits", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const original = cell(1, 1).value;
    typeCell(1, 1, "777");
    await pickKind("pie");
    const pieValue = cell(1, 1).value;
    undo();
    expect(cell(1, 1).value).toBe("777");
    redo();
    expect(activeKind()).toBe("pie");
    expect(cell(1, 1).value).toBe(pieValue);
    undo();
    undo(); // the typed value itself
    expect(cell(1, 1).value).toBe(original);
  });
  it("the same type picked again is no step: Ctrl+Z still goes back to the chart before", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const before = activeKind();
    await pickKind("pie");
    await pickKind("pie");
    undo();
    expect(activeKind()).toBe(before);
    // Nor does it take away what Ctrl+Y still holds.
    await pickKind("pie");
    typeCell(1, 1, "777");
    undo();
    await pickKind("pie");
    redo();
    expect(cell(1, 1).value).toBe("777");
  });
  it("Ctrl+Z after applying a template brings the typed data back", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    typeCell(1, 1, "777");
    const sel = $<HTMLSelectElement>("template-list");
    sel.value = sel.querySelector<HTMLOptionElement>("option[value^='builtin:']")!.value;
    sel.dispatchEvent(new Event("change"));
    await sleep(100);
    expect(cell(1, 1).value).not.toBe("777");
    undo();
    expect(cell(1, 1).value, "the template apply destroyed the typed data").toBe("777");
  });
  it("Ctrl+Z after Edit selected chart brings back the pane edits it replaced", async () => {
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
    typeCell(1, 1, "777");
    ctx.presentation.setSelectedSlides(["s1"]);
    slides[0].setSelectedShapes([target.shapeId]);
    void selectionListener?.();
    $("load-selection").click();
    for (let i = 0; i < 200 && $("insert").textContent !== "Update chart"; i++) await sleep(10);
    expect(cell(1, 0).value).toBe("Slide series");
    undo();
    expect(cell(1, 1).value, "Edit selected chart destroyed the pane's unpushed edits").toBe("777");
    expect($("insert").textContent, "and its target came back with it").toBe("Insert into slide");
    redo();
    expect(cell(1, 0).value).toBe("Slide series");
  });
});
