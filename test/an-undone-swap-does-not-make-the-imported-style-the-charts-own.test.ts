// @vitest-environment jsdom
/**
 * Ctrl+Z after a type pick brought the chart back with the imported (or deck) style as its OWN: it then ignored every later change of
 * style, "Remove style" included. The held chart was the config it is drawn with, and that is a merge of both.
 */
import { afterAll, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

afterAll(async () => {
  await sleep(250);
});

const key = (k: string) =>
  document.dispatchEvent(new KeyboardEvent("keydown", { key: k, ctrlKey: true, bubbles: true, cancelable: true }));

it("a chart that comes back by undo or redo still follows the style in force", async () => {
  installHost([makeSlide("s1")]);
  await bootPane();
  const pane = await import("../src/taskpane/pane-state");
  const importStyle = async (style: object) => {
    ($("json-io") as HTMLTextAreaElement).value = JSON.stringify(style);
    $("style-import").click();
    await sleep(40);
  };
  await importStyle({ palette: ["#ff0000", "#00ff00"], fontSize: 14 });
  expect(pane.mergedStyle()?.fontSize, "set-up").toBe(14);
  const own = () => ({ style: pane.state.style, paletteName: pane.state.paletteName });
  const before = own();
  (document.querySelector('#gallery .thumb[data-kind="pie"]') as HTMLElement).click();
  await sleep(60);
  const picked = own();
  key("z");
  await sleep(60);
  expect(pane.state.kind, "set-up").not.toBe("pie");
  expect(own()).toEqual(before);
  key("y");
  await sleep(60);
  expect(pane.state.kind, "set-up").toBe("pie");
  expect(own()).toEqual(picked);
  key("z");
  await sleep(60);
  await importStyle({ palette: ["#0000ff", "#000000"], fontSize: 9 });
  expect(pane.mergedStyle()).toMatchObject({ palette: ["#0000ff", "#000000"], fontSize: 9 });
});

it("an edit that comes back over the same chart, read again from its slide, is on its way to it", async () => {
  installHost([makeSlide("s1")]);
  await bootPane();
  const pane = await import("../src/taskpane/pane-state");
  const { applyConfig } = await import("../src/taskpane/apply-config");
  const { autoUpdateOnItsWay } = await import("../src/taskpane/preview");
  const { sampleConfig } = await import("../src/core/samples");
  ($("auto-update") as HTMLInputElement).checked = true;
  const target = () => ({ slideId: "s1", shapeId: "chart", left: 0, top: 0 });
  const onSlide = { ...sampleConfig("stacked"), title: "On the slide" };
  applyConfig(onSlide, target());
  pane.state.title = "Typed";
  applyConfig(onSlide, target());
  expect(autoUpdateOnItsWay(), "set-up").toBe(false);
  key("z");
  expect(pane.state.title).toBe("Typed");
  await sleep(150);
  expect(autoUpdateOnItsWay()).toBe(true);
  // Read again with nothing typed there is no step to undo, and nothing to send.
  key("y");
  applyConfig(onSlide, target());
  await sleep(150);
  expect(autoUpdateOnItsWay()).toBe(false);
});

/** With Auto-update on, Ctrl+Z back to a chart of the deck redrew it on its slide, in the imported style, though nobody had edited it. */
it("a chart of the deck that comes back by undo or redo is not written to its slide", async () => {
  installHost([makeSlide("s1"), makeSlide("s2")]);
  await bootPane();
  const pane = await import("../src/taskpane/pane-state");
  const { applyConfig } = await import("../src/taskpane/apply-config");
  const { autoUpdateOnItsWay } = await import("../src/taskpane/preview");
  const { sampleConfig } = await import("../src/core/samples");
  ($("auto-update") as HTMLInputElement).checked = true;
  const target = (slideId: string) => ({ slideId, shapeId: `chart-${slideId}`, left: 0, top: 0 });
  applyConfig(sampleConfig("stacked"), target("s1"));
  applyConfig(sampleConfig("pie"), target("s2"));
  for (const [k, slide, kind] of [
    ["z", "s1", "stacked"],
    ["y", "s2", "pie"],
  ]) {
    key(k);
    expect([pane.state.editTarget?.slideId, pane.state.kind], "set-up").toEqual([slide, kind]);
    expect(autoUpdateOnItsWay()).toBe(false);
    await sleep(150);
    expect(autoUpdateOnItsWay()).toBe(false);
    expect($("preview").querySelectorAll("svg")).toHaveLength(1);
  }
});
