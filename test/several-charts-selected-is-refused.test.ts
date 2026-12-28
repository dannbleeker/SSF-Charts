// @vitest-environment jsdom
/**
 * EDIT AND EXPLODE WORK ON ONE CHART, AND REFUSE A SELECTION OF SEVERAL.
 *
 * They took the first chart whose settings PowerPoint answered for, which need not be the one the person selected first, and
 * said nothing about the others. Owner's decision, 2026-12-24: change nothing and say "select one chart".
 */
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { CHART_TAG } from "../src/render/powerpoint";
import { installHost, makeShape, makeSlide, tagValueLoads, userClicksShape } from "./helpers/office-host";
import { $, bootPane, selectionListener, sleep } from "./helpers/pane-boot";

beforeEach(() => {
  vi.resetModules();
  tagValueLoads.length = 0;
});
afterEach(() => {
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
});

const config = (title: string) =>
  JSON.stringify({
    kind: "pie",
    title,
    width: 480,
    height: 300,
    data: { categories: ["A", "B"], series: [{ name: "S", values: [1, 2] }] },
  });

/** Selected shapes: a chart for each title, a plain shape for each null. */
async function pane(titles: (string | null)[]) {
  const slide = makeSlide("s1");
  const shapes = titles.map((title, i) => {
    const s = makeShape("geometricShape", "rectangle", { left: 10 + i * 70, top: 10, width: 50, height: 50 });
    if (title) s.tagStore.set(CHART_TAG, config(title));
    slide.created.push(s);
    return s;
  });
  installHost([slide], shapes, slide, (v) => v !== "1.8");
  await bootPane();
  tagValueLoads.length = 0;
  return { slide, shapes };
}

async function press(act: () => Promise<void>): Promise<string> {
  const { createGuard } = await import("../src/taskpane/action-guard");
  await createGuard(document.createElement("button"))(act)();
  await sleep(30);
  return $("host-note").textContent ?? "";
}
const edit = async () => press((await import("../src/taskpane/selection-load")).doLoadSelection);
const explode = async () => {
  const { doExplode, paneAtPress } = await import("../src/taskpane/explode");
  const pressed = paneAtPress();
  return press(() => doExplode(pressed));
};
const paneState = async () => (await import("../src/taskpane/pane-state")).state;

const REFUSED = "2 charts are selected — select one chart and try again. Nothing was changed.";

describe("several charts selected", () => {
  it("Edit selected chart loads none of them and says to select one", async () => {
    await pane(["First", null, "Second"]);
    const before = (await paneState()).editTarget;
    expect(await edit()).toBe(REFUSED);
    expect($("host-note").className).toContain("status-err");
    expect((await paneState()).editTarget).toBe(before);
    expect(tagValueLoads, "no chart's settings were read").toEqual([]);
  });

  it("Explode leaves the slide alone, also when the pane holds one of the charts", async () => {
    const { slide, shapes } = await pane(["First", "Second"]);
    const state = await paneState();
    state.editTarget = { slideId: "s1", shapeId: shapes[1].id, left: 80, top: 10 };
    const before = slide.created.map((s) => s.id);
    expect(await explode()).toBe(REFUSED);
    expect(slide.created.map((s) => s.id)).toEqual(before);
    expect(state.editTarget?.shapeId).toBe(shapes[1].id);
  });

  it("the banner makes no offer that Edit it would refuse", async () => {
    await pane(["First", "Second"]);
    $("selection-banner").style.display = "";
    void selectionListener?.();
    await sleep(60);
    expect($("selection-banner").style.display).toBe("none");
  });

  it("control: one chart among plain shapes is edited, and offered by the banner", async () => {
    const { shapes } = await pane([null, "Only", null]);
    expect(await edit()).toMatch(/^Chart loaded/);
    const state = await paneState();
    expect(state.editTarget?.shapeId).toBe(shapes[1].id);
    state.editTarget = null;
    userClicksShape(shapes[1].id);
    await sleep(60);
    expect($("selection-banner").style.display).toBe("");
  });
});
