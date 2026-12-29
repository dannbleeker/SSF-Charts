// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { faults, hostSlideSize, installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * "Undo (Ctrl+Z) restores the picture / the version that was" beside "the old chart could not be removed": a host that refuses the
 * settings tag AND ignores the delete left the old chart on the slide, and the note sent the person to Undo for it. The Undo
 * sentence is said only when the old chart is gone. Explode calls what it replaced a picture.
 */
vi.mock("../src/taskpane/chart-picture", async (orig) => ({
  ...((await orig()) as object),
  rasterizeScene: async () =>
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==",
}));

const PNG = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";

afterEach(() => {
  vi.unstubAllGlobals();
  faults.refuseShapeDelete = false;
  faults.refuseTagNames = [];
});

async function host() {
  const slides = [makeSlide("s1")];
  const ctx = installHost(slides, [], slides[0]) as { presentation: { setSelectedSlides(ids: string[]): void } };
  hostSlideSize.cx = 12192000;
  hostSlideSize.cy = 6858000;
  await bootPane();
  const R = await import("../src/render/powerpoint");
  R._resetSlideSizeCache();
  return { R, slides, ctx };
}

async function explode(ignoreDelete: boolean) {
  const { R, slides, ctx } = await host();
  const cfg = JSON.parse(JSON.stringify(sampleConfig("heatmap")));
  cfg.title = "A";
  cfg.render = "image";
  const target = (await R.insertSceneIntoSlide(buildChart(cfg), {
    tagData: JSON.stringify(cfg),
    slideId: "s1",
    left: 20,
    top: 20,
    pictureBase64: PNG,
  })) as { shapeId: string };
  const sl = slides[0];
  const { createGuard } = await import("../src/taskpane/action-guard");
  const guard = createGuard(document.createElement("button"));
  faults.refuseTagNames = ["POWERCHART_CONFIG"];
  faults.refuseShapeDelete = ignoreDelete;
  const EX = await import("../src/taskpane/explode");
  ctx.presentation.setSelectedSlides(["s1"]);
  (sl as unknown as { setSelectedShapes(ids: string[]): void }).setSelectedShapes([target.shapeId]);
  await guard(EX.doExplode, EX.paneAtPress)();
  await sleep(30);
  return $("host-note").textContent ?? "";
}

async function update(ignoreDelete: boolean) {
  const { R } = await host();
  const cfg = { ...JSON.parse(JSON.stringify(sampleConfig("clustered"))), title: "A" };
  await R.insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), slideId: "s1", left: 30, top: 30 });
  const target = (await R.listChartsInDeck()).charts[0]!.target;
  faults.refuseTagNames = ["POWERCHART_CONFIG"];
  faults.refuseShapeDelete = ignoreDelete;
  const { updateChartOnSlide } = await import("../src/taskpane/update-chart");
  await updateChartOnSlide({ ...cfg, title: "A2" } as never, target as never, { width: 480, height: 300 });
  await sleep(30);
  return $("host-note").textContent ?? "";
}

async function sameScale(ignoreDelete: boolean) {
  const { R } = await host();
  for (const [i, scale] of [1, 5].entries()) {
    const values = [1, 2, 3, 1, 2, 3, 1, 2].map((v) => v * scale);
    const cfg = {
      kind: "stacked",
      title: `C${i}`,
      width: 280,
      height: 260,
      data: { categories: values.map((_, k) => `K${k}`), series: [{ name: "S", values }] },
    };
    await R.insertSceneIntoSlide(buildChart(cfg as never), {
      tagData: JSON.stringify(cfg),
      slideId: "s1",
      left: 20 + i * 300,
      top: 20,
    });
  }
  faults.refuseTagNames = ["POWERCHART_CONFIG"];
  faults.refuseShapeDelete = ignoreDelete;
  $("same-scale").click();
  for (let i = 0; i < 400; i++) {
    await sleep(20);
    if (i > 3 && !$("host-note").className.includes("busy") && !($("insert") as HTMLButtonElement).disabled) break;
  }
  await sleep(50);
  return $("host-note").textContent ?? "";
}

const UNDO = /Undo \(Ctrl\+Z\) (brings|restores)/;

describe("a chart whose settings could not be saved, redrawn over an old one", () => {
  it("Explode: an ignored delete leaves no Undo promise, and the old thing is a picture", async () => {
    const text = await explode(true);
    expect(text).toMatch(/would not save the chart's settings onto them/);
    expect(text).toMatch(/could not be removed/);
    expect(text).not.toMatch(UNDO);
    expect(text, "what Explode replaced is a picture").not.toMatch(/the old chart/);
  }, 60000);
  it("Explode control: the delete taken keeps the Undo sentence", async () => {
    expect(await explode(false)).toMatch(UNDO);
  }, 60000);

  it("Update: an ignored delete leaves no Undo promise", async () => {
    const text = await update(true);
    expect(text).toMatch(/would not save the chart's settings back onto it/);
    expect(text).toMatch(/could not be removed|still on the slide/);
    expect(text).not.toMatch(UNDO);
  }, 60000);
  it("Update control: the delete taken keeps the Undo sentence", async () => {
    expect(await update(false)).toMatch(UNDO);
  }, 60000);

  it("Same scale: an ignored delete leaves no Undo promise", async () => {
    const text = await sameScale(true);
    expect(text).toMatch(/no longer editable from the pane/);
    expect(text).not.toMatch(UNDO);
  }, 60000);
  it("Same scale control: the delete taken keeps the Undo sentence", async () => {
    expect(await sameScale(false)).toMatch(UNDO);
  }, 60000);
});
