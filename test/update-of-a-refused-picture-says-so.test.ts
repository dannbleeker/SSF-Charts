// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { sampleConfig } from "../src/core/samples";
import { faults, installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, importConfig, selectionListener, sleep, typeInto } from "./helpers/pane-boot";

/**
 * An Update of a picture chart whose picture the host refuses is drawn as shapes: it says so, in red, and not "Done.". The Insert
 * said it already (picture-refused-by-the-host-is-not-said-to-have-landed.test.ts); the redraw did not read the answer.
 */
const PNG = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";
const RESCUE = "That chart is 300 shapes, too many for PowerPoint on the web to draw, so it went in as a picture.";
vi.mock("../src/taskpane/chart-picture", async (orig) => {
  const real = await orig<typeof import("../src/taskpane/chart-picture")>();
  const pic = { png: "data:image/png;base64," + PNG, warn: RESCUE };
  return { ...real, chartPicture: async () => pic };
});
const F = faults as Record<string, unknown>;
afterEach(() => {
  F.refuseShapeIdLoads = 0;
});

async function insertThenUpdate(refuse: number) {
  const slide = makeSlide("s1");
  const ctx: any = installHost([slide]);
  ctx.presentation.setSelectedSlides(["s1"]);
  await bootPane();
  $("render-image").click();
  await importConfig({ ...JSON.parse(JSON.stringify(sampleConfig("clustered"))), title: "t0" });
  const button = $<HTMLButtonElement>("insert");
  button.click();
  await sleep(30);
  for (let i = 0; i < 600 && button.disabled; i++) await sleep(10);
  // Select what the Insert drew and load it, so the next press is an Update of it.
  const drawn = slide.created.filter((x: any) => !x.deleted).map((x: any) => x.id);
  slide.setSelectedShapes(drawn.slice(0, 1));
  void selectionListener?.();
  await sleep(50);
  $("load-selection").click();
  await sleep(300);
  await typeInto($<HTMLInputElement>("chart-title"), "t1");
  F.refuseShapeIdLoads = refuse;
  button.click();
  await sleep(30);
  for (let i = 0; i < 600 && button.disabled; i++) await sleep(10);
  return { text: $("host-note").textContent ?? "", cls: $("host-note").className, label: button.textContent };
}

describe("an Update whose picture the host refused", () => {
  it("says the chart was drawn as shapes, in red", async () => {
    const { text, cls } = await insertThenUpdate(1);
    expect(text).toMatch(/refused the picture/);
    expect(text).not.toMatch(/Redrawn as a picture|Drawn as a picture|went in as a picture/);
    expect(cls).toContain("status-err");
  }, 120000);

  it("control: a host that takes the picture says nothing of the kind", async () => {
    const { text } = await insertThenUpdate(0);
    expect(text).not.toMatch(/refused the picture/);
  }, 120000);
});

describe("Same scale over picture charts whose pictures the host refused", () => {
  it("says it once for the charts, in red", async () => {
    const slide = makeSlide("s1");
    const ctx: any = installHost([slide]);
    ctx.presentation.setSelectedSlides(["s1"]);
    await bootPane();
    $("render-image").click();
    const press = async (id: string) => {
      const button = $<HTMLButtonElement>(id);
      button.click();
      await sleep(30);
      for (let i = 0; i < 600 && button.disabled; i++) await sleep(10);
    };
    for (const scale of [1, 100]) {
      const cfg = JSON.parse(JSON.stringify(sampleConfig("clustered")));
      for (const s of cfg.data.series) s.values = s.values.map((v: number) => v * scale);
      await importConfig(cfg);
      await press("insert-new");
    }
    F.refuseShapeIdLoads = 1;
    await press("same-scale");
    const text = $("host-note").textContent ?? "";
    expect(text).toMatch(/PowerPoint refused the picture of 1 chart, so it was drawn as shapes instead/);
    // The refused chart is not a rescued one: only the other chart went in as a picture.
    expect(text).toMatch(/1 chart was too dense for this host and went in as a picture/);
    expect($("host-note").className).toContain("status-err");
  }, 120000);

  it("counts the refusals: two refused pictures of two charts", async () => {
    const slide = makeSlide("s1");
    const ctx: any = installHost([slide]);
    ctx.presentation.setSelectedSlides(["s1"]);
    await bootPane();
    $("render-image").click();
    for (const scale of [1, 100]) {
      const cfg = JSON.parse(JSON.stringify(sampleConfig("clustered")));
      for (const s of cfg.data.series) s.values = s.values.map((v: number) => v * scale);
      await importConfig(cfg);
      const b = $<HTMLButtonElement>("insert-new");
      b.click();
      await sleep(30);
      for (let i = 0; i < 600 && b.disabled; i++) await sleep(10);
    }
    F.refusePictureFill = true;
    const b = $<HTMLButtonElement>("same-scale");
    b.click();
    await sleep(30);
    for (let i = 0; i < 600 && b.disabled; i++) await sleep(10);
    expect($("host-note").textContent).toMatch(
      /refused the pictures of 2 charts, so they were drawn as shapes instead/,
    );
    F.refusePictureFill = false;
  }, 120000);
});
