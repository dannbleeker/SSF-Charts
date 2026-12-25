// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { sampleConfig } from "../src/core/samples";
import { faults, installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, importConfig, sleep } from "./helpers/pane-boot";

/**
 * A PICTURE THE HOST REFUSED IS NOT A PICTURE THAT WENT IN.
 *
 * The rescue draws one picture; when the host refuses it the shapes are drawn instead. An element's insert threw away what
 * `insertSceneIntoSlide` returned and said, in green, "Inserted as a picture so it is complete" over native shapes and a rectangle
 * the refusal left. A chart's insert and the batch said the same, from the rasterizer's warning, whatever the draw then did.
 */
const PNG = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";
const RESCUE =
  "This PowerPoint cannot draw the wedge — that needs a newer Office (PowerPointApi 1.10). Inserted as a picture so it is complete; it stays an image here.";
vi.mock("../src/taskpane/chart-picture", async (orig) => {
  const real = await orig<typeof import("../src/taskpane/chart-picture")>();
  const pic = { png: "data:image/png;base64," + PNG, warn: RESCUE };
  return { ...real, chartPicture: async () => pic, pictureForUndrawableMarks: async () => pic };
});
const F = faults as Record<string, unknown>;
afterEach(() => {
  F.refuseShapeIdLoads = 0;
  F.refuseShapeDelete = false;
});

async function press(button: string, refuse: number, ignoreDelete: boolean, prep?: () => Promise<void> | void) {
  const slide = makeSlide("s1");
  const ctx: any = installHost([slide]);
  ctx.presentation.setSelectedSlides(["s1"]);
  await bootPane();
  await prep?.();
  F.refuseShapeIdLoads = refuse;
  F.refuseShapeDelete = ignoreDelete;
  $(button).click();
  await sleep(30);
  for (let i = 0; i < 600 && $<HTMLButtonElement>(button).disabled; i++) await sleep(10);
  return { text: $("host-note").textContent ?? "", cls: $("host-note").className };
}
const chart = () => importConfig({ ...JSON.parse(JSON.stringify(sampleConfig("clustered"))), title: "t0" });

describe("an element whose picture the host refused", () => {
  it("does not say it went in as a picture, and says the rectangle left", async () => {
    const { text, cls } = await press("harvey-insert", 1, true);
    expect(text).not.toMatch(/as a picture/);
    expect(text).toMatch(/refused the picture and left 1 shape of it on the slide/);
    expect(text).not.toMatch(/edit|Update|settings/i);
    expect(cls).toContain("status-err");
  }, 120000);

  it("a clean cleanup still says the picture was refused and the shapes drawn instead", async () => {
    const { text, cls } = await press("harvey-insert", 1, false);
    expect(text).not.toMatch(/as a picture/);
    expect(text).toMatch(/refused the picture, so it was drawn as shapes instead/);
    expect(cls).toContain("status-err");
  }, 120000);

  it("control: a host that takes the picture says the rescue", async () => {
    const { text } = await press("harvey-insert", 0, false);
    expect(text).toMatch(/Inserted as a picture so it is complete/);
  }, 120000);
});

describe("a chart whose picture the host refused", () => {
  it("does not say it went in as a picture", async () => {
    const { text, cls } = await press("insert", 1, true, chart);
    expect(text).not.toMatch(/as a picture/);
    expect(text).toMatch(/refused the picture and left 1 shape of it on the slide/);
    expect(cls).toContain("status-err");
  }, 120000);

  it("a clean cleanup says the shapes were drawn instead", async () => {
    const { text } = await press("insert", 1, false, chart);
    expect(text).not.toMatch(/as a picture/);
    expect(text).toMatch(/refused the picture, so it was drawn as shapes instead/);
  }, 120000);

  it("control: a host that takes the picture says the rescue", async () => {
    const { text } = await press("insert", 0, false, chart);
    expect(text).toMatch(/Inserted as a picture so it is complete/);
  }, 120000);
});

describe("the batch whose picture the host refused", () => {
  const batch = () => {
    ($("json-io") as HTMLTextAreaElement).value = JSON.stringify([
      { ...JSON.parse(JSON.stringify(sampleConfig("clustered"))), title: "b0" },
    ]);
  };
  it("counts it as fallen back to shapes, not as gone in as a picture", async () => {
    const { text } = await press("json-insert-batch", 1, false, batch);
    expect(text).not.toMatch(/went in as a picture/);
    expect(text).toMatch(/1 image chart fell back to native shapes/);
  }, 120000);

  it("control: a host that takes the picture says it went in as one", async () => {
    const { text } = await press("json-insert-batch", 0, false, batch);
    expect(text).toMatch(/went in as a picture/);
  }, 120000);
});
