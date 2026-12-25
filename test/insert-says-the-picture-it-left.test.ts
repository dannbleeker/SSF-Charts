// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { sampleConfig } from "../src/core/samples";
import { faults, installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, importConfig, sleep } from "./helpers/pane-boot";

/**
 * INSERT SAYS THE PICTURE RECTANGLE THE HOST REFUSED AND WOULD NOT DELETE.
 *
 * When the host refuses a chart picture and ignores the cleanup delete, the Insert's target carries `pictureLeft` (or
 * `pictureLeftUnknown`) and Update and Explode say it (`shapesLeftSentences`). Insert's note (`insertOutcome`) and the batch's
 * (`batchClauses`) hand-picked their fields, never read these, and printed a green "Done." over a stray rectangle on the slide.
 * They now read the whole `UpdateLeft` record; an Insert that got no id (so no target) says it through what the renderer notes.
 */
const PNG = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";
vi.mock("../src/taskpane/chart-picture", async (orig) => {
  const real = await orig<typeof import("../src/taskpane/chart-picture")>();
  return { ...real, chartPicture: async () => ({ png: "data:image/png;base64," + PNG }) };
});
const F = faults as Record<string, unknown>;
afterEach(() => {
  F.refuseShapeIdLoads = 0;
  F.refuseShapeDelete = false;
});

async function insertWith(refuse: number, ignoreDelete: boolean) {
  const slide = makeSlide("s1");
  installHost([slide]);
  await bootPane();
  await importConfig({ ...JSON.parse(JSON.stringify(sampleConfig("clustered"))), title: "t0", render: "image" });
  F.refuseShapeIdLoads = refuse;
  F.refuseShapeDelete = ignoreDelete;
  $("insert").click();
  await sleep(30);
  for (let i = 0; i < 600 && $<HTMLButtonElement>("insert").disabled; i++) await sleep(10);
  return { slide, text: $("host-note").textContent ?? "", cls: $("host-note").className };
}

describe("Insert after the host refused the picture", () => {
  it("says the rectangle it could not delete, in the error colour", async () => {
    const { text, cls } = await insertWith(1, true);
    expect(text).toMatch(/refused the picture and left 1 shape of it on the slide/);
    expect(cls).toContain("status-err");
  }, 120000);

  it("control: a host that took the cleanup delete leaves nothing to say but that shapes were drawn", async () => {
    const { text } = await insertWith(1, false);
    expect(text).not.toMatch(/refused the picture and left/);
    expect(text).toMatch(/refused the picture, so it was drawn as shapes instead/);
  }, 120000);

  it("control: a host that refuses nothing says nothing about it", async () => {
    const { text } = await insertWith(0, true);
    expect(text).not.toMatch(/refused the picture/);
  }, 120000);
});

describe("Insert batch after the host refused the picture", () => {
  async function batchWith(refuse: number, ignoreDelete: boolean) {
    const slide = makeSlide("s1");
    installHost([slide]);
    await bootPane();
    ($("json-io") as HTMLTextAreaElement).value = JSON.stringify([
      { ...JSON.parse(JSON.stringify(sampleConfig("clustered"))), title: "b0", render: "image" },
    ]);
    F.refuseShapeIdLoads = refuse;
    F.refuseShapeDelete = ignoreDelete;
    $("json-insert-batch").click();
    await sleep(30);
    for (let i = 0; i < 600 && $<HTMLButtonElement>("json-insert-batch").disabled; i++) await sleep(10);
    return { slide, text: $("host-note").textContent ?? "", cls: $("host-note").className };
  }

  it("says the rectangle it could not delete", async () => {
    const { text, cls } = await batchWith(1, true);
    expect(text).toMatch(/refused the picture and left 1 shape of it on the slide/);
    expect(cls).toContain("status-err");
  }, 120000);

  it("control: a host that took the cleanup delete says nothing about it", async () => {
    const { text } = await batchWith(1, false);
    expect(text).not.toMatch(/refused the picture/);
  }, 120000);
});

describe("an Insert that got no id", () => {
  it("still says the rectangle the refused picture left, through what the renderer noted", async () => {
    F.refuseIdLeftTopLoads = 2;
    try {
      const { text, cls } = await insertWith(1, true);
      expect(text).toMatch(/refused the picture and left 1 shape of it on the slide/);
      expect(cls).toContain("status-err");
    } finally {
      F.refuseIdLeftTopLoads = 0;
    }
  }, 120000);

  it("the renderer hands the unnamed Insert's leftover on, once", async () => {
    vi.resetModules();
    const R = await import("../src/render/powerpoint");
    const slide = makeSlide("s1");
    installHost([slide], [], slide);
    R._resetSlideSizeCache();
    const cfg: any = { ...JSON.parse(JSON.stringify(sampleConfig("clustered"))), title: "t0" };
    const { buildChart } = await import("../src/core/chart");
    F.refuseIdLeftTopLoads = 2;
    F.refuseShapeIdLoads = 1;
    F.refuseShapeDelete = true;
    try {
      const out = await R.insertSceneIntoSlide(buildChart(cfg), {
        tagData: JSON.stringify(cfg),
        left: 20,
        top: 20,
        slideId: "s1",
        pictureBase64: "data:image/png;base64," + PNG,
      });
      expect(out).toBeNull();
      expect(R.takeUnnamedInsertLeft()).toEqual({ pictureLeft: 1 });
      expect(R.takeUnnamedInsertLeft()).toEqual({});
    } finally {
      F.refuseIdLeftTopLoads = 0;
    }
  }, 120000);
});
