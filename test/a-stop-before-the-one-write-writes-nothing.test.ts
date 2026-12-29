import { afterEach, describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";
import { chartOnItsOwnSlideAsFile, insertSlidesFromPptx, replaceSlideWithDeck } from "../src/render/pptx-insert";
import { insertSceneIntoSlide, updateChartsInSlides } from "../src/render/powerpoint";
import { isStopped, requestStop, resetStop } from "../src/render/run-stop";
import { liveShapes } from "./helpers/group-resize";
import { installHost, makeSlide } from "./helpers/office-host";

/**
 * A chart that goes in as one picture, or as a slide of its own from a file, is written by one call. A Stop pressed before that
 * call was asked about only between the batches of a chart of shapes, so the picture or the slide went in all the same.
 */
const cfg: ChartConfig = { ...sampleConfig("stacked"), width: 480, height: 300 };
const picture = { tagData: JSON.stringify(cfg), pictureBase64: "iVBORw0KGgo=" };
const outcome = (p: Promise<unknown>) => p.then(() => "done").catch((e) => (isStopped(e) ? "stopped" : String(e)));

afterEach(() => resetStop());

/** A deck of one slide that takes slides from a file, and what it was handed. */
function deck() {
  const slide = makeSlide("s1");
  const ctx = installHost([slide]) as unknown as {
    presentation: Record<string, unknown>;
    sync: (v?: unknown) => Promise<unknown>;
  };
  const files: string[] = [];
  ctx.presentation.insertSlidesFromBase64 = (b64: string) => files.push(b64);
  return { slide, files, ctx };
}

describe("a Stop pressed before the one write", () => {
  it("puts no picture on the slide", async () => {
    const { slide } = deck();
    requestStop();
    expect(await outcome(insertSceneIntoSlide(buildChart(cfg), picture))).toBe("stopped");
    expect(liveShapes(slide)).toHaveLength(0);
  });

  it("leaves a chart that is updated to a picture as it was, whichever answer it waits for", async () => {
    let stopped = 0;
    for (let nth = 1; nth <= 8; nth++) {
      resetStop();
      const { slide, ctx } = deck();
      const target = await insertSceneIntoSlide(buildChart(cfg), picture);
      const before = liveShapes(slide);
      expect(before).toHaveLength(1);
      const to = { ...cfg, title: "Another" };
      const item = { scene: buildChart(to), target: target!, opts: { ...picture, tagData: JSON.stringify(to) } };
      const sync = ctx.sync;
      let answers = 0;
      let queuedBeforeStop = false;
      ctx.sync = async (v?: unknown) => {
        const drawing = liveShapes(slide).length > before.length;
        const r = await sync(v);
        if (++answers === nth) {
          queuedBeforeStop = drawing;
          requestStop();
        }
        return r;
      };
      await outcome(updateChartsInSlides([item]));
      if (queuedBeforeStop || answers < nth) break;
      stopped++;
      const now = liveShapes(slide);
      expect(now.length === 1 && now[0] === before[0], `answer ${nth}`).toBe(true);
    }
    expect(stopped).toBeGreaterThan(2);
  });

  it("hands PowerPoint no file, and says it was a Stop and not a failure", async () => {
    const { files } = deck();
    requestStop();
    expect(await outcome(insertSlidesFromPptx("AAAA", 1))).toBe("stopped");
    expect(await outcome(chartOnItsOwnSlideAsFile(buildChart(cfg), cfg))).toBe("stopped");
    expect(files).toEqual([]);
  });

  it("hands over no file to take a slide's place", async () => {
    const { files, ctx } = deck();
    const { sync } = ctx;
    // Pressed while the slides are counted, which is after the last question the caller asks.
    ctx.sync = async (v?: unknown) => {
      const r = await sync(v);
      requestStop();
      return r;
    };
    expect(await replaceSlideWithDeck("s1", "AAAA", { shapeId: "a1" })).toBe("failed");
    expect(files).toEqual([]);
  });

  it("without a Stop the file is handed over", async () => {
    const { files } = deck();
    await outcome(chartOnItsOwnSlideAsFile(buildChart(cfg), cfg));
    expect(files).toHaveLength(1);
  });
});
