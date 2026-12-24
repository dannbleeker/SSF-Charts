// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { faults, hostSlideSize, installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * Same Scale deletes each chart's old shapes and redraws them. A host that IGNORES `delete()` throws nothing, so when
 * the redraw then fails (a stalled sync, not a Stop) the old chart is still on the slide, and the note that said the
 * charts "are now empty; undo restores them" sent the user to Undo for a chart that was there. The slide's listing, read
 * behind the delete, says what went: the note says "empty" only of a chart whose old shapes all went.
 */
afterEach(() => {
  vi.unstubAllGlobals();
  faults.refuseShapeDelete = false;
});

async function threeCharts() {
  const slides = [makeSlide("s1")];
  installHost(slides);
  hostSlideSize.cx = 12192000;
  hostSlideSize.cy = 6858000;
  const R = await import("../src/render/powerpoint");
  R._resetSlideSizeCache();
  for (const [i, scale] of [1, 5, 10].entries()) {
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
  await bootPane();
  return slides[0];
}

/** Make the host refuse the shapes the redraw draws, from the `from`-th one on until the `to`-th. */
function failDrawing(created: unknown[], from: number, to: number) {
  let pushes = 0;
  const realPush = created.push.bind(created);
  (created as unknown as { push: (...a: unknown[]) => number }).push = (...a) => {
    pushes++;
    if (pushes >= from && pushes <= to) throw new Error("GeneralException: the host refused a queued command");
    return realPush(...a);
  };
}

async function runSameScale() {
  $("same-scale").click();
  for (let i = 0; i < 400; i++) {
    await sleep(20);
    if (i > 3 && !$("host-note").className.includes("busy") && !($("insert") as HTMLButtonElement).disabled) break;
  }
  await sleep(50);
  return $("host-note").textContent ?? "";
}

describe("Same Scale when a redraw fails after the host ignored the delete", () => {
  it("says the old chart is still on the slide when its redraw fails", async () => {
    const sl = await threeCharts();
    faults.refuseShapeDelete = true;
    failDrawing(sl.created, 1, 1);
    const text = await runSameScale();
    expect(text).toMatch(/PowerPoint would not redraw 1 chart — C0\./);
    // CHANGED (draw first, delete after): the new chart is drawn BEFORE the old shapes are deleted, so a refused draw never reaches the
    // delete; the chart is unchanged whether or not the host takes deletes, and the note names it.
    expect(text, "the old chart is still there").toMatch(/It was not rescaled and is unchanged\./);
    // SAID ONCE: the chart is named in the first sentence and is not named again.
    expect(text.split("C0").length - 1, "the same chart was named twice").toBe(1);
    expect(text).not.toMatch(/are now empty/);
  }, 60000);

  it("says the same when the host takes deletes: nothing was deleted, so nothing is empty", async () => {
    const sl = await threeCharts();
    failDrawing(sl.created, 1, 1);
    const text = await runSameScale();
    expect(text).toMatch(/PowerPoint would not redraw 1 chart — C0\./);
    // CHANGED: this used to say "are now empty; undo restores them" because the old shapes had been deleted before the draw failed.
    expect(text).toMatch(/It was not rescaled and is unchanged\./);
    expect(text.split("C0").length - 1, "the same chart was named twice").toBe(1);
    expect(text).not.toMatch(/are now empty/);
  }, 60000);
});

describe("failedChartsSentences", () => {
  it("counts each kind of failure on its own when the charts failed differently", async () => {
    const { failedChartsSentences } = await import("../src/taskpane/failed-draw");
    const w = (more: object) => ({ slideId: "s1", strayIds: [], ...more }) as never;
    const said = failedChartsSentences([
      w({}),
      w({ oldNoneRemoved: true, oldNotRemoved: 4 }),
      w({ oldNoneRemoved: true, oldNotRemoved: 2 }),
      w({ oldNotRemoved: 3 }),
      w({ oldNotRemoved: 1 }),
      undefined,
    ]);
    expect(said).toEqual([
      "2 charts are now empty; undo (Ctrl+Z) restores them.",
      "2 charts were not redrawn and are unchanged: PowerPoint did not remove the old shapes, so they are still on the slide.",
      "2 charts were not redrawn and PowerPoint removed only part of each old chart: 4 shapes in all are still on the slide — delete them by hand. Undo (Ctrl+Z) restores the part that was removed.",
    ]);
  });
});
