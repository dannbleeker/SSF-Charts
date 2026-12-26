// @vitest-environment jsdom
/**
 * Same scale redraws one chart at a time. A chart whose redraw stalls is named in "PowerPoint would not redraw ...", and its
 * throw left it out of the targets, so the same chart was counted again as "1 more was never reached" over charts that WERE
 * rescaled. Only a chart nobody named (the host dropped it silently) is "never reached".
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { markUntouched } from "../src/render/run-state";
import { hostSlideSize, installHost, makeSlide } from "./helpers/office-host";
import type { FakeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

const hold = vi.hoisted(() => ({ decline: "", stopAt: 0, refuseAll: false }));

vi.mock("../src/render/powerpoint", async (importOriginal) => {
  const real = await importOriginal<typeof import("../src/render/powerpoint")>();
  return {
    ...real,
    // The host dropping a chart without a word: the target names a shape the slide does not answer for.
    updateChartsInSlides: (items: { scene: { title?: string }; target: object }[], onFailed?: unknown) => {
      if (hold.refuseAll) {
        // What the renderer does with a chart the host refuses: names it, then throws.
        const err = markUntouched(new Error("refused"), { slideId: "s1", mayRemain: 0 });
        (onFailed as (item: unknown, e: unknown) => void)(items[0], err);
        return Promise.reject(err);
      }
      return (real.updateChartsInSlides as (...a: unknown[]) => unknown)(
        items.map((it) =>
          hold.decline && it.scene.title === hold.decline
            ? { ...it, target: { ...it.target, shapeId: "no-such-shape" } }
            : it,
        ),
        onFailed,
      );
    },
  };
});

afterEach(() => {
  vi.unstubAllGlobals();
  hold.decline = "";
  hold.stopAt = 0;
  hold.refuseAll = false;
});

/** Three charts, one per slide, the first slide refusing the first shape the redraw draws; the note Same scale ends on. */
async function deckWhereTheFirstChartStalls(): Promise<string> {
  const slides: FakeSlide[] = [makeSlide("s1"), makeSlide("s2"), makeSlide("s3")];
  installHost(slides);
  hostSlideSize.cx = 12192000;
  hostSlideSize.cy = 6858000;
  const R = await import("../src/render/powerpoint");
  R._resetSlideSizeCache();
  for (const [i, scale] of (hold.stopAt ? [1, 300, 2000] : [1, 5, 10]).entries()) {
    const values = [1, 2, 3, 1, 2, 3, 1, 2].map((v) => v * scale);
    const cfg = {
      kind: "stacked",
      title: `C${i}`,
      width: 280,
      height: 260,
      data: { categories: values.map((_, k) => `K${k}`), series: [{ name: "S", values }] },
    };
    await R.insertSceneIntoSlide(buildChart(cfg as never), { tagData: JSON.stringify(cfg), slideId: `s${i + 1}` });
  }
  await bootPane();
  const created = slides[0].created;
  let pushes = 0;
  const realPush = created.push.bind(created) as (...a: unknown[]) => number;
  (created as unknown as { push: (...a: unknown[]) => number }).push = (...a) => {
    if (++pushes === 1) throw new Error("GeneralException: the host refused a queued command");
    return realPush(...a);
  };
  if (hold.stopAt) {
    const second = slides[1].created;
    const push = second.push.bind(second) as (...a: unknown[]) => number;
    let n = 0;
    (second as unknown as { push: (...a: unknown[]) => number }).push = (...a) => {
      if (++n === hold.stopAt) R.requestStop();
      return push(...a);
    };
  }
  $("same-scale").click();
  for (let i = 0; i < 400; i++) {
    await sleep(20);
    if (i > 3 && !$("host-note").className.includes("busy") && !($("insert") as HTMLButtonElement).disabled) break;
  }
  await sleep(50);
  return $("host-note").textContent ?? "";
}

describe("Same scale when one chart stalls and the others are rescaled", () => {
  it("does not count the stalled chart a second time as never reached", async () => {
    const note = await deckWhereTheFirstChartStalls();
    expect(note, "set-up: the first chart did not stall").toMatch(/PowerPoint would not redraw 1 chart — C0\./);
    expect(note).not.toMatch(/never reached/);
  }, 60000);

  it("still counts a chart the host dropped silently, next to the stalled one", async () => {
    hold.decline = "C2";
    const note = await deckWhereTheFirstChartStalls();
    expect(note, "set-up: the first chart did not stall").toMatch(/PowerPoint would not redraw 1 chart — C0\./);
    expect(note).toMatch(/1 more was never reached/);
  }, 60000);

  it("names every chart when all of them were refused, not the first one's error alone", async () => {
    hold.refuseAll = true;
    const note = await deckWhereTheFirstChartStalls();
    expect(note).toMatch(
      /PowerPoint would not redraw 3 charts — C0, C1, C2\. They were not rescaled and are unchanged\./,
    );
  }, 60000);

  it("says the Stop too when the next chart is stopped before any chart was rescaled", async () => {
    hold.stopAt = 2;
    const note = await deckWhereTheFirstChartStalls();
    expect(note).toMatch(/PowerPoint would not redraw 1 chart — C0\./);
    expect(note).toMatch(/Stopped/);
  }, 60000);
});
