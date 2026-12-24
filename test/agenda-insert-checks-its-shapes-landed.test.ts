// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { faults, installHost, makeSlide, type FakeShape } from "./helpers/office-host";
import { insertAgendaSlides } from "../src/render/powerpoint";
import { settleTiming } from "../src/render/draw-first";
import { buildAgendaScene } from "../src/core/agenda";

/**
 * An agenda slide is drawn ungrouped and untagged, so a draw batch the host answered and never kept (`faults.loseDrawBatches`, seen
 * on PowerPoint for the web) left slides of 0, 6, 9 and 9 shapes under "Done.". `insertAgendaSlides` now reads every new slide's
 * count (one sync for all of them) and returns the positions of the slides that hold fewer shapes than were drawn on them.
 */
beforeEach(() => {
  settleTiming.pauses = [0, 5, 5];
});

afterEach(() => {
  faults.loseDrawBatches = [];
  faults.lateDrawBatches = [];
  faults.addedSlideFurniture = false;
  settleTiming.pauses = [0, 500, 1000, 2000, 3000, 4000];
});

const chapters = ["One", "Two", "Three", "Four"];
const scenes = () => chapters.map((_, i) => buildAgendaScene(chapters, { highlight: i }));
const live = (slide: { created: FakeShape[] }) => slide.created.filter((s) => !s.deleted).length;

/** `installHost` clears the faults, so they are armed here, after it. */
async function run(arm?: () => void) {
  const slides = [makeSlide("s1")];
  installHost(slides, []);
  arm?.();
  const incomplete = await insertAgendaSlides(scenes());
  return { incomplete, counts: slides.slice(1).map(live) };
}

describe("an agenda insert checks that its shapes landed", () => {
  it("says nothing when every slide holds what was drawn on it", async () => {
    const r = await run();
    expect(r.incomplete).toEqual([]);
    expect(r.counts.every((n) => n > 0)).toBe(true);
  });

  it("names the slides a lost batch left short", async () => {
    const r = await run(() => {
      faults.loseDrawBatches = [1, 4];
    });
    const full = Math.max(...r.counts);
    const short = r.counts.map((n, i) => (n < full ? i : -1)).filter((i) => i >= 0);
    expect(short.length).toBeGreaterThan(0);
    expect(r.incomplete).toEqual(short);
  });

  it("does not count the slide's own date, footer and number placeholders as drawn shapes", async () => {
    // Each slide lands with three of them: a lost batch of three shapes or fewer used to hide behind them.
    const r = await run(() => {
      faults.addedSlideFurniture = true;
      faults.loseDrawBatches = [1];
    });
    expect(r.incomplete.length).toBeGreaterThan(0);
  });

  it("does not raise the alarm for a slide the host shows short for a moment", async () => {
    const batches = (await run()).counts.length * 2;
    for (let b = 1; b <= batches; b++) {
      const r = await run(() => {
        faults.lateDrawBatches = [{ batch: b, syncs: 1 }];
      });
      expect(r.incomplete, `batch ${b} late`).toEqual([]);
    }
  });
});

describe("the pane says so instead of Done.", () => {
  it("warns which chapters' slides are incomplete and what to do", async () => {
    const { $, bootPane, sleep } = await import("./helpers/pane-boot");
    const slides = [makeSlide("s1")];
    const ctx: any = installHost(slides, []);
    ctx.presentation.setSelectedSlides(["s1"]);
    await bootPane();
    faults.loseDrawBatches = [1, 4];
    ($("agenda-chapters") as HTMLTextAreaElement).value = "One\nTwo\nThree\nFour";
    $("agenda-chapters").dispatchEvent(new Event("input"));
    $("agenda-insert").click();
    await sleep(30);
    for (let i = 0; i < 400 && $<HTMLButtonElement>("agenda-insert").disabled; i++) await sleep(20);
    await sleep(100);
    const note = $("host-note");
    expect(note.textContent).toMatch(/agenda slides? for chapters? [\d, ]+ (is|are) missing some/);
    expect(note.textContent).toMatch(/Delete the agenda slides and insert the agenda again/);
    expect(note.className).toMatch(/status-err/);
    expect(note.textContent).not.toMatch(/^Done/);
  }, 60000);
});
