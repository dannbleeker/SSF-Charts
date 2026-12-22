// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { faults, hostSlideSize, installHost, makeSlide, stallSyncOn, trips } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * A redraw that fails after its delete says what happened to the OLD chart, and there are three facts, never to share a
 * sentence: the listing read behind the delete showed its shapes gone (removed: Undo restores it), showed them still
 * there (the host ignored the delete), or could not say (short or empty: the old chart may still be on the slide).
 * The third used to print as the first, "The chart was removed and not redrawn".
 */
afterEach(async () => {
  (await import("../src/render/host-timing"))._setBatchTimeoutForTest(45_000);
  stallSyncOn.clear();
  vi.unstubAllGlobals();
  faults.refuseShapeDelete = false;
  faults.slideReadsEmpty = null;
  faults.groupHidesChildren = false;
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

const PNG = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";

/**
 * Update (a grouped chart) or Explode (a picture chart) through the pane's own guard, with the redraw's third shape
 * refused (a stall) or answered by a Stop, the host ignoring the delete or taking it, and its listing whole or empty.
 */
async function failedRedraw(o: { picture: boolean; how: "stop" | "stall"; ignored: boolean; emptyListing: boolean }) {
  const slides = [makeSlide("s1")];
  const ctx = installHost(slides, [], slides[0]) as { presentation: { setSelectedSlides(ids: string[]): void } };
  faults.groupHidesChildren = true;
  hostSlideSize.cx = 12192000;
  hostSlideSize.cy = 6858000;
  await bootPane();
  const R = await import("../src/render/powerpoint");
  R._resetSlideSizeCache();
  const cfg = JSON.parse(JSON.stringify(sampleConfig("heatmap")));
  cfg.title = "A";
  if (o.picture) cfg.render = "image";
  const target = (await R.insertSceneIntoSlide(buildChart(cfg), {
    tagData: JSON.stringify(cfg),
    slideId: "s1",
    left: 20,
    top: 20,
    ...(o.picture ? { pictureBase64: PNG } : {}),
  })) as { shapeId: string };
  const sl = slides[0];
  const { createGuard } = await import("../src/taskpane/action-guard");
  const guard = createGuard(document.createElement("button"));
  const oldAnchor = sl.created.find((s) => s.id === target.shapeId)!;
  faults.refuseShapeDelete = o.ignored;
  faults.slideReadsEmpty = o.emptyListing ? "now" : null;
  let pushes = 0;
  const realPush = sl.created.push.bind(sl.created);
  (sl.created as unknown as { push: (...a: unknown[]) => number }).push = (...a) => {
    if (++pushes === 3) {
      if (o.how === "stop") R.requestStop();
      else throw new Error("GeneralException: the host refused a queued command");
    }
    return realPush(...(a as never[]));
  };
  if (o.picture) {
    const EX = await import("../src/taskpane/explode");
    ctx.presentation.setSelectedSlides(["s1"]);
    (sl as unknown as { setSelectedShapes(ids: string[]): void }).setSelectedShapes([target.shapeId]);
    await guard(() => EX.doExplode())();
  } else {
    const UP = await import("../src/taskpane/update-chart");
    const next = JSON.parse(JSON.stringify(cfg));
    next.title = "B";
    next.width = (cfg.width ?? 480) - 20;
    await guard(() => UP.updateChartOnSlide(next, target as never, { width: next.width, height: 300 }))();
  }
  await sleep(30);
  return { text: $("host-note").textContent ?? "", oldAnchor };
}

const UNSURE = /did not confirm the old chart was removed, so it may still be on the slide — check the slide/;

describe("a failed redraw behind a listing that cannot be believed, through the pane", () => {
  for (const [what, picture] of [
    ["Update of a grouped chart", false],
    ["Explode of a picture chart", true],
  ] as const)
    for (const how of picture ? (["stop", "stall"] as const) : (["stop"] as const))
      // An Update that stalls climbs the ladder (slide swap, picture) and the slide swap REPLACES the slide, old chart and all,
      // so its own note is true; the ladder's picture rung carries the fact (see the next describe). Explode has no ladder.
      it(`${what}, ${how}: not confirmed is not "removed"`, async () => {
        const { text } = await failedRedraw({ picture, how, ignored: true, emptyListing: true });
        expect(text).toMatch(UNSURE);
        expect(text, "no claim that it was removed").not.toMatch(/was removed and not redrawn/);
        expect(text, "no claim that it is still there").not.toMatch(/did not remove the old one/);
        expect(text, "Undo is offered for what MAY have gone").toMatch(
          /If it was removed, Undo \(Ctrl\+Z\) restores it\./,
        );
        if (how === "stop") expect(text).toMatch(/^Stopped — /);
      }, 60000);

  for (const [what, picture] of [
    ["Update of a grouped chart", false],
    ["Explode of a picture chart", true],
  ] as const) {
    it(`${what}: control, a whole listing and a delete taken still says removed`, async () => {
      const { text } = await failedRedraw({ picture, how: "stop", ignored: false, emptyListing: false });
      expect(text).toBe("Stopped — the chart was removed and not redrawn. Undo (Ctrl+Z) restores it.");
    }, 60000);
    it(`${what}: control, a whole listing and an ignored delete still says it is there`, async () => {
      const { text, oldAnchor } = await failedRedraw({ picture, how: "stop", ignored: true, emptyListing: false });
      expect(oldAnchor.deleted).toBeFalsy();
      expect(text).toMatch(/did not remove the old one: it is still on the slide/);
      expect(text).not.toMatch(UNSURE);
    }, 60000);
  }
});

const NOT_CONFIRMED =
  /did not confirm each old chart was removed, so they may still be on the slide — check the slides/;

describe("Same Scale, a redraw that fails, the pane's note, through the DOM", () => {
  it("control, confirmed removed: still 'empty', Undo restores them", async () => {
    const sl = await threeCharts();
    failDrawing(sl.created, 1, 1);
    const text = await runSameScale();
    expect(text).toMatch(/1 chart\(s\) are now empty; undo \(Ctrl\+Z\) restores them/);
    expect(text).not.toMatch(NOT_CONFIRMED);
  }, 60000);

  it("control, confirmed not removed: still 'unchanged'", async () => {
    const sl = await threeCharts();
    faults.refuseShapeDelete = true;
    failDrawing(sl.created, 1, 1);
    const text = await runSameScale();
    expect(text).toMatch(/1 chart\(s\) were not redrawn and are unchanged/);
    expect(text).not.toMatch(NOT_CONFIRMED);
    expect(text).not.toMatch(/are now empty/);
  }, 60000);
});

describe("chartGoneSentence names the three states apart", () => {
  const w = (more: object) => ({ slideId: "s1", strayIds: [], ...more }) as never;
  it("removed, not removed (all, part), not confirmed; stopped and not", async () => {
    const { chartGoneSentence } = await import("../src/taskpane/failed-draw");
    expect(chartGoneSentence(w({}), false)).toBe("The chart was removed and not redrawn. Undo (Ctrl+Z) restores it.");
    expect(chartGoneSentence(w({}), true)).toBe(
      "Stopped — the chart was removed and not redrawn. Undo (Ctrl+Z) restores it.",
    );
    expect(chartGoneSentence(w({ oldNotRemoved: 3, oldNoneRemoved: true }), false)).toBe(
      "The chart was not redrawn, and PowerPoint did not remove the old one: it is still on the slide.",
    );
    expect(chartGoneSentence(w({ oldNotRemoved: 2 }), false)).toMatch(/removed only part of the old chart: 2 of/);
    const unsure = chartGoneSentence(w({ oldUnconfirmed: true }), false);
    expect(unsure).toBe(
      "The chart was not redrawn, and PowerPoint did not confirm the old chart was removed, so it may still be on the slide — check the slide. If it was removed, Undo (Ctrl+Z) restores it.",
    );
    expect(unsure).not.toMatch(/was removed and not redrawn/);
    expect(chartGoneSentence(w({ oldUnconfirmed: true }), true)).toMatch(
      /^Stopped — the chart was not redrawn, and PowerPoint did not confirm/,
    );
  });
  it("failedChartsSentences keeps the unconfirmed ones out of 'empty'", async () => {
    const { failedChartsSentences } = await import("../src/taskpane/failed-draw");
    expect(failedChartsSentences([w({}), w({ oldUnconfirmed: true }), w({ oldUnconfirmed: true })])).toEqual([
      "1 chart(s) are now empty; undo (Ctrl+Z) restores them.",
      "2 chart(s) were not redrawn, and PowerPoint did not confirm each old chart was removed, so they may still be on the slide — check the slides. Where one was removed, Undo (Ctrl+Z) restores it.",
    ]);
  });
});

describe("a delete whose own sync timed out, and what a sweep may take", () => {
  it("never reaches the sentence: no wreckage is attached, and what a wreckage names is only what the redraw drew", async () => {
    const { wreckageOf } = await import("../src/render/run-state");
    const seen: { k: number; msg: string; wreck: boolean; stray: number; unsure: boolean }[] = [];
    try {
      for (let k = 1; k <= 30; k++) {
        const slides = [makeSlide("s1")];
        installHost(slides, [], slides[0]);
        hostSlideSize.cx = 12192000;
        hostSlideSize.cy = 6858000;
        // Both from the registry as it stands now: an earlier test in this file reset it.
        const { _setBatchTimeoutForTest } = await import("../src/render/host-timing");
        const R = await import("../src/render/powerpoint");
        R._resetSlideSizeCache();
        const cfg = JSON.parse(JSON.stringify(sampleConfig("heatmap")));
        cfg.title = "A";
        const next = JSON.parse(JSON.stringify(cfg));
        next.title = "B";
        next.width = (cfg.width ?? 480) - 20;
        const t0 = (await R.insertSceneIntoSlide(buildChart(cfg), {
          tagData: JSON.stringify(cfg),
          slideId: "s1",
          left: 20,
          top: 20,
        })) as never;
        // Sync k of the update times out (it lands late, as a slow host's does).
        _setBatchTimeoutForTest(15);
        stallSyncOn.add(trips.syncs + k);
        const before = slides[0].created.filter((s) => !s.deleted).length;
        const err = await R.updateChartInSlide(buildChart(next), t0, { tagData: JSON.stringify(next) }).then(
          () => undefined,
          (e: unknown) => e,
        );
        await sleep(120);
        _setBatchTimeoutForTest(45_000);
        stallSyncOn.clear();
        if (err === undefined) continue;
        const w = wreckageOf(err);
        seen.push({
          k,
          msg: String((err as Error).message),
          wreck: !!w,
          stray: w?.strayIds.length ?? 0,
          unsure: !!w?.oldUnconfirmed,
        });
        // A sweep takes strayIds and nothing else: every one is a shape the failed redraw drew, never one that stood before.
        if (w) {
          const old = new Set(slides[0].created.slice(0, before).map((s) => s.id));
          expect(
            w.strayIds.some((id) => old.has(id)),
            `stall at sync ${k}: the sweep would take a shape that stood before the redraw`,
          ).toBe(false);
        }
      }
    } finally {
      stallSyncOn.clear();
    }
    const atDelete = seen.filter((x) => /deleting the chart being replaced/.test(x.msg));
    expect(atDelete.length, "a stall landed on the delete's own sync").toBeGreaterThan(0);
    expect(
      atDelete.filter((x) => x.wreck),
      "the delete's own timeout is not wreckage: the sentence is never worded from it",
    ).toEqual([]);
    const after = seen.filter((x) => x.wreck);
    expect(after.length, "stalls after the delete carry wreckage").toBeGreaterThan(0);
  }, 120000);
});

describe("every wreckage the redraw can produce, through the Stop note and the thrown error", () => {
  it("says one thing about the old chart, never two that contradict, never the same sentence twice", async () => {
    const { wreck, wreckageOf } = await import("../src/render/run-state");
    const { stopNote } = await import("../src/taskpane/write-turn");
    const { sayChartRemoved } = await import("../src/taskpane/failed-draw");
    const target = { slideId: "s1", shapeId: "a1", left: 10, top: 10 };
    let n = 0;
    for (const still of [0, 2, 5])
      for (const unconfirmed of [false, true])
        for (const unlisted of [undefined, 3, "unknown"] as const) {
          n++;
          const make = () =>
            wreck(
              new Error("boom"),
              true,
              target,
              { left: 10, top: 10 },
              [],
              undefined,
              unlisted,
              { still, of: 5 },
              unconfirmed,
            );
          const w = wreckageOf(make())!;
          const stopped = stopNote(make());
          const err = new Error("boom");
          const wrecked = wreck(
            err,
            true,
            target,
            { left: 10, top: 10 },
            [],
            undefined,
            unlisted,
            { still, of: 5 },
            unconfirmed,
          );
          sayChartRemoved(wrecked, wreckageOf(wrecked));
          const thrown = err.message;
          for (const said of [stopped, thrown]) {
            const label = JSON.stringify({ still, unconfirmed, unlisted, said });
            const lead = [
              /was removed and not redrawn/.test(said),
              /did not remove the old one|removed only part of the old chart/.test(said),
              /did not confirm the old chart was removed/.test(said),
              // The listing named some of the old shapes and is not proven whole: a minimum, said once, in its own words.
              /At least (1 shape of the old chart is|\d+ shapes of the old chart are) still on the slide/.test(said),
            ].filter(Boolean).length;
            expect(lead, `one statement about the old chart: ${label}`).toBe(1);
            const sentences = said.split(/(?<=\.) /);
            expect(new Set(sentences).size, `no sentence twice: ${label}`).toBe(sentences.length);
            if (unconfirmed)
              expect(said, label).not.toMatch(
                /(?<!If it was removed, )(?<!If any of it was removed, )Undo \(Ctrl\+Z\) restores it/,
              );
          }
          // Not confirmed carries no count that assumes the delete worked.
          if (unconfirmed) {
            expect(w.oldUnconfirmed).toBe(true);
            expect(w.leftBehind, "no count that assumes the delete worked").toBeUndefined();
            expect(w.leftBehindUnknown).toBeUndefined();
          } else expect(w.oldUnconfirmed).toBeUndefined();
        }
    expect(n).toBe(18);
  });
});
