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
 *
 * A redraw now draws the new chart first and deletes the old one LAST, in a sync of its own, so the new chart is whole on the slide
 * when the delete is asked and nothing after the delete can fail the redraw. The three facts are therefore the ENDING of a redraw that
 * landed (the host took the delete, ignored it, or could not be asked), said beside the new chart: they are run here through the delete
 * itself (taken, ignored, ignored behind a listing that reads empty, and a sync that never answers), and the words that name a failed
 * redraw's wreckage are still pinned by `chartGoneSentence` below. A failure BEFORE the delete is "Nothing was changed"
 * (`stop-note-says-what-the-sweep-left`, `failed-redraw-says-old-shapes-left`).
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
 * Update (a grouped chart) or Explode (a picture chart) through the pane's own guard, the new chart drawn whole and the delete of the
 * old one then taken (`taken`), ignored (`ignored`), ignored behind a listing that reads empty (`unreadable`), or never answered
 * (`silent`: the sync that carries it settles late, and the host rolls it back).
 */
async function redrawEndingAt(o: { picture: boolean; delete: "taken" | "ignored" | "unreadable" | "silent" }) {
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
  faults.refuseShapeDelete = o.delete === "ignored" || o.delete === "unreadable";
  faults.slideReadsEmpty = o.delete === "unreadable" ? "now" : null;
  if (o.delete === "silent") {
    (await import("../src/render/host-timing"))._setBatchTimeoutForTest(15);
    faults.rollsBackOnStall = true;
    faults.stallNextDelete = true;
  }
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
  const text = $("host-note").textContent ?? "";
  await sleep(120);
  faults.rollsBackOnStall = false;
  faults.stallNextDelete = false;
  // The charts on the slide by their settings: the old one is "A", the redraw's is "B" (an Explode keeps the title, and writes shapes).
  const live = sl.created.filter((x) => !x.deleted);
  const charts = live
    .filter((x) => x.tagStore.get("POWERCHART_CONFIG"))
    .map((x) => JSON.parse(x.tagStore.get("POWERCHART_CONFIG")!) as { title: string; render?: string });
  return { text, oldAnchor, charts };
}

const UNSURE =
  /did not confirm the old chart was removed, so it may still be on the slide under the new one — check the slide\./;
/** What an Explode says: what it replaced is a picture. */
const UNSURE_PICTURE =
  /did not confirm the old picture was removed, so it may still be on the slide under the new shapes — check the slide\./;

describe("a redraw whose delete of the old chart cannot be believed, through the pane", () => {
  for (const [what, picture] of [
    ["Update of a grouped chart", false],
    ["Explode of a picture chart", true],
  ] as const) {
    for (const how of ["unreadable", "silent"] as const)
      it(`${what}, delete ${how}: not confirmed is not "removed"`, async () => {
        const { text, oldAnchor, charts } = await redrawEndingAt({ picture, delete: how });
        expect(text).toMatch(picture ? UNSURE_PICTURE : UNSURE);
        expect(text, "no claim that it was removed").not.toMatch(/was removed and not redrawn|Undo/);
        expect(text, "no claim that it is still there").not.toMatch(
          /could not be removed \(|did not remove the old one/,
        );
        expect(text, "no claim that nothing was changed: the new chart IS on the slide").not.toMatch(
          /Nothing was changed/,
        );
        expect(oldAnchor.deleted, "the old chart is on the slide (the host took no delete)").toBeFalsy();
        expect(charts.length, "and the new chart is beside it").toBe(2);
      }, 60000);

    it(`${what}: control, a whole listing and a delete taken says nothing of the old chart`, async () => {
      const { text, oldAnchor, charts } = await redrawEndingAt({ picture, delete: "taken" });
      expect(text).toBe(picture ? "Exploded to native shapes — edits now update them in place." : "Done.");
      expect(oldAnchor.deleted).toBe(true);
      expect(charts.length, "only the new chart is on the slide").toBe(1);
    }, 60000);

    it(`${what}: control, a whole listing and an ignored delete says it is there`, async () => {
      const { text, oldAnchor, charts } = await redrawEndingAt({ picture, delete: "ignored" });
      expect(text).toMatch(
        picture
          ? /The old picture could not be removed — delete it by hand\./
          : /Redrawn, but the old chart could not be removed \(1 shape\) — delete it by hand\./,
      );
      expect(oldAnchor.deleted).toBeFalsy();
      expect(text).not.toMatch(picture ? UNSURE_PICTURE : UNSURE);
      expect(charts.length).toBe(2);
    }, 60000);
  }
});

const NOT_CONFIRMED =
  /did not confirm each old chart was removed, so they may still be on the slide — check the slides/;

/** The charts on the slide, by title. */
const chartTitles = (sl: { created: { deleted?: boolean; tagStore?: Map<string, string> }[] }) =>
  sl.created
    .filter((x) => !x.deleted && x.tagStore?.get("POWERCHART_CONFIG"))
    .map((x) => (JSON.parse(x.tagStore!.get("POWERCHART_CONFIG")!) as { title: string }).title)
    .sort();

describe("Same Scale, a redraw that fails, the pane's note, through the DOM", () => {
  it("a chart whose draw fails is left as it was: 'unchanged', never 'empty', and no Undo", async () => {
    const sl = await threeCharts();
    failDrawing(sl.created, 1, 1);
    const text = await runSameScale();
    expect(text).toMatch(
      /^Same scale: PowerPoint would not redraw 1 chart — C\d\. It was not rescaled and is unchanged\./,
    );
    expect(text).not.toMatch(NOT_CONFIRMED);
    expect(text).not.toMatch(/now empty|[Uu]ndo/);
    expect(chartTitles(sl), "all three charts are on the slide").toEqual(["C0", "C1", "C2"]);
  }, 60000);

  it("control, a host that ignores deletes: still 'unchanged', and the three charts stand", async () => {
    const sl = await threeCharts();
    faults.refuseShapeDelete = true;
    failDrawing(sl.created, 1, 1);
    const text = await runSameScale();
    expect(text).toMatch(
      /^Same scale: PowerPoint would not redraw 1 chart — C\d\. It was not rescaled and is unchanged\./,
    );
    expect(text).not.toMatch(NOT_CONFIRMED);
    expect(text).not.toMatch(/are now empty/);
    expect(chartTitles(sl)).toEqual(["C0", "C1", "C2"]);
  }, 60000);

  it("a delete that never answers is said, for the chart it was asked of, and the old chart is not called removed", async () => {
    const sl = await threeCharts();
    (await import("../src/render/host-timing"))._setBatchTimeoutForTest(15);
    faults.rollsBackOnStall = true;
    faults.stallNextDelete = true;
    // A sync that settles late no longer replaces the run's note (it is traced), so the last note is the run's.
    const notes: string[] = [];
    const watch = setInterval(() => {
      const now = $("host-note").textContent ?? "";
      if (notes[notes.length - 1] !== now) notes.push(now);
    }, 5);
    await runSameScale();
    await sleep(300);
    clearInterval(watch);
    faults.rollsBackOnStall = false;
    const text = notes.pop() ?? "";
    expect(text).toMatch(/^Same scale applied to 3 charts/);
    expect(text).toMatch(
      /PowerPoint did not confirm the old chart was removed, so it may still be on the slide under the new one — check the slide\./,
    );
    expect(text).not.toMatch(/now empty|was removed and not redrawn|[Uu]ndo/);
    expect(chartTitles(sl), "the old chart is still there beside the new one").toEqual(["C0", "C0", "C1", "C2"]);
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
      "1 chart is now empty; undo (Ctrl+Z) restores it.",
      "2 charts were not redrawn, and PowerPoint did not confirm each old chart was removed, so they may still be on the slide — check the slides. Where one was removed, Undo (Ctrl+Z) restores it.",
    ]);
  });
});

describe("a stall on any one sync of a redraw: before the delete, on it, or after it", () => {
  it("before the delete the old chart is untouched; on the delete's own sync it is not called removed; no stall is wreckage", async () => {
    const { untouchedOf, wreckageOf } = await import("../src/render/run-state");
    const seen: { k: number; msg: string; untouched: boolean; wreck: boolean; oldUnconfirmed: boolean }[] = [];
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
        const oldShapes = slides[0].created.filter((s) => !s.deleted);
        let target: { oldUnconfirmed?: boolean } | null | undefined;
        const err = await R.updateChartInSlide(buildChart(next), t0, { tagData: JSON.stringify(next) }).then(
          (t) => {
            target = t;
            return undefined;
          },
          (e: unknown) => e,
        );
        await sleep(120);
        _setBatchTimeoutForTest(45_000);
        stallSyncOn.clear();
        if (err !== undefined) {
          seen.push({
            k,
            msg: String((err as Error).message),
            untouched: !!untouchedOf(err),
            wreck: !!wreckageOf(err),
            oldUnconfirmed: false,
          });
          // A failure that ends the redraw before the delete leaves every shape of the old chart on the slide.
          expect(
            oldShapes.filter((s) => s.deleted).length,
            `stall at sync ${k}: a failed redraw deleted a shape that stood before it`,
          ).toBe(0);
        } else if (target?.oldUnconfirmed) {
          seen.push({ k, msg: "", untouched: false, wreck: false, oldUnconfirmed: true });
        }
      }
    } finally {
      stallSyncOn.clear();
    }
    const onDelete = seen.filter((x) => x.oldUnconfirmed);
    expect(
      onDelete.length,
      "a stall landed on the delete's own sync, and the answer says it may not have gone",
    ).toBeGreaterThan(0);
    const failed = seen.filter((x) => !x.oldUnconfirmed);
    expect(failed.length, "stalls before the delete fail the redraw").toBeGreaterThan(0);
    expect(
      failed.filter((x) => !x.untouched && !/resolving the charts/.test(x.msg)),
      "every failure says the old chart was left alone (one before the redraw began, in the resolve, touched nothing and carries no mark)",
    ).toEqual([]);
    expect(
      seen.filter((x) => x.wreck),
      "the delete is the last thing done to the slide, so no stall is wreckage: the sentence is never worded from it",
    ).toEqual([]);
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
