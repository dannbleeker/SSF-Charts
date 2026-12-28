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
 * itself (taken, ignored, ignored behind a listing that reads empty, and a sync that never answers). A failure BEFORE the delete is "Nothing was changed"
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
    await guard(EX.doExplode, EX.paneAtPress)();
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

const UNSURE = /did not confirm the old shapes were removed, so they may still be on the slide — check the slide\./;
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
      expect(text).toBe(
        picture ? "Exploded to native shapes — press Update chart to change them on the slide." : "Done.",
      );
      expect(oldAnchor.deleted).toBe(true);
      expect(charts.length, "only the new chart is on the slide").toBe(1);
    }, 60000);

    it(`${what}: control, a whole listing and an ignored delete says it is there`, async () => {
      const { text, oldAnchor, charts } = await redrawEndingAt({ picture, delete: "ignored" });
      expect(text).toMatch(
        picture
          ? /The old picture could not be removed — delete it by hand\./
          : /1 old shape could not be removed — delete it by hand\./,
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
      /PowerPoint did not confirm the old shapes were removed, so they may still be on the slide — check the slide\./,
    );
    expect(text).not.toMatch(/now empty|was removed and not redrawn|[Uu]ndo/);
    expect(chartTitles(sl), "the old chart is still there beside the new one").toEqual(["C0", "C0", "C1", "C2"]);
  }, 60000);
});

describe("a stall on any one sync of a redraw: before the delete, on it, or after it", () => {
  it("before the delete the old chart is untouched; on the delete's own sync it is not called removed", async () => {
    const { untouchedOf } = await import("../src/render/run-state");
    const seen: { k: number; msg: string; untouched: boolean; oldUnconfirmed: boolean }[] = [];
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
            oldUnconfirmed: false,
          });
          // A failure that ends the redraw before the delete leaves every shape of the old chart on the slide.
          expect(
            oldShapes.filter((s) => s.deleted).length,
            `stall at sync ${k}: a failed redraw deleted a shape that stood before it`,
          ).toBe(0);
        } else if (target?.oldUnconfirmed) {
          seen.push({ k, msg: "", untouched: false, oldUnconfirmed: true });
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
  }, 120000);
});
