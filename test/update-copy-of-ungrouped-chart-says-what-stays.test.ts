// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { faults, hostSlideSize, installHost, makeShape, makeSlide, type FakeShape } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * A Ctrl+D copy of an UNGROUPED chart carries the original's parts list verbatim, so the list names the original's shapes and
 * none of the copy's own. An Update of the copy deletes its anchor and (rightly) none of the original's parts, so the copy's
 * own other shapes stay on the slide, on no list, and nothing counted them: a failed redraw said only "The chart was removed
 * and not redrawn", and a good one said nothing. What can be said without a number is that some may still be there.
 */

vi.mock("../src/taskpane/chart-picture", async (orig) => ({
  ...((await orig()) as object),
  rasterizeScene: async () =>
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==",
}));

afterEach(() => {
  vi.resetModules();
  vi.unstubAllGlobals();
  faults.refuseShapeIdLoads = 0;
  faults.refuseGroups = 0;
  faults.refuseShapeAdds = false;
});

const MAY_STAY = /some may still be on the slide — check the slide/;
const live = (slide: { created: FakeShape[] }) => slide.created.filter((s) => !s.deleted).length;

/** An ungrouped chart on a slide, and (when `copy`) its Ctrl+D copy: every shape copied with new ids and the tags verbatim. */
async function ungroupedChart(copy: boolean) {
  const slides = [makeSlide("s1")];
  installHost(slides, [], slides[0]);
  hostSlideSize.cx = 12192000;
  hostSlideSize.cy = 6858000;
  await bootPane();
  const R = await import("../src/render/powerpoint");
  R._resetSlideSizeCache();
  const cfg = JSON.parse(JSON.stringify(sampleConfig("clustered")));
  cfg.title = "A";
  faults.refuseGroups = 100000;
  await R.insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), slideId: "s1", left: 30, top: 30 });
  faults.refuseGroups = 0;
  const created = slides[0].created as FakeShape[];
  const original = created.filter((s) => !s.deleted);
  if (copy)
    for (const s of original) {
      const c = makeShape(s.type, s.geo, { left: s.left + 40, top: s.top + 40, width: s.width, height: s.box.height });
      c.name = s.name;
      c.text = s.text;
      for (const [k, v] of s.tagStore) c.tagStore.set(k, v);
      created.push(c as never);
    }
  const charts = (await R.listChartsInDeck()).charts;
  const target = (copy ? (charts.find((c) => c.target.left > 60) ?? charts[charts.length - 1]) : charts[0]).target;
  const found = charts.find((c) => c.target.shapeId === target.shapeId)!;
  const next = JSON.parse(found.configJson);
  next.title = "A2";
  next.width = 400;
  return { slide: slides[0], target, next, ownShapes: original.length };
}

async function update(copy: boolean, fail: boolean) {
  const { slide, target, next, ownShapes } = await ungroupedChart(copy);
  const { updateChartOnSlide } = await import("../src/taskpane/update-chart");
  if (fail) {
    faults.refuseShapeIdLoads = 3;
    faults.refuseGroups = 100000;
    faults.refuseShapeAdds = true;
  }
  let err: unknown;
  const before = live(slide);
  const { holdTarget } = await import("../src/taskpane/edit-target");
  holdTarget(target);
  await updateChartOnSlide(next, target, { width: 480, height: 300 }).catch((e: unknown) => (err = e));
  faults.refuseShapeIdLoads = 0;
  faults.refuseGroups = 0;
  faults.refuseShapeAdds = false;
  await sleep(50);
  return {
    slide,
    before,
    ownShapes,
    err: err ? String((err as Error).message) : undefined,
    note: $("host-note").textContent ?? "",
  };
}

describe("an Update of a Ctrl+D copy of an ungrouped chart says its own shapes may stay", () => {
  it("a failed redraw leaves the copy whole and says only the failed draw's shapes may remain", async () => {
    const r = await update(true, true);
    // CHANGED (draw first, delete after): the copy is no longer deleted before its redraw, so a failed redraw leaves it, its own shapes
    // included, exactly where it was and says so; what may remain is the failed draw's own shapes, said with a number. The failure does
    // not throw: it ends in the note, with the old chart whole and the host's own words left out.
    expect(r.err, "the update ends in a note, not a throw").toBeUndefined();
    expect(r.note, "precondition: the update failed").toMatch(/\. The chart on the slide is as it was\./);
    expect(live(r.slide), "the original and the copy, every shape of both, and none of the refused draw").toBe(
      2 * r.ownShapes,
    );
    expect(live(r.slide), "nothing of the old chart was deleted").toBeGreaterThanOrEqual(r.before);
    expect(r.note).not.toMatch(/was removed and not redrawn/);
    expect(r.note).toMatch(/^Up to \d+ shapes from the failed draw may remain on the slide/);
    expect(r.note).not.toContain("InvalidParam");
  }, 60000);

  it("a redraw that landed says it too, because the copy's own shapes stay beside the new chart", async () => {
    const r = await update(true, false);
    expect(r.err, "precondition: the update landed").toBeUndefined();
    expect(live(r.slide) - 2 * r.ownShapes, "precondition: the copy's old shapes stay").toBeGreaterThan(5);
    expect(r.note).toMatch(MAY_STAY);
  }, 60000);

  it("CONTROL: the original, whose list is its own, says nothing of the kind, failed or landed", async () => {
    const failed = await update(false, true);
    expect(failed.note, "precondition: the update failed").toMatch(/The chart on the slide is as it was/);
    expect(failed.note).not.toMatch(MAY_STAY);
    expect(live(failed.slide), "nothing of the old chart was deleted").toBeGreaterThanOrEqual(failed.before);
    const landed = await update(false, false);
    expect(landed.note).not.toMatch(MAY_STAY);
  }, 60000);
});
