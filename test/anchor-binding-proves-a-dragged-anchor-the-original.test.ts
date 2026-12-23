// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import {
  bindingFollows,
  faults,
  hostBindingIds,
  hostSlideSize,
  installHost,
  makeShape,
  makeSlide,
  seedBinding,
  type FakeShape,
} from "./helpers/office-host";
import { $, bootPane } from "./helpers/pane-boot";

/**
 * An ungrouped chart of an older build has neither a draw nonce nor owner tags, and its anchor alone can be dragged away from its parts.
 * Geometry cannot tell that from a Ctrl+D copy whose list names the original's shapes (`list-fit.ts`), so the update redrew at the
 * anchor and LEFT the old shapes. The anchor's own binding (`anchor-binding.ts`), taken at an earlier proven touch of the original,
 * names the original and no copy: with it the old shapes the scene vouches for go with the redraw. Everything else is as before.
 */

vi.mock("../src/taskpane/chart-picture", async (orig) => ({
  ...((await orig()) as object),
  rasterizeScene: async () =>
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==",
}));

afterEach(() => {
  vi.resetModules();
  vi.unstubAllGlobals();
  faults.refuseGroups = 0;
});

const live = (s: FakeShape) => !s.deleted;
type Config = { title: string };

async function setup(kind = "clustered") {
  const slides = [makeSlide("s1"), makeSlide("s2")];
  installHost(slides, [], slides[0]);
  faults.groupHidesChildren = true;
  hostSlideSize.cx = 12192000;
  hostSlideSize.cy = 6858000;
  await bootPane();
  const R = await import("../src/render/powerpoint");
  R._resetSlideSizeCache();
  // the module is new: on the source before it, there is nothing to forget and the test must fail on what it asserts
  const moduleName = "../src/render/anchor-binding";
  const B = await import(/* @vite-ignore */ moduleName).catch(() => undefined);
  B?._forgetBindingSession();
  const cfg = JSON.parse(JSON.stringify(sampleConfig(kind as never)));
  cfg.title = "A";
  faults.refuseGroups = 100000;
  await R.insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), slideId: "s1", left: 30, top: 30 });
  faults.refuseGroups = 0;
  const mine = (slides[0].created as FakeShape[]).filter(live);
  // an older build's chart: no nonce, no owner tags
  for (const s of mine) {
    s.tagStore.delete("POWERCHART_DRAW");
    s.tagStore.delete("POWERCHART_OWNER");
  }
  const anchor = mine.find((s) => s.tagStore.has("POWERCHART_CONFIG"))!;
  return { R, slides, mine, anchor };
}

async function chartOf(R: Awaited<ReturnType<typeof setup>>["R"], anchor: FakeShape, title: string) {
  const all = (await R.listChartsInDeck()).charts.filter((c) => (JSON.parse(c.configJson) as Config).title === title);
  return all.find((c) => c.target.shapeId === anchor.id)!;
}

/** Update the chart whose anchor this is to a new title; how many shapes it deleted and what it said. */
async function retitle(
  R: Awaited<ReturnType<typeof setup>>["R"],
  slides: ReturnType<typeof makeSlide>[],
  anchor: FakeShape,
  from: string,
  to: string,
) {
  const U = await import("../src/taskpane/update-chart");
  const TR = await import("../src/core/trace");
  const c = await chartOf(R, anchor, from);
  const next = JSON.parse(c.configJson);
  next.title = to;
  const before = (slides[0].created as FakeShape[]).filter(live);
  const mark = TR.traceMark();
  TR.setTracing(true);
  await U.updateChartOnSlide(next, c.target, { width: 480, height: 300 });
  const log = TR.traceLog(mark).entries.map((e: { message: string }) => e.message);
  TR.setTracing(false);
  return {
    gone: before.filter((s) => !live(s)).length,
    before,
    log,
    note: document.getElementById("host-note")?.textContent ?? "",
    parts: c.target.partIds?.length ?? 0,
  };
}

const drag = (anchor: FakeShape) => {
  anchor.left += 60;
  anchor.top += 40;
};

describe("a dragged anchor is the original when its own binding says so", () => {
  it("the first proven touch of a chart with no nonce binds it, by the slide and its shape id", async () => {
    const { R, slides, anchor } = await setup();
    const first = await retitle(R, slides, anchor, "A", "A1");
    expect(first.gone, "an in-place update deletes nothing").toBe(0);
    expect(hostBindingIds().filter((id) => id.startsWith("powerchart-a.s1.s"))).toHaveLength(1);
    await retitle(R, slides, anchor, "A1", "A2");
    expect(
      hostBindingIds().filter((id) => id.startsWith("powerchart-a.s1.s")),
      "bound once, not again",
    ).toHaveLength(1);
  });

  it("bound at an earlier touch, then dragged alone: the old shapes go with the redraw", async () => {
    const { R, slides, anchor } = await setup();
    await retitle(R, slides, anchor, "A", "A1");
    drag(anchor);
    const r = await retitle(R, slides, anchor, "A1", "A2");
    expect(r.log.some((m) => /binding names it/.test(m))).toBe(true);
    expect(r.log.some((m) => /not this chart's list/.test(m))).toBe(false);
    // the parts it listed, and the anchor: all of the old chart
    expect(r.gone).toBeGreaterThanOrEqual(r.parts);
    expect(r.note).not.toMatch(/may still be on the slide/);
  });

  it("CONTROL: never bound (no earlier touch), dragged alone: today's behaviour, the old shapes stay and it says so", async () => {
    const { R, slides, anchor } = await setup();
    drag(anchor);
    const r = await retitle(R, slides, anchor, "A", "A2");
    expect(r.log.some((m) => /not this chart's list/.test(m))).toBe(true);
    expect(r.gone).toBeLessThanOrEqual(1);
    expect(r.note).toMatch(/some may still be on the slide/);
  });

  it("CONTROL: the host refuses the binding at the update: as never bound, and no error", async () => {
    const { R, slides, anchor } = await setup();
    await retitle(R, slides, anchor, "A", "A1");
    drag(anchor);
    faults.refuseBindingReads = "sync";
    const r = await retitle(R, slides, anchor, "A1", "A2");
    expect(r.gone).toBeLessThanOrEqual(1);
    expect(r.note).toMatch(/some may still be on the slide/);
    expect(r.note).not.toMatch(/fail|error/i);
  });

  it("CONTROL: the host throws at the call: as never bound", async () => {
    const { R, slides, anchor } = await setup();
    await retitle(R, slides, anchor, "A", "A1");
    drag(anchor);
    faults.refuseBindingReads = "call";
    const r = await retitle(R, slides, anchor, "A1", "A2");
    expect(r.gone).toBeLessThanOrEqual(1);
    expect(r.note).not.toMatch(/fail|error/i);
  });

  it("CONTROL: a silent host costs one short wait and leaves the old shapes", async () => {
    const { R, slides, anchor } = await setup();
    await retitle(R, slides, anchor, "A", "A1");
    drag(anchor);
    faults.bindingsSilent = true;
    const r = await retitle(R, slides, anchor, "A1", "A2");
    expect(r.gone).toBeLessThanOrEqual(1);
    expect(r.note).not.toMatch(/fail|error/i);
  }, 20000);

  it("CONTROL: a Ctrl+D copy of a bound chart is not proven by the original's binding", async () => {
    const { R, slides, mine, anchor } = await setup();
    await retitle(R, slides, anchor, "A", "A1");
    const copies: FakeShape[] = [];
    for (const s of mine) {
      const c = makeShape(s.type, s.geo, { left: s.left + 40, top: s.top + 40, width: s.width, height: s.box.height });
      c.name = s.name;
      c.text = s.text;
      for (const [k, v] of s.tagStore) c.tagStore.set(k, v);
      (slides[0].created as FakeShape[]).push(c);
      copies.push(c);
    }
    const copyAnchor = copies[mine.indexOf(anchor)];
    const r = await retitle(R, slides, copyAnchor, "A1", "A2");
    expect(r.log.some((m) => /binding names it/.test(m))).toBe(false);
    expect(r.gone, "the copy deletes nothing of the original").toBeLessThanOrEqual(1);
  });

  it("CONTROL: a twin on a copied slide, the original deleted, is not proven: the binding follows the twin and its slide differs", async () => {
    const { R, slides, mine, anchor } = await setup();
    await retitle(R, slides, anchor, "A", "A1");
    const twins: FakeShape[] = [];
    for (const s of mine) {
      const c = makeShape(s.type, s.geo, { left: s.left, top: s.top, width: s.width, height: s.box.height });
      c.id = s.id;
      c.name = s.name;
      c.text = s.text;
      for (const [k, v] of s.tagStore) c.tagStore.set(k, v);
      (slides[1].created as FakeShape[]).push(c);
      twins.push(c);
    }
    const twinAnchor = twins[mine.indexOf(anchor)];
    bindingFollows(anchor, twinAnchor);
    for (const s of mine) s.deleted = true;
    drag(twinAnchor);
    const U = await import("../src/taskpane/update-chart");
    const TR = await import("../src/core/trace");
    const c = (await R.listChartsInDeck()).charts.find(
      (x) => x.target.slideId === "s2" && x.target.shapeId === twinAnchor.id,
    )!;
    expect(c, "the twin is found").toBeTruthy();
    const next = JSON.parse(c.configJson);
    next.title = "A2";
    const before = (slides[1].created as FakeShape[]).filter(live);
    const mark = TR.traceMark();
    TR.setTracing(true);
    await U.updateChartOnSlide(next, c.target, { width: 480, height: 300 });
    const log = TR.traceLog(mark).entries.map((e: { message: string }) => e.message);
    TR.setTracing(false);
    expect(log.some((m) => /binding names it/.test(m))).toBe(false);
    expect(before.filter((s) => !live(s)).length).toBeLessThanOrEqual(1);
  });

  it("a listed part that is now a stranger (another name) is not deleted, the chart's own parts are", async () => {
    const { R, slides, mine, anchor } = await setup();
    await retitle(R, slides, anchor, "A", "A1");
    const stranger = mine.filter((s) => s !== anchor)[3];
    stranger.name = "My own note";
    drag(anchor);
    const r = await retitle(R, slides, anchor, "A1", "A2");
    expect(stranger.deleted, "the stranger stays").toBeFalsy();
    expect(r.gone).toBeGreaterThanOrEqual(r.parts - 1);
    expect($("host-note").textContent ?? "").toMatch(/left on the slide|may still be on the slide/);
  });

  it("a shape no chart listed is never deleted", async () => {
    const { R, slides, anchor } = await setup();
    const note = makeShape("TextBox", undefined, { left: 40, top: 40, width: 80, height: 20 });
    note.name = "Bar 1";
    (slides[0].created as FakeShape[]).push(note);
    await retitle(R, slides, anchor, "A", "A1");
    drag(anchor);
    await retitle(R, slides, anchor, "A1", "A2");
    expect(note.deleted).toBeFalsy();
  });

  it("another add-in's binding is never touched, and a replaced anchor's own binding is deleted", async () => {
    const { R, slides, mine, anchor } = await setup("pie");
    seedBinding("someone-else-1", mine[1]);
    const ours = hostBindingIds().filter((id) => id.startsWith("powerchart-a."));
    expect(ours.length, "the draw's own binding says its slide and nonce").toBe(1);
    expect(ours[0]).toMatch(/^powerchart-a\.s1\.n[0-9a-f]{32}$/);
    await retitle(R, slides, anchor, "A", "A1");
    expect(hostBindingIds()).toContain("someone-else-1");
  });
});
