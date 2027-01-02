// @vitest-environment jsdom
/**
 * The repair pass chooses a slide by INDEX. A plan is written from a readback taken some round-trips earlier, and nothing
 * locks the deck meanwhile: a slide inserted, moved or deleted since then leaves the index pointing at another slide. `retag`,
 * `regroup` and `unstamp` used to write there without asking (only `delete` re-checked), so the pass grouped and tagged every
 * shape on a user's own slide as a chart (N13), wrote this slot's config onto another slide's lone group (N12), or removed a
 * banner-named shape that was not ours. Each step now proves, in the run that writes, that the slide at the index is the
 * planned one (slide id, slot tag, run, shape count), and writes nothing otherwise.
 */
import { describe, expect, it } from "vitest";
import { planReconcile } from "../src/core/reconcile";
import { CHART_TAG, DEMO_SLOT_TAG } from "../src/render/chart-tags";
import { applyReconcilePlan, readAddedSlides } from "../src/render/deck-reconcile";
import { rescueGroupAndTag, retagSlideChart } from "../src/render/settle";
import { proofOfSlide } from "./helpers/slide-proof";
import { faults, installHost, makeSlide, type FakeShape, type FakeSlide } from "./helpers/office-host";

const BANNER = "PowerChart:not-complete";
const ORIGIN = { left: 0, top: 0 };
const RUN = "run-1";

/** A claimed demo slide: `parts` loose shapes, optionally grouped as the chart, optionally a stale banner. */
function claimed(id: string, slot: number, opts: { parts: number; grouped?: boolean; stamped?: boolean }): FakeSlide {
  const slide = makeSlide(id);
  slide.tags.add(DEMO_SLOT_TAG, JSON.stringify({ i: slot, title: `Item ${slot}`, run: RUN }));
  const parts: FakeShape[] = [];
  for (let i = 0; i < opts.parts; i++) {
    const sh = slide.shapes.addTextBox(`n${i}`, { left: 0, top: 0, width: 10, height: 10 });
    sh.name = `part-${i}`;
    parts.push(sh);
  }
  if (opts.grouped) slide.shapes.addGroup(parts).name = "PowerChart";
  if (opts.stamped)
    slide.shapes.addGeometricShape("rectangle", { left: 0, top: 0, width: 100, height: 20 }).name = BANNER;
  return slide;
}

/** A user's own slide with a lone, unclaimed group named PowerChart. */
function usersSlide(id: string): FakeSlide {
  const slide = makeSlide(id);
  const a = slide.shapes.addTextBox("a", { left: 0, top: 0, width: 10, height: 10 });
  a.name = "My logo";
  const b = slide.shapes.addTextBox("b", { left: 20, top: 0, width: 10, height: 10 });
  b.name = "My caption";
  return slide;
}

const items = (n: number) =>
  Array.from({ length: n }, (_, slot) => ({ slot, title: `Item ${slot}`, shapes: 3, chart: true }));
const live = (s: FakeSlide) => s.created.filter((x) => !x.deleted);
const tagged = (s: FakeSlide) => live(s).filter((x) => x.tagStore.has(CHART_TAG));

/** Read the deck as the repair does, plan from it, and hand back both. */
async function plan(deck: FakeSlide[], slots: number) {
  const { snapshots } = await readAddedSlides(0, deck.length);
  return { snapshots, plan: planReconcile(snapshots, items(slots), { run: RUN }) };
}

describe("the repair's index-addressed steps prove the slide first", () => {
  it("regroup: a slide inserted ahead is not grouped and tagged as a chart (N13)", async () => {
    const deck = [claimed("s1", 0, { parts: 3 })];
    installHost(deck);
    const p = await plan(deck, 1);
    expect(p.plan.actions.map((a) => a.kind)).toEqual(["regroup"]);
    const intruder = usersSlide("theirs");
    deck.unshift(intruder); // a co-author inserted a slide before the planned one
    const out = await applyReconcilePlan(p.plan, () => "OURS", ORIGIN, p.snapshots);
    expect(out.refused).toBe(1);
    expect(out.applied.regrouped).toBe(0);
    expect(
      live(intruder).some((s) => s.type === "group"),
      "their shapes were grouped",
    ).toBe(false);
    expect(tagged(intruder)).toEqual([]);
    expect(tagged(deck[1]), "and the planned slide was not touched either").toEqual([]);
  });

  it("retag: this slot's config is not written onto another slide's lone group (N12)", async () => {
    const deck = [claimed("s1", 0, { parts: 3, grouped: true })];
    installHost(deck);
    const p = await plan(deck, 1);
    expect(p.plan.actions.map((a) => a.kind)).toEqual(["retag"]);
    const intruder = makeSlide("theirs");
    const a = intruder.shapes.addTextBox("a", { left: 0, top: 0, width: 10, height: 10 });
    const b = intruder.shapes.addTextBox("b", { left: 0, top: 0, width: 10, height: 10 });
    intruder.shapes.addGroup([a, b]).name = "PowerChart";
    deck.unshift(intruder);
    const out = await applyReconcilePlan(p.plan, () => "OURS", ORIGIN, p.snapshots);
    expect(out.refused).toBe(1);
    expect(tagged(intruder)).toEqual([]);
  });

  it("unstamp: a banner-named shape on another slide is not deleted", async () => {
    const deck = [claimed("s1", 0, { parts: 3, grouped: true, stamped: true })];
    installHost(deck);
    const p = await plan(deck, 1);
    expect(p.plan.actions.map((a) => a.kind)).toContain("unstamp");
    const intruder = makeSlide("theirs");
    intruder.shapes.addGeometricShape("rectangle", { left: 0, top: 0, width: 10, height: 10 }).name = BANNER;
    deck.unshift(intruder);
    const out = await applyReconcilePlan(p.plan, () => "OURS", ORIGIN, p.snapshots);
    expect(out.applied.unstamped).toBe(0);
    expect(live(intruder).map((s) => s.name)).toEqual([BANNER]);
  });

  it("two slides swapped, alike in slot, run and shape count: the slide id still refuses", async () => {
    const deck = [claimed("a", 0, { parts: 3, grouped: true }), claimed("b", 0, { parts: 3, grouped: true })];
    installHost(deck);
    const p = await plan(deck, 1);
    const retag = p.plan.actions.find((a) => a.kind === "retag");
    expect(retag).toBeTruthy();
    const target = deck[retag!.index];
    deck.reverse(); // the plan's index now names the other, identical-looking slide
    const out = await applyReconcilePlan(p.plan, () => "OURS", ORIGIN, p.snapshots);
    expect(out.refused).toBe(p.plan.actions.length);
    expect(tagged(target)).toEqual([]);
    expect(tagged(deck.find((s) => s !== target)!)).toEqual([]);
  });

  it("a slide that gained a shape since the readback is refused", async () => {
    const deck = [claimed("s1", 0, { parts: 3, grouped: true })];
    installHost(deck);
    const p = await plan(deck, 1);
    deck[0].shapes.addTextBox("user's note", { left: 0, top: 0, width: 10, height: 10 });
    const out = await applyReconcilePlan(p.plan, () => "OURS", ORIGIN, p.snapshots);
    expect(out.refused).toBe(1);
    expect(tagged(deck[0])).toEqual([]);
  });

  it("a step with no snapshot to prove against writes nothing", async () => {
    const deck = [claimed("s1", 0, { parts: 3, grouped: true })];
    installHost(deck);
    const p = await plan(deck, 1);
    const out = await applyReconcilePlan(p.plan, () => "OURS", ORIGIN);
    expect(out.refused).toBe(1);
    expect(tagged(deck[0])).toEqual([]);
  });
});

describe("the writers themselves refuse a proof of another slide", () => {
  it("retagSlideChart and rescueGroupAndTag, handed the PLANNED slide's proof, write nothing onto the slide now at its index", async () => {
    const planned = claimed("s1", 0, { parts: 3, grouped: true });
    const deck = [planned];
    installHost(deck);
    const proof = await proofOfSlide(deck);
    const intruder = usersSlide("theirs");
    intruder.shapes.addGroup(live(intruder)).name = "PowerChart";
    deck.unshift(intruder);
    expect(await retagSlideChart(0, "OURS", proof)).toBe(false);
    const other = usersSlide("theirs-2");
    deck[0] = other;
    expect(await rescueGroupAndTag(0, "OURS", ORIGIN, proof)).toBe(false);
    expect(tagged(intruder)).toEqual([]);
    expect(live(other).some((s) => s.type === "group")).toBe(false);
    // …and the same proof still works on the slide it was read from.
    deck[0] = planned;
    expect(await retagSlideChart(0, "OURS", proof)).toBe(true);
  });

  it("a delete with no snapshot to prove against removes nothing", async () => {
    const deck = [claimed("a", 0, { parts: 3 }), claimed("a-dup", 0, { parts: 3, stamped: true })];
    installHost(deck);
    const p = await plan(deck, 1);
    expect(p.plan.actions.map((a) => a.kind)).toContain("delete");
    const out = await applyReconcilePlan(p.plan, () => undefined, ORIGIN);
    expect(out.applied.deleted).toBe(0);
    expect(out.refused).toBe(p.plan.actions.length);
    expect(deck.map((s) => s.id)).toEqual(["a", "a-dup"]);
  });
});

describe("undisturbed deck: the proof does not refuse the pass's own work", () => {
  it("retag on a grouped, untagged chart", async () => {
    const deck = [claimed("s1", 0, { parts: 3, grouped: true })];
    installHost(deck);
    const p = await plan(deck, 1);
    const out = await applyReconcilePlan(p.plan, () => "OURS", ORIGIN, p.snapshots);
    expect(out.refused).toBe(0);
    expect(out.applied.regrouped).toBe(1);
    expect(tagged(deck[0]).map((s) => s.tagStore.get(CHART_TAG))).toEqual(["OURS"]);
  });

  it("regroup on a loose, untagged chart", async () => {
    const deck = [claimed("s1", 0, { parts: 3 })];
    installHost(deck);
    const p = await plan(deck, 1);
    const out = await applyReconcilePlan(p.plan, () => "OURS", ORIGIN, p.snapshots);
    expect(out.refused).toBe(0);
    expect(out.applied.regrouped).toBe(1);
    expect(live(deck[0]).some((s) => s.type === "group" && s.tagStore.get(CHART_TAG) === "OURS")).toBe(true);
  });

  it("unstamp alone, and unstamp then retag on the same slide (the banner changes the shape count in between)", async () => {
    const deck = [
      claimed("s1", 0, { parts: 3, grouped: true, stamped: true }),
      claimed("s2", 1, { parts: 3, grouped: true, stamped: true }),
    ];
    installHost(deck);
    const p = await plan(deck, 2);
    expect(p.plan.actions.map((a) => a.kind).sort()).toEqual(["retag", "retag", "unstamp", "unstamp"]);
    const out = await applyReconcilePlan(p.plan, () => "OURS", ORIGIN, p.snapshots);
    expect(out.refused).toBe(0);
    expect(out.applied.unstamped).toBe(2);
    for (const s of deck) {
      expect(live(s).some((x) => x.name === BANNER)).toBe(false);
      expect(tagged(s)).toHaveLength(1);
    }
  });

  it("unstamp then regroup on the same slide", async () => {
    const deck = [claimed("s1", 0, { parts: 3, stamped: true })];
    installHost(deck);
    const p = await plan(deck, 1);
    expect(p.plan.actions.map((a) => a.kind)).toEqual(["unstamp", "regroup"]);
    const out = await applyReconcilePlan(p.plan, () => "OURS", ORIGIN, p.snapshots);
    expect(out.refused).toBe(0);
    expect(out.applied).toMatchObject({ unstamped: 1, regrouped: 1 });
    expect(live(deck[0]).some((x) => x.name === BANNER)).toBe(false);
    expect(live(deck[0]).some((s) => s.type === "group" && s.tagStore.get(CHART_TAG) === "OURS")).toBe(true);
  });

  it("unstamp: a banner inside the group goes, where a picture of the same name is listed ahead of it", async () => {
    const slide = claimed("s1", 0, { parts: 0 });
    slide.shapes.addGeometricShape("rectangle", { left: 0, top: 0, width: 50, height: 50 }).name = "PowerChart";
    const part = slide.shapes.addTextBox("n", { left: 0, top: 0, width: 10, height: 10 });
    const banner = slide.shapes.addGeometricShape("rectangle", { left: 0, top: 0, width: 100, height: 20 });
    banner.name = BANNER;
    slide.shapes.addGroup([part, banner]).name = "PowerChart";
    installHost([slide]);
    faults.groupHidesChildren = true;
    const out = await applyReconcilePlan(
      { actions: [{ kind: "unstamp", index: 0, item: 0 }] } as never,
      () => "OURS",
      ORIGIN,
      (await readAddedSlides(0, 1)).snapshots,
    );
    expect(out.applied.unstamped).toBe(1);
  });
});
