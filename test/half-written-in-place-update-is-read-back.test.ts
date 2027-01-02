// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { toHex6 } from "../src/core/color";
import type { Scene } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";
import {
  CHART_TAG,
  insertSceneIntoSlide,
  isStopped,
  listChartsInDeck,
  requestStop,
  resetStop,
  untouchedOf,
  updateChartsInSlides,
  type EditTarget,
} from "../src/render/powerpoint";
import * as renderer from "../src/render/powerpoint";
import { _setBatchTimeoutForTest, _setStopGraceForTest } from "../src/render/host-timing";
import { settleTiming } from "../src/render/draw-first";
import { setTracing, traceLog } from "../src/core/trace";
import { faults, installHost, makeSlide, writeSyncCount, type FakeShape, type FakeSlide } from "./helpers/office-host";

/**
 * AN IN-PLACE UPDATE THAT STOPS HALFWAY IS READ BACK BEFORE ANYTHING IS SAID OF THE CHART.
 *
 * Live, PowerPoint for the web, 2026-12-23 (trace f4): Same scale wrote 34 of a chart's 40 shapes in place, one sync was never answered,
 * and the redraw that followed stalled as well. The note said the chart "was not rescaled and is unchanged", and the chart on the slide
 * was at two scales (segment heights 52, 51, 60, 71.4 for values 34, 40, 47, 56). Every later Update said "the chart was resized since it
 * was drawn" and redrew it, which stalled again, so it never healed.
 *
 * The fake host can now fail the way the real one did (`faults.writeFates`): a sync that carries property writes and never answers,
 * whose writes landed, did not land, or land later. Every case below ends in the one invariant that matters: the chart's shapes are ALL
 * one scene's and its tag is that scene's config, OR the error says the chart may not match its data.
 */
/**
 * The failure's "may not match" mark, read through the namespace so that a build without it fails on an ASSERTION (the invariant), not
 * on a missing export.
 */
const mayNotMatchOf = (err: unknown): { state: string } | undefined =>
  (renderer as unknown as { mayNotMatchOf?: (e: unknown) => { state: string } | undefined }).mayNotMatchOf?.(err);

const FRAME = { left: 60, top: 90 };

beforeEach(() => {
  // Room for a healthy read on a busy computer: at 60 ms one of those counted as a second lost sync, and the chart was redrawn.
  _setBatchTimeoutForTest(300);
  settleTiming.pauses = [0];
  settleTiming.late = [];
  settleTiming.none = [];
});

afterEach(() => {
  faults.rollsBackOnStall = false;
  faults.stallNextDrawBatch = false;
  _setBatchTimeoutForTest(45_000);
  _setStopGraceForTest(10_000);
  resetStop();
  setTracing(false);
  vi.unstubAllGlobals();
});

const clone = <T>(v: T): T => JSON.parse(JSON.stringify(v)) as T;
const oldConfig = (): ChartConfig => clone(sampleConfig("stacked"));
/** Every value scaled: 34 of the 40 nodes of the chart change, the very edit the live run made. */
const scaled = (cfg: ChartConfig, k: number): ChartConfig => {
  const next = clone(cfg);
  for (const s of next.data.series) s.values = s.values.map((v) => Math.round((v ?? 0) * k));
  return next;
};

async function draw(cfg: ChartConfig, grouped = true) {
  const slide = makeSlide("s1");
  installHost([slide], [], slide, () => true);
  if (!grouped) faults.refuseGroups = 99;
  await insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), ...FRAME });
  faults.refuseGroups = 0;
  const target = (await listChartsInDeck()).charts[0].target;
  return { slide, target };
}

/** The same slide on a host that has been reloaded: nothing stalled, nothing armed, every shape as the last run left it. */
function reloadHost(slide: FakeSlide): void {
  installHost([slide], [], slide, () => true);
}

/**
 * What a page that crashed leaves: the shapes the draw that never answered had queued are on the fake slide, though a real host
 * (and the reload that follows) shows none of them. Dropped, so the next test of a heal starts from the chart the stopped update left.
 */
function dropWhatNeverLanded(slide: FakeSlide, ids: Set<string>): void {
  for (const sh of slide.created) if (!sh.deleted && !ids.has(sh.id as string)) sh.deleted = true;
}

async function update(target: EditTarget, to: ChartConfig) {
  const failures: unknown[] = [];
  let thrown: unknown;
  let back: EditTarget[] | undefined;
  try {
    back = await updateChartsInSlides(
      [{ scene: buildChart(to), target, opts: { tagData: JSON.stringify(to) } }],
      (_i, e) => failures.push(e),
    );
  } catch (err) {
    thrown = err;
  }
  return { back, thrown, failures, error: thrown ?? failures[0] };
}

const live = (slide: FakeSlide): FakeShape[] => slide.created.filter((s) => !s.deleted && s.type !== "group");
const liveGroups = (slide: FakeSlide): FakeShape[] => slide.created.filter((s) => !s.deleted && s.type === "group");

/** What each rect and text node of `scene` should be on the slide, by name: box, fill, text. Independent of the product's own reading. */
function problems(slide: FakeSlide, scene: Scene): string[] {
  const off: string[] = [];
  for (const n of scene.nodes) {
    if (n.kind !== "rect" && n.kind !== "text") continue;
    const found = live(slide).filter((s) => s.name === n.name);
    if (found.length !== 1) {
      off.push(`${n.name}: ${found.length} shapes`);
      continue;
    }
    const s = found[0];
    const floor = n.kind === "rect" ? 0.2 : 4;
    const want = [FRAME.left + n.x, FRAME.top + n.y, Math.max(floor, n.w), Math.max(floor, n.h)];
    const got = [s.left, s.top, s.width, s.height];
    if (want.some((v, i) => Math.abs(v - got[i]) > 0.3)) off.push(`${n.name}: box`);
    if (
      n.kind === "rect" &&
      n.fill !== "none" &&
      String(s.fillColor ?? "").toLowerCase() !== toHex6(n.fill).toLowerCase()
    )
      off.push(`${n.name}: fill`);
    if (n.kind === "text" && s.text !== undefined && s.text !== n.text) off.push(`${n.name}: text`);
  }
  return off;
}

type Which = "a" | "b" | "neither";
const sceneIs = (slide: FakeSlide, a: ChartConfig, b: ChartConfig): Which => {
  const [pa, pb] = [problems(slide, buildChart(a)), problems(slide, buildChart(b))];
  if (process.env.HALF_DEBUG) console.log("PROBLEMS", JSON.stringify([pa.slice(0, 6), pb.slice(0, 6)]));
  return !pa.length ? "a" : !pb.length ? "b" : "neither";
};
const tagIs = (slide: FakeSlide, a: ChartConfig, b: ChartConfig): Which | "none" => {
  const tags = slide.created
    .filter((s) => !s.deleted && s.tagStore.get(CHART_TAG))
    .map((s) => s.tagStore.get(CHART_TAG));
  if (tags.length !== 1) return "none";
  return tags[0] === JSON.stringify(a) ? "a" : tags[0] === JSON.stringify(b) ? "b" : "neither";
};

/** THE INVARIANT, after every case: one scene on the slide and its own config in the tag, or the failure says the chart may not match. */
function invariant(slide: FakeSlide, a: ChartConfig, b: ChartConfig, error: unknown): string {
  const [shapes, tag] = [sceneIs(slide, a, b), tagIs(slide, a, b)];
  if (mayNotMatchOf(error)) return "";
  if (shapes !== "neither" && shapes === tag) return "";
  return `shapes are ${shapes}, tag is ${tag}, and the failure does not say the chart may not match its data (${String((error as Error | undefined)?.message ?? error)})`;
}

const inPlace = () => traceLog().entries.some((e) => e.message === "updated only the shapes that changed");

/** How many syncs carrying property writes a clean update of this chart makes. */
async function cleanWriteSyncs(from: ChartConfig, to: ChartConfig): Promise<number> {
  const { target } = await draw(from);
  faults.writeFates = [{ nth: 9999, fate: "lands" }];
  const { thrown } = await update(target, to);
  expect(thrown).toBeUndefined();
  return writeSyncCount();
}

describe("a sync of an in-place update the host never answers", () => {
  const from = oldConfig();
  const to = scaled(from, 0.8);

  it("control: a clean update of this chart is a handful of syncs, in place, and the invariant holds", async () => {
    const n = await cleanWriteSyncs(from, to);
    expect(n, "the edit is meant to take several write syncs").toBeGreaterThanOrEqual(6);
    const { slide, target } = await draw(from);
    setTracing(true);
    const { thrown } = await update(target, to);
    expect(thrown).toBeUndefined();
    expect(inPlace()).toBe(true);
    expect(invariant(slide, from, to, undefined)).toBe("");
    expect(sceneIs(slide, from, to)).toBe("b");
  });

  for (const fate of ["lands", "dropped"] as const) {
    it(`at every sync, whose writes ${fate === "lands" ? "landed" : "did not land"}: the chart is finished in place, whole, with its own config`, async () => {
      const n = await cleanWriteSyncs(from, to);
      const bad: string[] = [];
      for (let nth = 1; nth <= n; nth++) {
        const { slide, target } = await draw(from);
        const group = liveGroups(slide)[0];
        faults.writeFates = [{ nth, fate }];
        setTracing(true);
        const { error } = await update(target, to);
        setTracing(false);
        const why = invariant(slide, from, to, error);
        if (why) bad.push(`sync ${nth}: ${why}`);
        else if (error)
          bad.push(`sync ${nth}: a healthy host after one lost sync still failed: ${String((error as Error).message)}`);
        else if (sceneIs(slide, from, to) !== "b" || tagIs(slide, from, to) !== "b")
          bad.push(`sync ${nth}: not the new chart`);
        // Nothing that had landed was thrown away: the chart that was there is the chart that is there (a redraw is only for a chart
        // that read as the OLD scene whole, which is the first sync lost and nothing else).
        else if (group.deleted && !(fate === "dropped" && nth === 1))
          bad.push(`sync ${nth}: the chart was redrawn, not finished in place`);
      }
      expect(bad).toEqual([]);
    }, 120_000);
  }

  it("a late landing: the sync is dropped, the writes land two syncs later, and the last read decides", async () => {
    const { slide, target } = await draw(from);
    faults.writeFates = [{ nth: 2, fate: "late", after: 2 }];
    const { error } = await update(target, to);
    expect(invariant(slide, from, to, error)).toBe("");
    expect(sceneIs(slide, from, to)).toBe("b");
    expect(tagIs(slide, from, to)).toBe("b");
  });

  it("a Stop pressed while a sync is unanswered writes nothing more, reads once, and says the chart may not match", async () => {
    const { slide, target } = await draw(from);
    faults.writeFates = [{ nth: 3, fate: "lands" }];
    const stopper = setTimeout(requestStop, 20);
    const { thrown } = await update(target, to);
    clearTimeout(stopper);
    expect(isStopped(thrown), "the Stop did not end the update").toBe(true);
    expect(untouchedOf(thrown), "a half written chart was called untouched").toBeUndefined();
    expect(mayNotMatchOf(thrown)?.state).toBe("mixed");
    expect(writeSyncCount(), "something was written after the Stop").toBe(3);
    expect(invariant(slide, from, to, thrown)).toBe("");
  });

  it("a Stop ends a stalled write after the grace, not after the write's whole deadline", async () => {
    const { slide, target } = await draw(from);
    _setBatchTimeoutForTest(20_000);
    _setStopGraceForTest(60);
    faults.writeFates = [{ nth: 1, fate: "dropped" }];
    const stopper = setTimeout(requestStop, 20);
    const started = Date.now();
    const { thrown } = await update(target, to);
    clearTimeout(stopper);
    expect(isStopped(thrown)).toBe(true);
    expect(Date.now() - started, "the Stop waited for the deadline").toBeLessThan(5_000);
    expect(sceneIs(slide, from, to)).toBe("a");
  }, 30_000);

  it("a Stop on a host that answers nothing more ends soon after it too, the look-up of the chart included", async () => {
    const { slide, target } = await draw(from);
    _setBatchTimeoutForTest(20_000);
    _setStopGraceForTest(60);
    faults.writeFates = [{ nth: 1, fate: "dropped", deadAfter: true }];
    const stopper = setTimeout(requestStop, 20);
    const started = Date.now();
    const { thrown } = await update(target, to);
    clearTimeout(stopper);
    expect(isStopped(thrown)).toBe(true);
    expect(Date.now() - started, "the Stop waited for a deadline").toBeLessThan(5_000);
    expect(mayNotMatchOf(thrown)?.state).toBe("unreadable");
    expect(sceneIs(slide, from, to)).toBe("a");
  }, 90_000);

  it("a Stop pressed while a REPAIR's write is unanswered ends after the grace too", async () => {
    const { slide, target } = await draw(from);
    _setBatchTimeoutForTest(2_000);
    _setStopGraceForTest(60);
    // The update's second write is dropped, so the chart is part new; the repair's first write (the third) is dropped too.
    faults.writeFates = [
      { nth: 2, fate: "dropped" },
      { nth: 3, fate: "dropped" },
    ];
    let pressed = 0;
    const stopper = setTimeout(() => {
      pressed = Date.now();
      requestStop();
    }, 2_600);
    await update(target, to);
    clearTimeout(stopper);
    expect(pressed, "the update ended before the Stop was pressed").toBeGreaterThan(0);
    expect(Date.now() - pressed, "the Stop waited for the repair write's deadline").toBeLessThan(900);
  }, 30_000);

  it("a Stop after the stalled sync that wrote NOTHING is a Stop with the chart untouched, proven by the read", async () => {
    const { slide, target } = await draw(from);
    faults.writeFates = [{ nth: 1, fate: "dropped" }];
    const stopper = setTimeout(requestStop, 20);
    const { thrown } = await update(target, to);
    clearTimeout(stopper);
    expect(isStopped(thrown)).toBe(true);
    expect(mayNotMatchOf(thrown)).toBeUndefined();
    expect(untouchedOf(thrown), "the read proves the chart is as it was").toBeTruthy();
    expect(sceneIs(slide, from, to)).toBe("a");
    expect(tagIs(slide, from, to)).toBe("a");
  });
});

/**
 * A recolour changes no size, so nothing on the slide said that a stopped one was there: loading the chart (its settings are still the
 * old ones) and pressing Update compared old with old, wrote nothing and said all was well over a chart in two colours.
 */
describe("a recolour that stopped part-way is made whole by the next update, whatever that one changes", () => {
  const from = oldConfig();
  const recoloured = (): ChartConfig => {
    const next = clone(from);
    next.data.series.forEach((s, i) => (s.color = ["#112233", "#445566", "#778899", "#AABBCC"][i % 4]));
    return next;
  };
  const retitled = { ...clone(from), title: "Another title" };

  for (const [what, then] of [
    ["the settings on the slide, unchanged", from],
    ["another title", retitled],
    ["the recolour again", recoloured()],
  ] as const) {
    it(what, async () => {
      const { slide, target } = await draw(from);
      faults.writeFates = [{ nth: 2, fate: "lands" }];
      const stopper = setTimeout(requestStop, 20);
      const { thrown } = await update(target, recoloured());
      clearTimeout(stopper);
      resetStop();
      expect(mayNotMatchOf(thrown)?.state).toBe("mixed");
      expect(problems(slide, buildChart(from)), "the write has to have stopped part-way").not.toEqual([]);
      reloadHost(slide);
      const loaded = (await listChartsInDeck()).charts[0].target;
      const group = liveGroups(slide)[0];
      const { error } = await update(loaded, then);
      expect(error).toBeUndefined();
      expect(problems(slide, buildChart(then))).toEqual([]);
      expect(group.deleted, "written in place, not redrawn").toBeFalsy();
      // The chart is whole and says so: the next edit writes what it changes and no more.
      setTracing(true);
      await update((await listChartsInDeck()).charts[0].target, { ...clone(then), title: "Yet another" });
      const wrote = traceLog().entries.find((e) => e.message === "updated only the shapes that changed");
      expect((wrote?.data as { changed: number }).changed).toBeLessThan(3);
    });
  }
});

describe("the fallback redraw fails too", () => {
  const from = oldConfig();
  const to = scaled(from, 0.8);

  it("the chart is half written and the redraw stalls: the note says it may not match, never that nothing was changed", async () => {
    const n = await cleanWriteSyncs(from, to);
    const { slide, target } = await draw(from);
    // Every write from the third sync on is lost, so neither carrying on nor going back can answer, and the redraw's draw stalls.
    faults.writeFates = Array.from({ length: n + 4 }, (_, k) => ({ nth: 3 + k, fate: "dropped" as const }));
    faults.stallNextDrawBatch = true;
    faults.rollsBackOnStall = true;
    _setBatchTimeoutForTest(25);
    const { thrown, failures, error } = await update(target, to);
    expect(error, "the update was reported as a success").toBeTruthy();
    expect(untouchedOf(error), "a half written chart was called untouched").toBeUndefined();
    expect(mayNotMatchOf(error)?.state).toBe("mixed");
    expect(failures.length + (thrown ? 1 : 0)).toBeGreaterThan(0);
    expect(sceneIs(slide, from, to), "the fixture did not leave the chart at two scales").toBe("neither");
    expect(invariant(slide, from, to, error)).toBe("");
  });

  it("the page stops answering after the stall: nothing can be read, and the note says so", async () => {
    const { slide, target } = await draw(from);
    faults.writeFates = [{ nth: 3, fate: "lands", deadAfter: true }];
    const { error } = await update(target, to);
    expect(untouchedOf(error)).toBeUndefined();
    expect(mayNotMatchOf(error)?.state).toBe("unreadable");
    expect(invariant(slide, from, to, error)).toBe("");
  });

  it("control: a redraw that fails over a chart no write ever touched still says nothing was changed", async () => {
    const { slide, target } = await draw(from);
    // A real resize: the in-place route declines before a single write, and the redraw's draw stalls.
    for (const k of (liveGroups(slide)[0].grouped as FakeShape[]).filter((m) => !m.deleted)) {
      k.width *= 1.5;
      k.height *= 1.5;
    }
    faults.stallNextDrawBatch = true;
    faults.rollsBackOnStall = true;
    _setBatchTimeoutForTest(25);
    setTracing(true);
    const { error } = await update(target, to);
    expect(inPlace()).toBe(false);
    expect(mayNotMatchOf(error), "nothing was written, so nothing may be claimed half written").toBeUndefined();
    expect(untouchedOf(error)).toBeTruthy();
  });
});

describe("the next update heals a chart a stopped one left half written", () => {
  const from = oldConfig();
  const to = scaled(from, 0.8);

  /** A chart left at two scales: the writes of the first three syncs landed, the fourth never answered, and the page was reloaded. */
  async function halfWritten() {
    const { slide, target } = await draw(from);
    const ids = new Set(slide.created.map((x) => x.id as string));
    faults.writeFates = [{ nth: 3, fate: "lands", deadAfter: true }];
    await update(target, to);
    dropWhatNeverLanded(slide, ids);
    expect(sceneIs(slide, from, to), "the fixture did not leave the chart at two scales").toBe("neither");
    reloadHost(slide);
    const again = (await listChartsInDeck()).charts[0];
    return { slide, target: again.target, group: liveGroups(slide)[0] };
  }

  it("rewrites every shape in place: the same edit again, no redraw", async () => {
    const { slide, target, group } = await halfWritten();
    setTracing(true);
    const { error } = await update(target, to);
    expect(error).toBeUndefined();
    expect(inPlace(), "the half written chart was sent to the redraw").toBe(true);
    expect(group.deleted, "the chart was redrawn").toBe(false);
    expect(sceneIs(slide, from, to)).toBe("b");
    expect(tagIs(slide, from, to)).toBe("b");
  });

  it("ends whole when the next edit is ANOTHER one (the nodes read as neither scene, so it is a redraw)", async () => {
    // Nodes at the sizes of a scene that is not the one now asked for cannot be told from a resize, and a resize is redrawn: slower
    // than rewriting in place, and whole. Pinned so that the limit is a decision.
    const { slide, target } = await halfWritten();
    const other = scaled(from, 1.2);
    const { error } = await update(target, other);
    expect(error).toBeUndefined();
    expect(sceneIs(slide, to, other)).toBe("b");
    expect(tagIs(slide, to, other)).toBe("b");
  });

  it("heals an UNGROUPED half written chart the same way", async () => {
    const { slide, target } = await draw(from, false);
    const ids = new Set(slide.created.map((x) => x.id as string));
    faults.writeFates = [{ nth: 3, fate: "lands", deadAfter: true }];
    await update(target, to);
    dropWhatNeverLanded(slide, ids);
    expect(sceneIs(slide, from, to)).toBe("neither");
    reloadHost(slide);
    const again = (await listChartsInDeck()).charts[0];
    setTracing(true);
    const { error } = await update(again.target, to);
    expect(error).toBeUndefined();
    expect(inPlace()).toBe(true);
    expect(sceneIs(slide, from, to)).toBe("b");
  });
});

describe("a chart left part-way by an edit that shortens every bar alike", () => {
  const from = { ...oldConfig(), scale: { max: 150 } };
  const to = { ...from, scale: { max: 200 } };
  const more = clone(to);
  more.data.categories.push("Q5");
  for (const s of more.data.series) s.values.push(12);

  // The bars are three quarters of the stored scene's, as they are in a chart the person made smaller.
  it.each([
    ["the same edit", to],
    ["the old one back", from],
    ["a category more", more],
  ])("%s: drawn at its own size, not at the bars'", async (_name, next) => {
    for (const nth of [4, 5, 6]) {
      const { slide, target } = await draw(from);
      const ids = new Set(slide.created.map((x) => x.id as string));
      faults.writeFates = [{ nth, fate: "lands", deadAfter: true }];
      await update(target, to);
      dropWhatNeverLanded(slide, ids);
      reloadHost(slide);
      const again = (await listChartsInDeck()).charts[0];
      const { error } = await update(again.target, next);
      expect(error).toBeUndefined();
      expect(problems(slide, buildChart(next)), `stopped at write ${nth}`).toEqual([]);
      expect(JSON.parse((await listChartsInDeck()).charts[0].configJson).height).toBe(from.height);
    }
  });
});

describe("what is NOT a half written chart keeps today's behaviour", () => {
  const from = oldConfig();
  const to = scaled(from, 0.8);

  /** A real group's box is the bounding box of its members, whenever one moves. */
  function groupBoxFollowsMembers(group: FakeShape): void {
    const kids = () => (group.grouped as FakeShape[]).filter((k) => !k.deleted);
    const edge = (pick: (k: FakeShape) => number, fold: (...n: number[]) => number) => fold(...kids().map(pick));
    const box = {
      left: () => edge((k) => k.left, Math.min),
      top: () => edge((k) => k.top, Math.min),
      width: () => edge((k) => k.left + k.width, Math.max) - box.left(),
      height: () => edge((k) => k.top + k.height, Math.max) - box.top(),
    };
    for (const [key, read] of Object.entries(box))
      Object.defineProperty(group, key, { get: read, set: () => {}, configurable: true });
  }

  it("a real resize (every member scaled, the group's box with it) is redrawn at the person's size, not rewritten", async () => {
    const { slide, target } = await draw(from);
    const group = liveGroups(slide)[0];
    groupBoxFollowsMembers(group);
    const gl = group.left;
    const gt = group.top;
    for (const k of group.grouped as FakeShape[]) {
      k.left = gl + (k.left - gl) * 1.5;
      k.top = gt + (k.top - gt) * 1.5;
      k.width *= 1.5;
      k.height *= 1.5;
    }
    setTracing(true);
    const { error } = await update(target, to);
    expect(error).toBeUndefined();
    expect(inPlace(), "a resize was taken for a half write").toBe(false);
    expect(
      traceLog().entries.some((e) => e.message === "redrawing at the size the user gave the chart"),
      "the person's size was not kept",
    ).toBe(true);
  });

  it("a member renamed by hand: today's route (written in place) is unchanged", async () => {
    const { slide, target } = await draw(from);
    live(slide).find((s) => s.name === "seg-0-1")!.name = "mine";
    setTracing(true);
    const { error } = await update(target, to);
    expect(error).toBeUndefined();
    expect(inPlace()).toBe(true);
    expect(sceneIs(slide, from, to), "the chart is whole at the new scene").toBe("b");
  });

  it("a member MOVED by hand (same size) is written in place, as before", async () => {
    const { slide, target } = await draw(from);
    const moved = live(slide).find((s) => s.name === "seg-0-1")!;
    moved.left += 25;
    setTracing(true);
    const { error } = await update(target, to);
    expect(error).toBeUndefined();
    expect(inPlace()).toBe(true);
  });

  it("a hand-stretched single bar: no single factor fits it, so it is rewritten in place with the rest", async () => {
    // CHANGED with the simpler rule (names and order match, sizes disagree, no one factor per axis fits the rects): one bar made taller
    // by hand fits no factor either, so it is healed like a half write. It used to be redrawn. The redraw it replaces deleted that bar
    // and drew every shape again, so nothing the person made is lost that the redraw kept; the chart ends whole at the new scene.
    const { slide, target } = await draw(from);
    live(slide).find((s) => s.name === "seg-0-1")!.height += 20;
    setTracing(true);
    const { error } = await update(target, to);
    expect(error).toBeUndefined();
    expect(inPlace()).toBe(true);
    expect(sceneIs(slide, from, to)).toBe("b");
  });
});

/**
 * THE CHART THE LIVE RUN COULD NOT HEAL (trace h1, 45.2 s): B1, a stacked chart of 40 shapes with totals and a CAGR arrow, stored at
 * scale max 145, its first column left at another scale (1.529 pt a unit instead of 1.276) by an earlier stopped update, the next
 * scene at max 150. "The chart was resized since it was drawn" (seg-0-0 expected 43.38, found 51.98) and a redraw, which stalled.
 * `test/fixtures/b1-live-host-boxes.json` is its config and the boxes the host reported for its 40 members after it was whole.
 *
 * Why the first rule refused it: it asked the group's box (a CAGR chart's group cannot be measured), then the members the update does
 * not change (here a title and four labels, which carry no size to compare, and a baseline 0.5 pt tall, so the height axis had no
 * reference), then demanded every disagreeing node sit at the NEXT scene's size (the first column sat at a third scale).
 */
describe("the B1 chart of the live run", () => {
  type Boxes = {
    config: ChartConfig;
    group: number[];
    members: [string, string, number, number, number, number, number][];
  };
  const boxes = async (): Promise<Boxes> =>
    (await import("./fixtures/b1-live-host-boxes.json")).default as unknown as Boxes;
  const stored = (b: Boxes): ChartConfig =>
    ({ ...clone(b.config), scale: { max: 145, autoMax: 145 } as never }) as ChartConfig;

  it("is a half write, and not a resize, by the sizes the host reported", async () => {
    const b = await boxes();
    const prev = buildChart(stored(b));
    const scale = (b.config.data.series[0].values[0] as number) && 1.529;
    const live = prev.nodes.map((n, i) => {
      const m = b.members[i];
      const first = /^seg-\d-0$/.test(String(n.name));
      const values = b.config.data.series.map((s) => s.values[0] as number);
      return {
        name: n.name,
        width: m[4],
        height: first ? values[Number(String(n.name)[4])] * scale : n.kind === "rect" ? n.h : m[5],
      };
    });
    const decide = (await import("../src/core/scene-diff")) as unknown as {
      sizesOfAHalfWrite: (p: Scene, l: unknown[]) => { half: boolean };
    };
    expect(decide.sizesOfAHalfWrite(prev, live).half).toBe(true);
  });

  it("is rewritten in place by the next Update, whole, with the new scale", async () => {
    const b = await boxes();
    const old = stored(b);
    const { slide, target } = await draw(old);
    const group = liveGroups(slide)[0];
    // The first column's bars stand at another scale, as the stopped update left them.
    for (const m of (group.grouped as FakeShape[]).filter((k) => !k.deleted && /^seg-\d-0$/.test(String(k.name)))) {
      const v = old.data.series[Number(String(m.name)[4])].values[0] as number;
      const bottom = m.top + m.height;
      m.height = v * 1.529;
      m.top = bottom - m.height;
    }
    setTracing(true);
    const { error } = await update(target, b.config);
    expect(error).toBeUndefined();
    expect(inPlace(), "the half written chart was declined and redrawn").toBe(true);
    expect(group.deleted, "the chart was redrawn").toBe(false);
    expect(sceneIs(slide, old, b.config)).toBe("b");
    expect(tagIs(slide, old, b.config)).toBe("b");
  });

  it("control: a uniform resize of the same chart is still redrawn at the person's size", async () => {
    const b = await boxes();
    const old = stored(b);
    const { slide, target } = await draw(old);
    for (const k of (liveGroups(slide)[0].grouped as FakeShape[]).filter((m) => !m.deleted)) {
      k.width *= 1.5;
      k.height *= 1.5;
    }
    setTracing(true);
    const { error } = await update(target, b.config);
    expect(error).toBeUndefined();
    expect(inPlace(), "a resize was taken for a half write").toBe(false);
  });

  it("control: a host that did not say how big its members are gets no healing", async () => {
    const b = await boxes();
    const prev = buildChart(stored(b));
    const decide = (await import("../src/core/scene-diff")) as unknown as {
      sizesOfAHalfWrite: (p: Scene, l: unknown[]) => { half: boolean };
    };
    expect(
      decide.sizesOfAHalfWrite(
        prev,
        prev.nodes.map((n) => ({ name: n.name })),
      ).half,
    ).toBe(false);
  });
});
