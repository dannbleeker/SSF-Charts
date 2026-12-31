// @vitest-environment jsdom
/**
 * An update that stops part-way has already moved the shape the chart's corner is read from. The next update read that as the person
 * having dragged the chart, and moved it by as much: up to eighty points.
 */
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";
import {
  insertSceneIntoSlide,
  listChartsInDeck,
  requestStop,
  resetStop,
  updateChartsInSlides,
  type EditTarget,
} from "../src/render/powerpoint";
import { CHART_ORIGIN_TAG } from "../src/render/chart-tags";
import { settleTiming } from "../src/render/draw-first";
import { _setBatchTimeoutForTest } from "../src/render/host-timing";
import { groupBoxFollowsMembers, liveGroups, liveShapes, userResizes } from "./helpers/group-resize";
import { faults, installHost, makeShape, makeSlide, type FakeShape, type FakeSlide } from "./helpers/office-host";

const pauses = { ...settleTiming };

beforeEach(() => {
  _setBatchTimeoutForTest(250);
  Object.assign(settleTiming, { pauses: [0], late: [], none: [] });
});
afterEach(() => {
  faults.writeFates = [];
  faults.refuseGroups = 0;
  Object.assign(settleTiming, pauses);
  _setBatchTimeoutForTest(45_000);
  resetStop();
  vi.unstubAllGlobals();
});

type Edit = (values: (number | null)[]) => (number | null)[];
const triple: Edit = (v) => v.map((x) => (x ?? 0) * 3);
const CASES: { kind: ChartConfig["kind"]; loose: boolean; edit: Edit }[] = [
  { kind: "mekko", loose: true, edit: triple },
  { kind: "clustered", loose: false, edit: (v) => [-(v[0] ?? 0), ...v.slice(1)] },
  { kind: "waterfall", loose: false, edit: (v) => [Math.round((v[0] ?? 0) * 2.5) + 3, ...v.slice(1)] },
  { kind: "stacked", loose: false, edit: triple },
];

/** An untitled chart: nothing above the marks holds its corner still. */
function configs(kind: ChartConfig["kind"], edit: Edit): { from: ChartConfig; to: ChartConfig } {
  const from = JSON.parse(JSON.stringify({ ...sampleConfig(kind), title: undefined })) as ChartConfig;
  const to = JSON.parse(JSON.stringify(from)) as ChartConfig;
  to.data.series[0].values = edit(to.data.series[0].values);
  return { from, to };
}

async function drawn(cfg: ChartConfig, loose: boolean, refuseTagWrites = 0): Promise<FakeSlide> {
  const slide = makeSlide("s1");
  installHost([slide], [], slide, () => true);
  Object.assign(faults, { refuseGroups: loose ? 99 : 0, refuseTagWrites });
  await insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), left: 60, top: 90 });
  faults.refuseGroups = 0;
  for (const g of liveGroups(slide)) groupBoxFollowsMembers(g);
  return slide;
}

/** Every shape's name and place, to a point. */
const places = (slide: FakeSlide, by = 0) =>
  liveShapes(slide)
    .map((s) => `${s.name} ${Math.round(s.left - by)},${Math.round(s.top - by)}`)
    .sort();

/** The furthest a shape is from where the other slide has it; the circle of a pie, drawn of pieces, is short of round by under a point. */
function furthest(a: FakeSlide, b: FakeSlide): number {
  const [is, want] = [a, b].map((s) => liveShapes(s).sort((p, q) => `${p.name}`.localeCompare(`${q.name}`)));
  if (is.map((s) => s.name).join() !== want.map((s) => s.name).join()) return Infinity;
  return Math.max(...is.map((s, i) => Math.max(Math.abs(s.left - want[i].left), Math.abs(s.top - want[i].top))));
}

async function update(target: EditTarget, to: ChartConfig, pictureBase64?: string): Promise<unknown> {
  let said: unknown;
  const item = { scene: buildChart(to), target, opts: { tagData: JSON.stringify(to), pictureBase64 } };
  await updateChartsInSlides([item], (_i, e) => (said = e)).catch((e: unknown) => (said = e));
  return said;
}

/** Update to `to`, with the sync that writes for the `nth` time run by the host and never answered, and Stop pressed. */
async function stopped(slide: FakeSlide, to: ChartConfig, nth: number): Promise<void> {
  const { target } = (await listChartsInDeck()).charts[0];
  faults.writeFates = [{ nth, fate: "lands" }];
  const press = setTimeout(requestStop, 30);
  await update(target, to);
  clearTimeout(press);
  resetStop();
  faults.writeFates = [];
  installHost([slide], [], slide, () => true);
}

const next = async (cfg: ChartConfig, picture?: string) =>
  update((await listChartsInDeck()).charts[0].target, cfg, picture);

describe("a chart an update left part-way stays where it is", () => {
  for (const { kind, loose, edit } of CASES)
    for (const nth of [1, 2, 3, 4])
      it(`${kind}${loose ? ", loose" : ""}, stopped at write ${nth}`, async () => {
        const { from, to } = configs(kind, edit);
        for (const then of [to, from]) {
          const slide = await drawn(from, loose);
          await stopped(slide, to, nth);
          expect(await next(then)).toBeUndefined();
          expect(places(slide)).toEqual(places(await drawn(then, loose)));
          // And the corner the finishing write left is on record: one more edit does not walk either.
          installHost([slide], [], slide, () => true);
          expect(await next(to)).toBeUndefined();
          expect(places(slide)).toEqual(places(await drawn(to, loose)));
        }
      }, 60_000);

  /** Edits that move most of the shapes by one distance, as a drag does. */
  const larger: Edit = (v) => [(v[0] ?? 0) * 2.5 + 3, ...v.slice(1)];
  const MOVED: { kind: ChartConfig["kind"]; loose: boolean; to: (from: ChartConfig) => ChartConfig }[] = [
    { kind: "stacked", loose: false, to: () => configs("stacked", triple).to },
    { kind: "mekko", loose: false, to: () => configs("mekko", larger).to },
    { kind: "mekko", loose: true, to: () => configs("mekko", triple).to },
    { kind: "area", loose: false, to: () => configs("area", (v) => v.map((x) => (x ?? 0) * 1000)).to },
    { kind: "clustered", loose: false, to: (from) => ({ ...from, style: { ...from.style, fontSize: 14 } }) },
  ];
  for (const { kind, loose, to: edited } of MOVED)
    for (const nth of [1, 2, 4, 5, 8])
      it(`${kind}${loose ? ", loose" : ""}, stopped at write ${nth}: where it was, or where it was dragged since`, async () => {
        const { from } = configs(kind, triple);
        const to = edited(from);
        for (const by of [0, 40]) {
          const slide = await drawn(from, loose);
          await stopped(slide, to, nth);
          for (const s of liveShapes(slide)) {
            s.left += by;
            s.top += by;
          }
          expect(await next(to)).toBeUndefined();
          expect(places(slide, by), `dragged ${by}`).toEqual(places(await drawn(to, loose)));
        }
      }, 60_000);

  it.each(["heatmap", "tilemap"] as const)(
    "%s, resized since: from the corner it had",
    async (kind) => {
      const { from, to } = configs(kind, triple);
      const slide = await drawn(from, false);
      await stopped(slide, to, 1);
      for (const g of liveGroups(slide)) userResizes(g, 1.25, 1.25);
      expect(await next(to)).toBeUndefined();
      const corner = (s: FakeSlide) => [
        Math.round(Math.min(...liveShapes(s).map((x) => x.left))),
        Math.round(Math.min(...liveShapes(s).map((x) => x.top))),
      ];
      expect(corner(slide)).toEqual(corner(await drawn(to, false)));
    },
    60_000,
  );

  it("and a drag before the stopped write is kept, with no shape that stands", async () => {
    const { from } = configs("clustered", triple);
    const to: ChartConfig = { ...from, style: { ...from.style, fontSize: 14 } };
    const slide = await drawn(from, false);
    for (const s of liveShapes(slide)) {
      s.left += 40;
      s.top += 40;
    }
    await stopped(slide, to, 3);
    expect(await next(to)).toBeUndefined();
    expect(places(slide, 40)).toEqual(places(await drawn(to, false)));
  }, 60_000);

  const cornerOf = (s: FakeSlide) =>
    [(x: { left: number }) => x.left, (x: { top: number }) => x.top].map((at) =>
      Math.round(Math.min(...liveShapes(s).map((x) => at(x as unknown as { left: number; top: number })))),
    );

  it("copied since, with no group: the copy is drawn where the copy is", async () => {
    const { from, to } = configs("clustered", triple);
    const slide = await drawn(from, true);
    await stopped(slide, to, 1);
    const originals = new Set(liveShapes(slide));
    for (const s of originals) {
      const box = { left: s.left + 400, top: s.top, width: s.width, height: s.height };
      const c = Object.assign(makeShape(s.type, s.geo, box), { name: s.name, text: s.text });
      for (const [k, v] of s.tagStore) c.tagStore.set(k, v);
      slide.created.push(c);
    }
    const copy = (await listChartsInDeck()).charts.find((c) => c.target.left > 400)!;
    await update(copy.target, to);
    const fresh = liveShapes(slide).filter((s) => !originals.has(s));
    expect(Math.min(...fresh.map((s) => s.left))).toBeGreaterThan(400);
  }, 60_000);

  it.each(["brought to the front", "made taller by hand", "renamed"])(
    "one shape %s since: where it was",
    async (what) => {
      for (const kind of ["clustered", "waterfall", "stacked"] as const) {
        const { from, to } = configs(kind, triple);
        const slide = await drawn(from, false);
        await stopped(slide, to, 1);
        const members = liveGroups(slide)[0].grouped as FakeShape[];
        const bar = members.findIndex((m) => /^(seg|bar)-/.test(m.name ?? ""));
        if (what === "made taller by hand") members[bar].height *= 1.3;
        else if (what === "renamed") for (const m of members) m.name = `mine ${m.name}`;
        else members.push(...members.splice(bar, 1));
        expect(await next(to)).toBeUndefined();
        const [is, want] = [cornerOf(slide), cornerOf(await drawn(to, false))];
        expect(Math.max(...is.map((v, i) => Math.abs(v - want[i]))), kind).toBeLessThan(2);
      }
    },
    60_000,
  );

  const third: Edit = (v) => v.map((x, i) => (i === 1 ? (x ?? 0) * 3 + 7 : (x ?? 0) * 0.6));
  const STRETCHED = (["clustered", "waterfall", "mekko", "funnel"] as const).flatMap((kind) =>
    [1, 3, 4].flatMap((nth) => (["width", "height"] as const).map((side) => [kind, nth, side] as const)),
  );
  it.each(STRETCHED)(
    "%s, stopped at write %i, the shape it had written given another %s since: where it was",
    async (kind, nth, side) => {
      const { from, to } = configs(kind, larger);
      to.style = { ...to.style, fontSize: 12 };
      for (const then of [from, to, configs(kind, third).to]) {
        const slide = await drawn(from, false);
        await stopped(slide, to, nth);
        const [k] = /~(\d+)/.exec(slide.created.flatMap((s) => [...s.tagStore.values()]).join(" "))!.slice(1);
        const shape = (liveGroups(slide)[0].grouped as FakeShape[])[Number(k)];
        // By its far edge, or by its near one.
        if (nth === 3) shape[side === "width" ? "left" : "top"] -= then === to ? shape[side] * 0.3 : 0;
        shape[side] *= 1.3;
        expect(await next(then)).toBeUndefined();
        const [is, want] = [cornerOf(slide), cornerOf(await drawn(then, false))];
        expect(Math.max(...is.map((v, i) => Math.abs(v - want[i])))).toBeLessThan(2);
      }
    },
    60_000,
  );

  it.each([1, 2, 4])(
    "loose, stopped at write %i, made larger and moved since: near where it was put",
    async (nth) => {
      const { from, to } = configs("clustered", triple);
      const slide = await drawn(from, true);
      await stopped(slide, to, nth);
      const [left, top] = cornerOf(slide);
      for (const x of liveShapes(slide)) {
        x.left = left + 300 + (x.left - left) * 1.25;
        x.top = top + 100 + (x.top - top) * 1.25;
        x.width *= 1.25;
        x.height *= 1.25;
      }
      expect(await next(to)).toBeUndefined();
      const [is, want] = [cornerOf(slide), cornerOf(await drawn(to, true))];
      expect(Math.abs(is[0] - want[0] - 300)).toBeLessThan(75);
      expect(Math.abs(is[1] - want[1] - 100)).toBeLessThan(75);
    },
    60_000,
  );

  it.each(["clustered", "waterfall", "stacked"] as const)(
    "%s, drawn as a picture next: the picture stands in the chart's frame",
    async (kind) => {
      for (const nth of [1, 2, 3, 4]) {
        const { from, to } = configs(kind, triple);
        const slide = await drawn(from, false);
        await stopped(slide, to, nth);
        expect(await next(from, "iVBORw0KGgo=")).toBeUndefined();
        const picture = slide.created.filter((s) => !s.deleted).slice(-1)[0];
        expect([Math.round(picture.left), Math.round(picture.top)], `write ${nth}`).toEqual([60, 90]);
      }
    },
    60_000,
  );

  // With nothing else of the new size to go by, a near edge was taken for a far one: the chart jumped by what was added.
  const NEAR = (["mekko", "funnel"] as const).flatMap((kind) =>
    (["width", "height"] as const).map((side) => [kind, side] as const),
  );
  it.each(NEAR)(
    "%s, stopped at write 4, the shape it had written given another %s by its near edge since: where it was",
    async (kind, side) => {
      const { from, to } = configs(kind, larger);
      to.style = { ...to.style, fontSize: 12 };
      const slide = await drawn(from, false);
      await stopped(slide, to, 4);
      const [k] = /~(\d+)/.exec(slide.created.flatMap((s) => [...s.tagStore.values()]).join(" "))!.slice(1);
      const shape = (liveGroups(slide)[0].grouped as FakeShape[])[Number(k)];
      shape[side === "width" ? "left" : "top"] -= shape[side] * 0.3;
      shape[side] *= 1.3;
      expect(await next(from)).toBeUndefined();
      const [is, want] = [cornerOf(slide), cornerOf(await drawn(from, false))];
      expect(Math.max(...is.map((v, i) => Math.abs(v - want[i])))).toBeLessThan(2);
    },
    60_000,
  );

  const RESIZED = (["clustered", "waterfall", "stacked", "mekko", "stacked100", "butterfly"] as const).flatMap((kind) =>
    [1, 2, 3, 4, 5, 6, 7].map((nth) => [kind, nth] as const),
  );
  it.each(RESIZED)(
    "%s, stopped at write %i, resized and dragged since: where it was dragged",
    async (kind, nth) => {
      const { from, to } = configs(kind, larger);
      to.style = { ...to.style, fontSize: 12 };
      const slide = await drawn(from, false);
      await stopped(slide, to, nth);
      for (const g of liveGroups(slide)) userResizes(g, 1.25, 1.25);
      for (const x of liveShapes(slide)) {
        x.left += 300;
        x.top += 100;
      }
      expect(await next(to)).toBeUndefined();
      const [left, top] = cornerOf(await drawn(to, false));
      const [atLeft, atTop] = cornerOf(slide);
      expect(Math.abs(atLeft - left - 300)).toBeLessThan(12);
      expect(Math.abs(atTop - top - 100)).toBeLessThan(12);
    },
    60_000,
  );

  it.each(["heatmap", "waffle", "tilemap"] as const)(
    "%s with its title deleted since: where it was",
    async (kind) => {
      const from = { ...configs(kind, triple).from, title: "A title" };
      const to = JSON.parse(JSON.stringify(from)) as ChartConfig;
      to.data.series[0].values = to.data.series[0].values.map((v) => (v ?? 0) / 2);
      const slide = await drawn(from, false);
      await stopped(slide, to, 1);
      const title = liveShapes(slide).find((x) => x.name === "title")!;
      title.delete();
      expect(await next(to)).toBeUndefined();
      expect(places(slide)).toEqual(places(await drawn(to, false)));
    },
    60_000,
  );
});

it("a pie whose title was deleted by hand stays where it is", async () => {
  const from = { ...configs("pie", triple).from, title: "A title" };
  const slide = await drawn(from, false);
  liveShapes(slide)
    .find((x) => x.name === "title")!
    .delete();
  const to = { ...from, style: { ...from.style, fontSize: 14 } };
  expect(await next(to)).toBeUndefined();
  expect(furthest(slide, await drawn(to, false))).toBeLessThan(1);
});

describe("a chart whose origin was never written stays where it is", () => {
  const CHARTS: [ChartConfig["kind"], boolean, "a value" | "a font"][] = [
    ["clustered", false, "a value"],
    ["waterfall", false, "a value"],
    ["pie", false, "a font"],
    ["doughnut", false, "a font"],
    ["clustered", true, "a value"],
    ["clustered", true, "a font"],
    // The anchor of these is a piece of a wedge or of a ring.
    ["pie", true, "a font"],
    ["doughnut", true, "a font"],
    ["sunburst", true, "a font"],
    ["radar", true, "a font"],
  ];
  it.each(CHARTS)("%s, loose %s, an edit of %s", async (kind, loose, what) => {
    const { from, to: valued } = configs(kind, (v) => [(v[0] ?? 0) * 0.9, ...v.slice(1)]);
    const to = what === "a font" ? { ...from, style: { ...from.style, fontSize: 14 } } : valued;
    const slide = await drawn(from, loose);
    for (const x of slide.created) x.tagStore.delete(CHART_ORIGIN_TAG);
    for (const x of liveShapes(slide)) x.left += 40;
    expect(await next(to)).toBeUndefined();
    const want = await drawn(to, loose);
    for (const x of liveShapes(want)) x.left += 40;
    expect(furthest(slide, want)).toBeLessThan(1);
    expect(slide.created.some((x) => !x.deleted && x.tagStore.has(CHART_ORIGIN_TAG))).toBe(true);
  });

  it.each(["clustered", "waterfall", "tilemap"] as const)("%s with its title deleted since", async (kind) => {
    const { from, to } = configs(kind, (v) => [(v[0] ?? 0) * 0.9, ...v.slice(1)]);
    for (const c of [from, to]) c.title = "A title";
    const slide = await drawn(from, false);
    for (const x of slide.created) x.tagStore.delete(CHART_ORIGIN_TAG);
    liveShapes(slide)
      .find((x) => x.name === "title")!
      .delete();
    expect(await next(to)).toBeUndefined();
    expect(furthest(slide, await drawn(to, false))).toBeLessThan(1);
  });

  it.each([
    ["clustered", false],
    ["waterfall", false],
    ["pie", false],
    ["pie", true],
    ["mekko", true],
  ] as const)("%s, loose %s, its settings refused at first and written afterwards", async (kind, loose) => {
    const { from, to } = configs(kind, (v) => [(v[0] ?? 0) * 0.95, ...v.slice(1)]);
    const slide = await drawn(from, loose, 1);
    expect(slide.created.some((x) => x.tagStore.has(CHART_ORIGIN_TAG))).toBe(false);
    expect(await next(to)).toBeUndefined();
    expect(furthest(slide, await drawn(to, loose))).toBeLessThan(1);
  });
});
