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
import { settleTiming } from "../src/render/draw-first";
import { _setBatchTimeoutForTest } from "../src/render/host-timing";
import { groupBoxFollowsMembers, liveGroups, liveShapes, userResizes } from "./helpers/group-resize";
import { faults, installHost, makeSlide, type FakeSlide } from "./helpers/office-host";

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

async function drawn(cfg: ChartConfig, loose: boolean): Promise<FakeSlide> {
  const slide = makeSlide("s1");
  installHost([slide], [], slide, () => true);
  faults.refuseGroups = loose ? 99 : 0;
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

async function update(target: EditTarget, to: ChartConfig): Promise<unknown> {
  let said: unknown;
  const item = { scene: buildChart(to), target, opts: { tagData: JSON.stringify(to) } };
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

const next = async (cfg: ChartConfig) => update((await listChartsInDeck()).charts[0].target, cfg);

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
});
