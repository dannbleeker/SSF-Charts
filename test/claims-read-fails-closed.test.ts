// @vitest-environment jsdom
/**
 * The question "does another chart name these parts?" is answered closed, not open.
 *
 * `partsNamedByAnotherChart` used to catch any error in its reads (a refused sync, or
 * the batch deadline a slide full of heavy decoy tags can cause) and answer "nobody
 * else names these parts", and to skip a slide whose shapes the host would not list.
 * Both left `foreign` and `anchors` empty, so chart A's update treated chart B's
 * parts as its own and rewrote (in place) or deleted (redraw) them. An unanswered
 * question is not "nobody": every chart whose answer is missing keeps its parts.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import {
  CHART_PARTS_TAG,
  CHART_TAG,
  insertSceneIntoSlide,
  listChartsInDeck,
  updateChartsInSlides,
} from "../src/render/powerpoint";
import { buildChart, DEFAULT_SIZE } from "../src/core/chart";
import { onTrace, setTracing } from "../src/core/trace";
import type { ChartConfig } from "../src/core/types";
import { failSyncsOn, installHost, makeSlide, trips, unansweredShapeReads } from "./helpers/office-host";

afterEach(() => {
  vi.unstubAllGlobals();
  failSyncsOn.clear();
  unansweredShapeReads.clear();
  onTrace(undefined);
  setTracing(false);
});

const config = {
  kind: "stacked",
  ...DEFAULT_SIZE,
  data: {
    categories: ["A", "B"],
    series: [
      { name: "S1", values: [3, 4] },
      { name: "S2", values: [1, 2] },
    ],
  },
} as ChartConfig;
const cfg2 = {
  ...config,
  data: {
    ...config.data,
    series: [
      { name: "S1", values: [9, 1] },
      { name: "S2", values: [1, 8] },
    ],
  },
} as ChartConfig;
const geo = (s: { left: number; top: number; width: number; height: number }) =>
  [s.left, s.top, s.width, s.height].map((v) => Math.round(v * 100) / 100).join("/");

/**
 * B drawn loose, then A drawn beside it, with A's parts tag naming B's parts: the shape of a hostile
 * deck, and of any list whose owner cannot be told. Then A is updated, with a failure injected.
 */
async function run(failAt: number | null, redraw: boolean, silentRead = 0) {
  const slide = makeSlide("s1");
  installHost([slide], [], slide, (v) => v !== "1.8");
  const scene = buildChart(config);
  await insertSceneIntoSlide(scene, { tagData: JSON.stringify(config) });
  const nB = slide.created.length;
  const B = slide.created.slice(0, nB);
  const bAnchor = B.find((s) => s.tagStore.get(CHART_TAG))!;
  await insertSceneIntoSlide(scene, { tagData: JSON.stringify(config) });
  const aAnchor = slide.created.slice(nB).find((s) => s.tagStore.get(CHART_TAG))!;
  const bParts = B.filter((s) => s !== bAnchor);
  aAnchor.tagStore.set(CHART_PARTS_TAG, JSON.stringify(bParts.map((s) => s.id)));
  const found = (await listChartsInDeck()).charts.filter((c) => c.target.shapeId === aAnchor.id);
  const before = bParts.map(geo);
  const msgs: string[] = [];
  setTracing(true);
  onTrace((e) => msgs.push(e.message));
  if (failAt) failSyncsOn.add(trips.syncs + failAt);
  // The nth read of a slide's shapes from here on comes back unanswered: whichever of them is the claims read.
  let reads = 0;
  if (silentRead) unansweredShapeReads.has = () => ++reads === silentRead;
  const next = redraw ? ({ ...cfg2, kind: "clustered" } as ChartConfig) : cfg2;
  try {
    await updateChartsInSlides([
      { scene: buildChart(next), target: found[0].target, opts: { tagData: JSON.stringify(next) } },
    ]);
  } catch {
    /* a refused update is allowed to refuse */
  }
  failSyncsOn.clear();
  delete (unansweredShapeReads as { has?: unknown }).has;
  return {
    dead: bParts.filter((s) => s.deleted).length,
    moved: bParts.filter((s, i) => !s.deleted && geo(s) !== before[i]).length,
    n: bParts.length,
    askFailed: msgs.some((m) => /could not ask/.test(m)),
    unlisted: msgs.some((m) => /would not list/.test(m)),
  };
}

describe("a claims read that cannot be answered", () => {
  it.each([false, true])("control: undisturbed, B's parts are untouched (redraw=%s)", async (redraw) => {
    const r = await run(null, redraw);
    expect(r.dead + r.moved).toBe(0);
  });

  it.each([false, true])(
    "a refused sync inside the claims read leaves B's parts untouched (redraw=%s)",
    async (redraw) => {
      const hurt: string[] = [];
      let reached = 0;
      for (let k = 1; k <= 12; k++) {
        const r = await run(k, redraw);
        if (!r.askFailed) continue;
        reached++;
        if (r.dead + r.moved) hurt.push(`sync+${k}: deleted ${r.dead}, rewritten ${r.moved}, of ${r.n}`);
      }
      expect(reached, "no sync of the claims read was refused: the test did not reach it").toBeGreaterThan(0);
      expect(hurt).toEqual([]);
    },
    120000,
  );

  it.each([false, true])(
    "a slide the host will not list does not say 'nobody': B's parts are untouched (redraw=%s)",
    async (redraw) => {
      const hurt: string[] = [];
      let reached = 0;
      for (let n = 1; n <= 8; n++) {
        const r = await run(null, redraw, n);
        if (!r.unlisted) continue;
        reached++;
        if (r.dead + r.moved) hurt.push(`read ${n}: deleted ${r.dead}, rewritten ${r.moved}, of ${r.n}`);
      }
      expect(reached, "no read of the claims was silenced: the test did not reach it").toBeGreaterThan(0);
      expect(hurt).toEqual([]);
    },
  );
});
