/**
 * What a forged parts tag may cost. The tag is read out of a deck we did not
 * write, so its SIZE is as hostile as its content: a 45 MB tag used to cost five
 * seconds and 600 MB to parse, one host lookup was queued per listed id, and the
 * overlap check compared every neighbour against the whole list.
 *
 * The bounds are structural. A raw tag over MAX_PARTS_TAG_CHARS is not parsed at
 * all; a list is intersected with the ids ON THE SLIDE before any host lookup,
 * so the lookups are bounded by what the slide holds, not by what the tag says;
 * and the overlap check iterates the smaller of the two sets.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import {
  CHART_PARTS_TAG,
  CHART_TAG,
  insertSceneIntoSlide,
  listChartsInDeck,
  updateChartsInSlides,
} from "../src/render/powerpoint";
import { MAX_PARTS_TAG_CHARS, MAX_PART_IDS, partIdsOf } from "../src/render/chart-tags";
import { buildChart, DEFAULT_SIZE } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { installHost, makeSlide } from "./helpers/office-host";

afterEach(() => vi.unstubAllGlobals());

const config: ChartConfig = {
  kind: "stacked",
  ...DEFAULT_SIZE,
  data: {
    categories: ["A", "B"],
    series: [
      { name: "S1", values: [3, 4] },
      { name: "S2", values: [1, 2] },
    ],
  },
};

const tagOf = (value: string) => ({ value, isNullObject: false }) as never;

describe("the parts tag's size", () => {
  it("refuses a raw tag over the byte cap without parsing it", () => {
    // A million ids is ~10 MB of JSON: parsing it and building the Set took over a second.
    const raw = JSON.stringify(Array.from({ length: 1_000_000 }, (_, i) => "h" + i));
    expect(raw.length).toBeGreaterThan(MAX_PARTS_TAG_CHARS);
    const t0 = Date.now();
    const r = partIdsOf(tagOf(raw), "x");
    const ms = Date.now() - t0;
    expect(r).toBeUndefined();
    expect(ms).toBeLessThan(100);
  });

  it("still reads the largest list a slide can hold, ids of the host's real length", () => {
    // Host ids are small integers; the byte cap leaves 16 bytes for each of MAX_PART_IDS.
    expect(MAX_PARTS_TAG_CHARS).toBeGreaterThanOrEqual(MAX_PART_IDS * 16);
    const ids = Array.from({ length: 100_000 }, (_, i) => String(1000 + i));
    expect(partIdsOf(tagOf(JSON.stringify(ids)))!.length).toBe(100_000);
  });
});

async function oneChart(neighbours = 0) {
  const slide = makeSlide("s1");
  installHost([slide], [], slide, (v) => v !== "1.8");
  const scene = buildChart(config);
  await insertSceneIntoSlide(scene, { tagData: "cfgA" });
  const a = slide.created.find((s) => s.tagStore.get(CHART_TAG))!;
  for (let i = 0; i < neighbours; i++) await insertSceneIntoSlide(scene, { tagData: "cfg" + i });
  return { slide, scene, a };
}

describe("what an update does with a long list", () => {
  it("queues host lookups for the ids on the slide, not for the ids the tag lists", async () => {
    const { slide, scene, a } = await oneChart();
    const shapes = (slide as unknown as { shapes: { getItemOrNullObject(id: string): unknown } }).shapes;
    let lookups = 0;
    const orig = shapes.getItemOrNullObject.bind(shapes);
    shapes.getItemOrNullObject = (id: string) => {
      lookups++;
      return orig(id);
    };
    // 100,000 ids is inside the byte cap, so only the intersection can save the lookups.
    a.tagStore.set(CHART_PARTS_TAG, JSON.stringify(Array.from({ length: 100_000 }, (_, i) => "h" + i)));
    const found = (await listChartsInDeck()).charts.filter((c) => c.target.shapeId === a.id);
    lookups = 0;
    await updateChartsInSlides([{ scene, target: found[0].target, opts: { tagData: "cfgA" } }]);
    expect(lookups).toBeLessThan(slide.created.length * 3);
  }, 120000);

  it("does not grow with the list when many tagged neighbours are on the slide", async () => {
    const run = async (n: number) => {
      const { scene, a } = await oneChart(150);
      a.tagStore.set(CHART_PARTS_TAG, JSON.stringify(Array.from({ length: n }, (_, i) => "h" + i)));
      const found = (await listChartsInDeck()).charts.filter((c) => c.target.shapeId === a.id);
      const t0 = Date.now();
      await updateChartsInSlides([{ scene, target: found[0].target, opts: { tagData: "cfgA" } }]);
      return Date.now() - t0;
    };
    const small = await run(10);
    const big = await run(120_000);
    expect(big).toBeLessThan(small + 400);
  }, 300000);
});
