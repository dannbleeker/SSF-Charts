// @vitest-environment jsdom
/**
 * The parse of a slide's parts tags is budgeted in BYTES as well as ids.
 *
 * The budget counted ids named. A tag may be 2 MiB and name one id (the same id
 * over and over) or none (numbers), so 300 decoy shapes cost about 5 s of parsing
 * and spent none of the id budget. The tags of one slide are now read for
 * `MAX_CLAIM_BYTES_PER_SLIDE` in all; past it nothing more is parsed and the
 * slide counts as exhausted, which fails closed: its charts keep their parts.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart, DEFAULT_SIZE } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { buildClaimIndex, MAX_CLAIM_BYTES_PER_SLIDE } from "../src/render/parts-claims";
import {
  CHART_PARTS_TAG,
  CHART_TAG,
  insertSceneIntoSlide,
  listChartsInDeck,
  updateChartsInSlides,
} from "../src/render/powerpoint";
import { installHost, makeSlide } from "./helpers/office-host";

afterEach(() => vi.unstubAllGlobals());

const TWO_MIB = 2 * 1024 * 1024;

describe("the byte budget of a slide's parts tags", () => {
  it("300 decoy tags of 2 MiB are not all parsed, and the slide counts as exhausted", () => {
    let reads = 0;
    const decoys = Array.from({ length: 300 }, (_, i) => ({
      id: `d${i}`,
      bytes: () => TWO_MIB,
      read: () => {
        reads++;
        return ["1"];
      },
    }));
    const index = buildClaimIndex(decoys);
    expect(index.exhausted).toBe(true);
    expect(reads).toBeLessThanOrEqual(MAX_CLAIM_BYTES_PER_SLIDE / TWO_MIB);
  });

  it("ordinary tags are all read: a slide of a thousand small lists is not exhausted", () => {
    const shapes = Array.from({ length: 1000 }, (_, i) => ({
      id: `s${i}`,
      bytes: () => 200,
      read: () => [`a${i}`, `b${i}`],
    }));
    const index = buildClaimIndex(shapes);
    expect(index.exhausted).toBe(false);
    expect(index.size.size).toBe(1000);
  });

  it("a tag exactly at the budget is read, one byte over is not", () => {
    const at = buildClaimIndex([{ id: "x", bytes: () => MAX_CLAIM_BYTES_PER_SLIDE, read: () => ["1"] }]);
    expect(at.exhausted).toBe(false);
    const over = buildClaimIndex([{ id: "x", bytes: () => MAX_CLAIM_BYTES_PER_SLIDE + 1, read: () => ["1"] }]);
    expect(over.exhausted).toBe(true);
  });

  it("on a real slide, decoys that spend the byte budget leave another chart's parts alone", async () => {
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
    // B's own list stays honest, behind five tags that spend the whole slide's budget before it.
    const bytes = `[${'"1",'.repeat(TWO_MIB / 4 - 2)}"1"]`;
    expect(bytes.length).toBeLessThanOrEqual(131072 * 16);
    const found = (await listChartsInDeck()).charts.filter((c) => c.target.shapeId === aAnchor.id);
    const decoys = bParts.slice(0, 5);
    for (const d of decoys) d.tagStore.set(CHART_PARTS_TAG, bytes);
    const before = bParts.map((s) => `${s.left}/${s.top}`);
    const next = { ...config, kind: "clustered" } as ChartConfig;
    await updateChartsInSlides([
      { scene: buildChart(next), target: found[0].target, opts: { tagData: JSON.stringify(next) } },
    ]);
    expect(bParts.filter((s) => s.deleted).length, "B's parts were deleted").toBe(0);
    expect(bParts.map((s) => `${s.left}/${s.top}`)).toEqual(before);
  });
});
