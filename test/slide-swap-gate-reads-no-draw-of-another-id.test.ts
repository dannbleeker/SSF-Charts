// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { readFileSync, readdirSync, statSync } from "node:fs";
import { join } from "node:path";
import { buildChart, DEFAULT_SIZE } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { buildDeckBase64 } from "../src/render/pptx-deck";
import { slideSize } from "../src/render/slide-size";
import { CHART_DRAW_TAG } from "../src/render/chart-tags";
import {
  insertSceneIntoSlide,
  listChartsInDeck,
  slideHoldsOnlyChart,
  replaceSlideWithDeck,
} from "../src/render/powerpoint";
import { faults, installHost, makeSlide, tagValueLoads } from "./helpers/office-host";

afterEach(() => {
  vi.unstubAllGlobals();
  faults.refuseGroups = 0;
});

const A = {
  kind: "stacked",
  ...DEFAULT_SIZE,
  title: "A",
  data: { categories: ["A", "B"], series: [{ name: "S1", values: [3, 4] }] },
} as ChartConfig;
const PNG = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";
let N = 0;

async function hostileLoneChart() {
  const sid = "s" + ++N;
  const slide = makeSlide(sid);
  installHost([slide], [], slide);
  await insertSceneIntoSlide(buildChart(A), {
    slideId: sid,
    tagData: JSON.stringify(A),
    pictureBase64: PNG,
    left: 20,
    top: 20,
  });
  const [target] = (await listChartsInDeck()).charts.map((c) => c.target);
  const a = slide.created.find((s) => s.id === target.shapeId)!;
  // a co-author deleted the chart and added a lone PowerChart under another id with a huge draw value
  a.id = "someone-elses-id";
  a.tagStore.set(CHART_DRAW_TAG, "9".repeat(5000));
  return { sid, target };
}

describe("the slide-swap gate reads the lone chart's draw tag only when its id is the target's", () => {
  it("answers no without transferring the draw value when the lone chart has another id", async () => {
    const { sid, target } = await hostileLoneChart();
    expect(target.nonce).toBeTruthy();
    tagValueLoads.length = 0;
    expect(await slideHoldsOnlyChart(sid, target)).toBe(false);
    expect(tagValueLoads.filter((k) => k === CHART_DRAW_TAG)).toEqual([]);
  });

  it("answers no without a draw key read for a nonce-less target either", async () => {
    const { sid, target } = await hostileLoneChart();
    const bare = { shapeId: target.shapeId };
    tagValueLoads.length = 0;
    expect(await slideHoldsOnlyChart(sid, bare)).toBe(false);
    expect(tagValueLoads.filter((k) => k === CHART_DRAW_TAG)).toEqual([]);
  });

  it("a refused swap transfers no draw value at the gate or either recheck", async () => {
    const { sid, target } = await hostileLoneChart();
    const b64 = (
      await buildDeckBase64(
        [{ scene: buildChart(A), title: "Chart", configJson: JSON.stringify(A) }],
        await slideSize(),
      )
    ).base64;
    tagValueLoads.length = 0;
    expect(await replaceSlideWithDeck(sid, b64, target)).toBe("duplicated");
    expect(tagValueLoads.filter((k) => k === CHART_DRAW_TAG)).toEqual([]);
  }, 60000);
});

describe("rescueGroupAndTag is harness / demo only", () => {
  it("is imported only by the reconcile, demo and harness modules", () => {
    const allowed = new Set(["settle.ts", "deck-reconcile.ts"]);
    const walk = (dir: string): string[] =>
      readdirSync(dir).flatMap((f) => {
        const p = join(dir, f);
        return statSync(p).isDirectory() ? walk(p) : p.endsWith(".ts") ? [p] : [];
      });
    const users = walk("src")
      .filter((p) => readFileSync(p, "utf8").includes("rescueGroupAndTag"))
      .map((p) => p.split(/[\\/]/).pop()!)
      // comment-only mentions are fine; importers must be listed
      .filter((f) => !["reconcile.ts", "chart-tags.ts", "ooxml.ts"].includes(f));
    expect(users.filter((f) => !allowed.has(f))).toEqual([]);
    // and deck-reconcile is itself reached only from the demo and harness modules
    const reconcileUsers = walk("src")
      .filter((p) => /from "\.\.?\/(render\/)?deck-reconcile"/.test(readFileSync(p, "utf8")))
      .map((p) => p.split(/[\\/]/).pop()!);
    for (const f of reconcileUsers) expect(["demo-deck.ts", "harness-ui.ts", "powerpoint.ts"]).toContain(f);
  });
});
