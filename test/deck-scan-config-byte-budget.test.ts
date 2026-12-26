// @vitest-environment jsdom
/**
 * A deck-wide chart scan holds at most a fixed number of bytes of config text.
 *
 * Every chart's config tag may be 32 MiB, and the scan used to keep every one it read: twenty
 * charts of about 30 MiB held 629 MB. Charts past the budget are left out and COUNTED, so the scan
 * is not complete and every caller that rescales "all the charts" refuses or says what it skipped.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { CHART_TAG, listChartsInDeck } from "../src/render/powerpoint";
import { DECK_SCAN_CONFIG_BUDGET, scanGap, scanIsComplete } from "../src/render/deck-scan";
import { faults, installHost, makeShape, makeSlide } from "./helpers/office-host";

afterEach(() => {
  vi.unstubAllGlobals();
  faults.refuseGroups = 0;
});

const MIB = 1024 * 1024;

function configOf(bytes: number): string {
  const base = {
    kind: "pie",
    width: 480,
    height: 300,
    data: { categories: ["A", "B"], series: [{ name: "S", values: [1, 2] }] },
  };
  const room = bytes - JSON.stringify({ ...base, pad: "" }).length;
  return JSON.stringify({ ...base, pad: "a".repeat(room) });
}

function deckOf(configs: string[]) {
  const slide = makeSlide("s1");
  installHost([slide], [], slide, (v) => v !== "1.8");
  for (const cfg of configs) {
    const s = makeShape("geometricShape", "rectangle", { left: 10, top: 10, width: 50, height: 50 });
    s.tagStore.set(CHART_TAG, cfg);
    slide.created.push(s);
  }
}

describe("the byte budget of a deck scan", () => {
  it("is 64 MiB", () => {
    expect(DECK_SCAN_CONFIG_BUDGET).toBe(64 * MIB);
  });

  it("holds the charts that fit and counts the ones past it, so the scan is not complete", async () => {
    const big = configOf(30 * MIB);
    deckOf([big, big, big]);
    const scan = await listChartsInDeck();
    const held = scan.charts.reduce((n, c) => n + c.configJson.length, 0);
    expect(held, `the scan holds ${Math.round(held / MIB)} MiB of config text`).toBeLessThanOrEqual(64 * MIB);
    expect(scan.charts).toHaveLength(2);
    expect(scan.overBudget).toBe(1);
    expect(scanIsComplete(scan)).toBe(false);
    expect(scanGap(scan)).toMatch(/1 chart is too large to read with the others .*, so it was left out/);
  });

  it("stops at the first chart that does not fit: a smaller one after it is left out too, so the order is predictable", async () => {
    deckOf([configOf(30 * MIB), configOf(30 * MIB), configOf(30 * MIB), configOf(1 * MIB)]);
    const scan = await listChartsInDeck();
    expect(scan.charts.map((c) => c.configJson.length)).toEqual([30 * MIB, 30 * MIB]);
    expect(scan.overBudget).toBe(2);
  });

  it("keeps every chart of a deck that fits, and the scan stays complete", async () => {
    const small = configOf(1 * MIB);
    deckOf([small, small, small, small]);
    const scan = await listChartsInDeck();
    expect(scan.charts).toHaveLength(4);
    expect(scan.overBudget ?? 0).toBe(0);
    expect(scanIsComplete(scan)).toBe(true);
  });
});
