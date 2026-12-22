// @vitest-environment jsdom
/**
 * A DECK SCAN'S BYTE BUDGET COUNTS THE PARTS LIST AS WELL AS THE CONFIG.
 *
 * `DECK_SCAN_CONFIG_BUDGET` charged only the config text, so a chart with a two-byte config and a 131,072-id parts tag
 * (1.3 MB) cost nothing against it, while `partIdsOf` parsed that list (about 106 ms) and the scan kept the array.
 * 64 MiB of budget then held no more than 50 such lists; a deck of hundreds held them all. The parts tag's length is
 * charged to the same budget. Counted by what the scan holds, never the clock.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { CHART_PARTS_TAG, CHART_TAG, listChartsInDeck } from "../src/render/powerpoint";
import { DECK_SCAN_CONFIG_BUDGET, scanIsComplete } from "../src/render/deck-scan";
import { installHost, makeShape, makeSlide } from "./helpers/office-host";

afterEach(() => {
  vi.unstubAllGlobals();
});

/** A flat list of 20,000 distinct 64-character ids, a legal parts list of 1.3 MB: the scan keeps every id it parses. */
const FULL_LIST = JSON.stringify(Array.from({ length: 20000 }, (_, i) => String(i).padStart(64, "x")));

function deckOf(charts: number, parts: string) {
  const slide = makeSlide("s1");
  installHost([slide], [], slide, (v) => v !== "1.8");
  for (let i = 0; i < charts; i++) {
    const s = makeShape("geometricShape", "rectangle", { left: 10, top: 10, width: 50, height: 50 });
    s.tagStore.set(CHART_TAG, "{}");
    s.tagStore.set(CHART_PARTS_TAG, parts);
    slide.created.push(s);
  }
}

describe("the deck scan's budget and the parts list", () => {
  it("stops reading parts lists at the budget and counts the charts left out", async () => {
    const fit = Math.floor(DECK_SCAN_CONFIG_BUDGET / (FULL_LIST.length + 2));
    deckOf(fit + 30, FULL_LIST);
    const scan = await listChartsInDeck();
    expect(scan.charts.length, "charts held").toBe(fit);
    const kept = scan.charts.reduce((n, c) => n + (c.target.partIds?.length ?? 0), 0);
    expect(kept, "ids the scan holds").toBe(fit * 20000);
    expect(scan.overBudget).toBe(30);
    expect(scanIsComplete(scan)).toBe(false);
  });

  it("charges nothing for a chart with no parts list, and keeps a deck that fits whole", async () => {
    deckOf(40, "");
    const scan = await listChartsInDeck();
    expect(scan.charts).toHaveLength(40);
    expect(scan.overBudget ?? 0).toBe(0);
    expect(scanIsComplete(scan)).toBe(true);
  });
});
