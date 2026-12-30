// @vitest-environment jsdom
/**
 * THE SELECTION READS CHARGE THE SAME CONFIG BUDGET AS THE DECK SCAN.
 *
 * `listChartsInSelection` (Same Scale on a selection) held and parsed every selected shape's config and parts list
 * with no total, where the deck-wide read stops at `DECK_SCAN_CONFIG_BUDGET`: six 31 MiB configs were 9.6 s and 946 MB,
 * two hundred 2 MB parts lists 13 s and 1.3 GB.  Counted by what was held, parsed and asked, never by the clock.
 */
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { CHART_PARTS_TAG, CHART_TAG, listChartsInSelection } from "../src/render/powerpoint";
import { DECK_SCAN_CONFIG_BUDGET } from "../src/render/deck-scan";
import { installHost, makeShape, makeSlide } from "./helpers/office-host";
import { $, bootPane } from "./helpers/pane-boot";

beforeEach(() => {
  vi.resetModules();
});
afterEach(() => {
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
});

const MIB = 1024 * 1024;

function configOf(bytes: number): string {
  const base = {
    kind: "pie",
    width: 480,
    height: 300,
    data: { categories: ["A"], series: [{ name: "S", values: [1] }] },
  };
  const room = bytes - JSON.stringify({ ...base, pad: "" }).length;
  return JSON.stringify({ ...base, pad: "a".repeat(room) });
}

/** A legal parts list of 1.3 MB: 20,000 distinct 64-character ids. */
const FULL_LIST = JSON.stringify(Array.from({ length: 20000 }, (_, i) => String(i).padStart(64, "x")));

function selectionOf(n: number, config: string, parts?: string) {
  const slide = makeSlide("s1");
  const shapes = [];
  for (let i = 0; i < n; i++) {
    const s = makeShape("geometricShape", "rectangle", { left: 10 + i, top: 10, width: 50, height: 50 });
    s.tagStore.set(CHART_TAG, config);
    if (parts) s.tagStore.set(CHART_PARTS_TAG, parts);
    slide.created.push(s);
    shapes.push(s);
  }
  installHost([slide], shapes, slide, (v) => v !== "1.8");
  return shapes;
}

/** How many times JSON.parse was handed a text of at least this many characters. */
function bigParses(atLeast: number) {
  const real = JSON.parse;
  let n = 0;
  vi.spyOn(JSON, "parse").mockImplementation((text: string, reviver?: (k: string, v: unknown) => unknown) => {
    if (typeof text === "string" && text.length >= atLeast) n++;
    return real(text, reviver);
  });
  return () => n;
}

describe("the selection read's config budget", () => {
  it("holds the charts that fit and counts the rest, at the deck scan's budget", async () => {
    const big = configOf(30 * MIB);
    selectionOf(4, big);
    const res = await listChartsInSelection();
    const held = res.charts.reduce((n, c) => n + c.configJson.length, 0);
    expect(held).toBeLessThanOrEqual(DECK_SCAN_CONFIG_BUDGET);
    expect(res.charts).toHaveLength(2);
    expect(res.overBudget).toBe(2);
  });

  it("stops at the first chart that does not fit: a smaller one after it is left out too", async () => {
    const [a, b, c, d] = [configOf(30 * MIB), configOf(30 * MIB), configOf(30 * MIB), configOf(MIB)];
    const shapes = selectionOf(4, a);
    shapes[1].tagStore.set(CHART_TAG, b);
    shapes[2].tagStore.set(CHART_TAG, c);
    shapes[3].tagStore.set(CHART_TAG, d);
    const res = await listChartsInSelection();
    expect(res.charts).toHaveLength(2);
    expect(res.overBudget).toBe(2);
  });

  it("charges the parts list and parses none past the budget", async () => {
    const fit = Math.floor(DECK_SCAN_CONFIG_BUDGET / (FULL_LIST.length + 2));
    selectionOf(fit + 25, "{}", FULL_LIST);
    const parses = bigParses(FULL_LIST.length);
    const res = await listChartsInSelection();
    expect(res.charts).toHaveLength(fit);
    expect(res.overBudget).toBe(25);
    expect(parses(), "parts lists parsed").toBe(fit);
  });

  it("keeps a selection that fits whole", async () => {
    selectionOf(5, configOf(MIB));
    const res = await listChartsInSelection();
    expect(res.charts).toHaveLength(5);
    expect(res.overBudget).toBe(0);
  });

  it("Same Scale on a selection refuses a selection past it, parses none of it, and changes nothing", async () => {
    selectionOf(3, configOf(30 * MIB));
    await bootPane();
    const SS = await import("../src/taskpane/same-scale");
    const parses = bigParses(MIB);
    await SS.doSameScale("selection");
    expect($("host-note")?.textContent ?? "").toMatch(/1 of the selected charts is too large.*Nothing was changed/);
    expect(parses(), "configs parsed").toBe(0);
  });

  it("Same Scale on one chart too large on its own names that chart, not a smaller selection", async () => {
    selectionOf(1, configOf(65 * MIB));
    await bootPane();
    const SS = await import("../src/taskpane/same-scale");
    await SS.doSameScale("selection");
    expect($("host-note")?.textContent ?? "").toMatch(/The selected chart is too large to read/);
  });
});
