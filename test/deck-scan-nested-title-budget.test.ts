// @vitest-environment jsdom
/**
 * A CHART FOUND INSIDE A USER GROUP IS CHARGED TO THE SCAN'S BUDGET, AND NAMED ONLY WHEN IT IS SMALL.
 *
 * `chartsInsideUserGroups` parsed every nested chart's config for its title (`JSON.parse`) with no total: twenty
 * groups holding a 31 MiB config each were 36.8 s of parsing, after which the scan refused anyway. A nested chart is
 * counted either way (`DeckScan.nested`), so the title is a courtesy: it is read only for a config under 64 KiB that
 * still fits `DECK_SCAN_CONFIG_BUDGET`. Counted by what was parsed, never by the clock.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { CHART_TAG, listChartsInDeck } from "../src/render/powerpoint";
import { DECK_SCAN_CONFIG_BUDGET, scanIsComplete } from "../src/render/deck-scan";
import { installHost, makeShape, makeSlide } from "./helpers/office-host";

afterEach(() => {
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
});

function configOf(bytes: number, title = "T"): string {
  const base = { kind: "pie", title, data: { categories: ["A"], series: [{ name: "S", values: [1] }] } };
  const room = bytes - JSON.stringify({ ...base, pad: "" }).length;
  return JSON.stringify({ ...base, pad: "a".repeat(room) });
}

function groupsOf(n: number, config: string) {
  const slide = makeSlide("s1");
  for (let i = 0; i < n; i++) {
    const member = makeShape("geometricShape", "rectangle", { left: 10, top: 10, width: 50, height: 50 });
    member.tagStore.set(CHART_TAG, config);
    const g = makeShape("group", undefined, { left: 10 + i, top: 10, width: 60, height: 60 });
    (g as unknown as { grouped: unknown[] }).grouped = [member];
    slide.created.push(g);
  }
  installHost([slide], [], slide);
}

/** How many times JSON.parse was handed a text of at least this many characters. */
function parsesOf(atLeast: number) {
  const real = JSON.parse;
  let n = 0;
  vi.spyOn(JSON, "parse").mockImplementation((text: string, reviver?: (k: string, v: unknown) => unknown) => {
    if (typeof text === "string" && text.length >= atLeast) n++;
    return real(text, reviver);
  });
  return () => n;
}

describe("nested charts and the scan's budget", () => {
  it("names a small nested chart by its title", async () => {
    groupsOf(2, configOf(2000, "Revenue"));
    const scan = await listChartsInDeck();
    expect(scan.nested).toEqual([
      { slide: 1, title: "Revenue" },
      { slide: 1, title: "Revenue" },
    ]);
    expect(scanIsComplete(scan)).toBe(false);
  });

  it("counts a huge nested chart without parsing it", async () => {
    groupsOf(4, configOf(30 * 1024 * 1024, "Big"));
    const parses = parsesOf(100 * 1024);
    const scan = await listChartsInDeck();
    expect(scan.nested).toHaveLength(4);
    expect(scan.nested.every((n) => n.title === undefined)).toBe(true);
    expect(parses(), "nested configs parsed").toBe(0);
  });

  it("stops naming nested charts once they have used the budget", async () => {
    const size = 60 * 1024;
    const fit = Math.floor(DECK_SCAN_CONFIG_BUDGET / size);
    groupsOf(fit + 40, configOf(size, "Mid"));
    const parses = parsesOf(size);
    const scan = await listChartsInDeck();
    expect(scan.nested).toHaveLength(fit + 40);
    expect(scan.nested.filter((n) => n.title).length).toBe(fit);
    expect(parses(), "nested configs parsed").toBe(fit);
  }, 120000);
});
