// @vitest-environment jsdom
import { afterAll, beforeEach, describe, expect, it, vi } from "vitest";
import type { ChartConfig } from "../src/core/types";
import { sameScaleTooLarge } from "../src/taskpane/same-scale";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * A CHART THAT COULD NEVER BE BUILT DOES NOT SPEND SAME SCALE'S BUDGET.
 *
 * One forged 4096 x 256 tag is refused by `buildStoredScene` alone and was skipped as "could not draw" while the rest
 * of the deck was rescaled. Charged at its raw estimate it made the whole deck refuse "Too many chart shapes".
 */
const host = { scan: null as unknown, redraws: [] as unknown[][] };

vi.mock("../src/render/powerpoint", async (importOriginal) => {
  const real = await importOriginal<typeof import("../src/render/powerpoint")>();
  return {
    ...real,
    updateChartsInSlides: async (items: unknown[]) => {
      // CHANGED: Same scale hands the renderer ONE CHART PER CALL (each in a context of its own), so the calls are gathered into the one list
      // this test reads: what it asserts is which charts were handed over, not how many calls it took.
      if (host.redraws.length) host.redraws[0].push(...items);
      else host.redraws.push([...items]);
      throw new Error("stop here");
    },
    listChartsInDeck: async () => host.scan,
  };
});
afterAll(async () => {
  await sleep(250);
});
beforeEach(() => {
  host.redraws = [];
});

const chart = (title: string, categories: number, series: number): ChartConfig => ({
  kind: "clustered",
  title,
  width: 400,
  height: 260,
  data: {
    categories: Array.from({ length: categories }, (_, i) => `c${i}`),
    series: Array.from({ length: series }, (_, k) => ({
      name: `s${k}`,
      values: Array.from({ length: categories }, (_, i) => (i + k) % 7),
    })),
  },
});
const small = (title: string) => chart(title, 3, 1);
const hostile = (title: string) => chart(title, 4096, 256);
const scanOf = (cfgs: ChartConfig[]) => ({
  charts: cfgs.map((c, i) => ({
    configJson: JSON.stringify(c),
    target: { slideId: "s1", shapeId: `a${i}`, left: 0, top: 0 },
  })),
  unread: 0,
  short: 0,
  tagsUnread: 0,
  slides: 1,
  nested: [],
});

describe("an unbuildable chart in the budget", () => {
  it("adds nothing to the total", () => {
    const forged = { cfg: hostile("HUGE") };
    expect(sameScaleTooLarge(Array.from({ length: 20 }, () => forged))).toBe(false);
  });

  it("is skipped as before and the other charts are still redrawn", async () => {
    host.scan = scanOf([small("A"), small("BB"), hostile("HUGE")]);
    installHost([makeSlide("s1")]);
    await bootPane();
    $("same-scale").click();
    for (let i = 0; i < 600 && (host.redraws[0]?.length ?? 0) < 2; i++) await sleep(10);
    expect($("host-note").textContent).not.toMatch(/Too many chart shapes/);
    expect(host.redraws, "the ordinary charts were redrawn").toHaveLength(1);
    expect(host.redraws[0]).toHaveLength(2);
  }, 60000);
});
