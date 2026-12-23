// @vitest-environment jsdom
import { afterAll, beforeEach, describe, expect, it, vi } from "vitest";
import type { ChartConfig } from "../src/core/types";
import { MAX_PART_IDS } from "../src/render/chart-tags";
import { SAME_SCALE_NODE_BUDGET, sameScaleTooLarge } from "../src/taskpane/same-scale";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * Deck-wide Same Scale builds every chart's scene up front and keeps them all, in one synchronous run that Stop cannot
 * interrupt. Each chart and the settings read were bounded, their product was not: 400 legal 1000 x 20 charts took
 * 49.7 s and held 2 GB. A run whose charts together are past `SAME_SCALE_NODE_BUDGET` (by core's estimate) is refused
 * before any scene is built. Deterministic: it counts what is asked of the renderer, never the clock.
 */
const host = {
  scan: null as unknown,
  redraws: [] as unknown[][],
  builds: 0,
};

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
vi.mock("../src/render/scene-limit", async (importOriginal) => {
  const real = await importOriginal<typeof import("../src/render/scene-limit")>();
  return {
    ...real,
    buildStoredScene: (...args: Parameters<typeof real.buildStoredScene>) => {
      if (String(args[0]?.title).startsWith("SS-")) host.builds++;
      return real.buildStoredScene(...args);
    },
  };
});

afterAll(async () => {
  await sleep(250);
});
beforeEach(() => {
  host.redraws = [];
  host.builds = 0;
});

/** A legal clustered chart: 1000 x 20 estimates 172,840 nodes (it draws ~20,000), well under one chart's bound. */
const big = (title: string, categories = 1000, series = 20): ChartConfig => ({
  kind: "clustered",
  title,
  width: 400,
  height: 260,
  data: {
    categories: Array.from({ length: categories }, (_, i) => `c${i}`),
    series: Array.from({ length: series }, (_, k) => ({
      name: `s${k}`,
      values: Array.from({ length: categories }, (_, i) => (i * 7 + k) % 97),
    })),
  },
});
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
const noteText = () => $("host-note").textContent ?? "";
async function untilNote(re: RegExp) {
  for (let i = 0; i < 600 && !re.test(noteText()); i++) await sleep(10);
}

describe("Same scale over a deck past the node budget", () => {
  it("the budget is a multiple of one chart's bound", () => {
    expect(SAME_SCALE_NODE_BUDGET).toBe(16 * MAX_PART_IDS);
  });

  it("counts charts against the budget at the boundary", () => {
    const one = { cfg: big("x") };
    expect(sameScaleTooLarge(Array.from({ length: 12 }, () => one)), "12 x 172,840 fits").toBe(false);
    expect(sameScaleTooLarge(Array.from({ length: 13 }, () => one)), "13 x 172,840 does not").toBe(true);
    expect(sameScaleTooLarge([])).toBe(false);
  });

  it("refuses 14 large charts before building anything or touching the slides", async () => {
    host.scan = scanOf(Array.from({ length: 14 }, (_, i) => big(`SS-${i}`)));
    installHost([makeSlide("s1")]);
    await bootPane();
    $("same-scale").click();
    await untilNote(/Too many chart shapes/);
    expect(noteText()).toMatch(/Too many chart shapes for one Same scale — select fewer charts/);
    expect(noteText()).toMatch(/Nothing was changed/);
    expect(host.builds, "no scene was built").toBe(0);
    expect(host.redraws, "no chart was redrawn").toHaveLength(0);
  });

  it("still runs an ordinary deck: every chart is built and handed to the redraw", async () => {
    host.scan = scanOf(Array.from({ length: 6 }, (_, i) => big(`SS-${i}`, 12, 3)));
    installHost([makeSlide("s1")]);
    await bootPane();
    $("same-scale").click();
    await untilNote(/Failed/);
    expect(noteText()).not.toMatch(/Too many chart shapes/);
    expect(host.builds).toBe(6);
    expect(host.redraws).toHaveLength(1);
    expect(host.redraws[0]).toHaveLength(6);
  });
});
