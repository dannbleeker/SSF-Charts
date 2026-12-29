// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { readFileSync } from "fs";
import { installHost, makeSlide } from "./helpers/office-host";
import type { FakeSlide } from "./helpers/office-host";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import type { EditTarget } from "../src/render/powerpoint";

/**
 * Whose chart a note is about, when the pane has gone on to another one: an automatic push that lands takes away a red note about
 * its own chart only; a push and a press that fail say the same things, and say which chart; and a press on selected charts is
 * for those charts, never for what is selected when its turn comes.
 */
type EditTargetLike = { slideId: string; shapeId: string; left: number; top: number; lost?: string };

const hold = vi.hoisted(() => ({
  /** Awaited before `updateChartInSlide` reaches the renderer. */
  updateGate: null as null | Promise<void>,
  /** When set, replaces the renderer's answer to `updateChartInSlide`. */
  updateAnswer: undefined as undefined | (() => unknown),
  /** When set, replaces the renderer's answer to `updateChartsInSlides` (given the real one). */
  batchAnswer: undefined as
    | undefined
    | ((items: { target: unknown }[], real: (items: unknown[]) => Promise<unknown[]>, offset: number) => unknown),
  /** How many charts earlier calls of the running action were asked about. */
  seen: 0,
  /** Every `updateChartInSlide` call, in the order the pane made it. */
  updates: [] as { target: EditTargetLike; tagData?: string }[],
  /** Every `updateChartsInSlides` batch. */
  batches: [] as { target: EditTargetLike; tagData?: string }[][],
  /** Every `insertSceneIntoSlide` call made after a test's own set-up. */
  inserts: [] as { tagData?: string; slideId?: string }[],
}));

vi.mock("../src/render/powerpoint", async (importOriginal) => {
  const real = await importOriginal<typeof import("../src/render/powerpoint")>();
  // One deck that would not be counted after the rebuilt slide was handed over.
  const maybe = () => (globalThis as { __maybeRebuilt?: boolean }).__maybeRebuilt;
  return {
    ...real,
    canInsertSlidesFromBase64: () => maybe() || real.canInsertSlidesFromBase64(),
    chartsOnSlide: async (...a: Parameters<typeof real.chartsOnSlide>) =>
      maybe() ? { complete: true, oldThere: false } : real.chartsOnSlide(...a),
    slideHoldsOnlyChart: async (...a: Parameters<typeof real.slideHoldsOnlyChart>) =>
      maybe() ? true : real.slideHoldsOnlyChart(...a),
    replaceSlideWithDeck: async (...a: Parameters<typeof real.replaceSlideWithDeck>) =>
      maybe() ? "unread" : real.replaceSlideWithDeck(...a),
    updateChartInSlide: async (scene: unknown, target: EditTargetLike, opts: { tagData?: string } = {}) => {
      hold.updates.push({ target, tagData: opts.tagData });
      if (hold.updateGate) await hold.updateGate;
      if (hold.updateAnswer) return hold.updateAnswer();
      return (real.updateChartInSlide as (...a: unknown[]) => unknown)(scene, target, opts);
    },
    updateChartsInSlides: async (
      items: { scene: unknown; target: EditTargetLike; opts?: { tagData?: string } }[],
      onFailed?: unknown,
    ) => {
      hold.batches.push(items.map((i) => ({ target: i.target, tagData: i.opts?.tagData })));
      const realBatch = (its: unknown[]) =>
        (real.updateChartsInSlides as (...a: unknown[]) => Promise<unknown[]>)(its, onFailed);
      // Same scale asks about ONE CHART PER CALL: `seen` is how many charts earlier calls of this action were asked about.
      const offset = hold.seen;
      hold.seen += items.length;
      if (hold.batchAnswer) return hold.batchAnswer(items, realBatch, offset);
      return realBatch(items);
    },
    insertSceneIntoSlide: async (
      scene: unknown,
      opts: { tagData?: string; slideId?: string } = {},
      onPhase?: unknown,
    ) => {
      hold.inserts.push({ tagData: opts.tagData, slideId: opts.slideId });
      return (real.insertSceneIntoSlide as (...a: unknown[]) => unknown)(scene, opts, onPhase);
    },
  };
});

const $ = <T extends HTMLElement>(id: string) => document.getElementById(id) as T;
const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms));

function gate(): { wait: Promise<void>; open: () => void } {
  let open!: () => void;
  const wait = new Promise<void>((r) => (open = r));
  return { wait, open };
}

async function until(what: string, cond: () => boolean, ms = 8000): Promise<void> {
  const end = Date.now() + ms;
  while (!cond()) {
    if (Date.now() > end)
      throw new Error(
        `timed out waiting for ${what} — the note read "${document.getElementById("host-note")?.textContent ?? ""}"`,
      );
    await sleep(5);
  }
}

const paneIdle = (): boolean =>
  !$<HTMLButtonElement>("insert").disabled &&
  $("host-note").className.indexOf("status-busy") < 0 &&
  $("status-stop").hasAttribute("hidden");
const idle = async (what = "the pane to go idle") => {
  await sleep(10);
  await until(what, paneIdle);
};
const noteText = (): string => $("host-note").textContent ?? "";

const cfgOf = (title: string, values: number[], extra: Partial<ChartConfig> = {}): ChartConfig => ({
  kind: "stacked",
  title,
  width: 400,
  height: 260,
  data: { categories: values.map((_, i) => `C${i}`), series: [{ name: "S", values }] },
  ...extra,
});

/** Live shapes carrying the chart config tag on one slide, with the config parsed. */
function chartsOn(slide: FakeSlide): { id: string; cfg: ChartConfig }[] {
  const tagged: { id: string; cfg: ChartConfig }[] = [];
  for (const s of slide.created) {
    const tag = s.deleted ? undefined : s.tagStore?.get("POWERCHART_CONFIG");
    if (tag) tagged.push({ id: s.id as string, cfg: JSON.parse(tag) as ChartConfig });
  }
  return tagged;
}
const liveShapes = (slide: FakeSlide) => slide.created.filter((s) => !s.deleted);

interface Deck {
  slides: FakeSlide[];
  ctx: ReturnType<typeof installHost>;
  /** The shape id each set-up chart landed as, in the order they were given. */
  ids: string[];
}

/**
 * A fake deck, with a chart drawn onto each named slide by the REAL renderer.
 * `tag` replaces the config the shape is tagged with — how a deck carrying a tag
 * that is not a chart (an agenda slide's, a hand-edited one) is made.
 */
async function deckWith(
  charts: { slide: string; cfg: ChartConfig; tag?: string }[],
  slideIds: string[],
): Promise<Deck> {
  const slides = slideIds.map((id) => makeSlide(id));
  const ctx = installHost(slides);
  const renderer = await import("../src/render/powerpoint");
  const ids: string[] = [];
  for (const c of charts) {
    const target = await renderer.insertSceneIntoSlide(buildChart(c.cfg), {
      tagData: c.tag ?? JSON.stringify(c.cfg),
      slideId: c.slide,
    });
    expect(target, `the set-up chart "${c.cfg.title}" did not land`).toBeTruthy();
    ids.push((target as EditTarget).shapeId);
  }
  hold.inserts.length = 0;
  return { slides, ctx, ids };
}

let selectionListener: (() => unknown) | null = null;

async function bootPane(): Promise<void> {
  const O = (globalThis as unknown as { Office: Record<string, any> }).Office;
  O.onReady = (cb: () => void) => cb();
  O.PlatformType = { OfficeOnline: "OfficeOnline", PC: "PC", Mac: "Mac" };
  O.context.displayLanguage = "en-US";
  O.context.diagnostics = { platform: "PC" };
  selectionListener = null;
  const orig = O.context.document.addHandlerAsync;
  O.context.document.addHandlerAsync = (type: string, h: () => unknown) => {
    selectionListener = h;
    return orig(type, h);
  };
  window.history.replaceState({}, "", "/taskpane.html");
  const parsed = new DOMParser().parseFromString(readFileSync("src/taskpane/taskpane.html", "utf8"), "text/html");
  parsed.querySelectorAll("script").forEach((s) => s.remove());
  document.body.innerHTML = parsed.body.innerHTML;
  vi.resetModules();
  const app = await import("../src/taskpane/app");
  await app.harnessReady;
  await sleep(20);
  expect(selectionListener, "the pane never registered its selection listener").toBeTypeOf("function");
}

function userSelects(deck: Deck, slide: string, shapeIds: string[]): void {
  (deck.ctx as unknown as { presentation: { setSelectedSlides(ids: string[]): void } }).presentation.setSelectedSlides([
    slide,
  ]);
  const on = deck.slides.find((s) => s.id === slide)!;
  on.setSelectedShapes(shapeIds);
  void selectionListener?.();
}

function typeTitle(text: string): void {
  const title = $("chart-title") as HTMLInputElement;
  title.value = text;
  title.dispatchEvent(new Event("input", { bubbles: true }));
}

async function loadSelected(title: string): Promise<void> {
  $("load-selection").click();
  await until(`"${title}" to load into the pane`, () => ($("chart-title") as HTMLInputElement).value === title);
  await sleep(5);
}

const tickAutoUpdate = (on = true) => {
  ($("auto-update") as HTMLInputElement).checked = on;
};

beforeEach(() => {
  hold.updateGate = null;
  hold.updateAnswer = undefined;
  hold.batchAnswer = undefined;
  hold.seen = 0;
  hold.updates.length = 0;
  hold.batches.length = 0;
  hold.inserts.length = 0;
  try {
    window.localStorage.clear();
  } catch {
    /* a jsdom without storage */
  }
});

afterEach(() => {
  const box = document.getElementById("auto-update") as HTMLInputElement | null;
  if (box) {
    box.checked = false;
    box.dispatchEvent(new Event("change"));
  }
  vi.unstubAllGlobals();
  vi.useRealTimers();
});

describe("a write that ends when the pane holds another chart", () => {
  type Deck2 = Awaited<ReturnType<typeof two>>;
  async function two() {
    const deck = await deckWith(
      [
        { slide: "s1", cfg: cfgOf("A", [1, 2, 3]) },
        { slide: "s2", cfg: cfgOf("B", [10, 20, 30]) },
      ],
      ["s1", "s2"],
    );
    await bootPane();
    userSelects(deck, "s1", [deck.ids[0]]);
    await loadSelected("A");
    await sleep(100);
    return deck;
  }
  const loadB = async (deck: Deck2) => {
    userSelects(deck, "s2", [deck.ids[1]]);
    await loadSelected("B");
  };
  const halfWritten = async () => {
    const { markMayNotMatch } = await import("../src/render/run-state");
    return () => markMayNotMatch(new Error("Stalled."), { slideId: "s1", state: "mixed", mayRemain: 0 });
  };
  const lost = () => ({ slideId: "s1", shapeId: "r", left: 1, top: 1, lost: "no-config" });

  it.each(["half written", "refused", "settings lost"])(
    "keeps the note about the chart that was left (%s) when a push of the next one lands",
    async (how) => {
      const deck = await two();
      const half = await halfWritten();
      tickAutoUpdate();
      hold.updateAnswer = () => {
        if (how === "settings lost") return lost();
        throw how === "refused" ? new Error("Boom.") : half();
      };
      typeTitle("A edited");
      await loadB(deck);
      await until("the push of A to be said", () => /edited before/.test(noteText()));
      const said = noteText();
      expect(/may no longer match its data/.test(said)).toBe(how === "half written");
      expect(said).not.toContain("Press Update chart again");
      hold.updateAnswer = undefined;
      typeTitle("B edited");
      await until("the push of B", () => chartsOn(deck.slides[1]).some((c) => c.cfg.title === "B edited"), 6000);
      await sleep(300);
      expect(noteText()).toBe(said);
    },
    30000,
  );

  it("sends the reader of a note about the chart that was left to that chart, not to Try again", async () => {
    const deck = await two();
    tickAutoUpdate();
    hold.updateAnswer = () => {
      throw new Error("InvalidParam passed to GetItem");
    };
    typeTitle("A edited");
    await loadB(deck);
    await until("the push of A to be said", () => /edited before/.test(noteText()));
    expect(noteText()).toContain("Select it on the slide and press Edit it, then Update chart.");
    expect(noteText()).not.toContain("Try again");
  }, 30000);

  it("says that a chart with nothing left to draw was not updated, when the pane has gone on to another", async () => {
    const deck = await two();
    tickAutoUpdate();
    const { state } = await import("../src/taskpane/pane-state");
    state.kind = "pie";
    state.sheet.cells = state.sheet.cells.map((row, r) => row.map((v, c) => (r && c ? "" : v)));
    typeTitle("A emptied");
    await loadB(deck);
    await sleep(300);
    expect(noteText()).toMatch(/^About the chart you edited before: Nothing to update/);
  }, 30000);

  it("keeps the note about a slide that may have been added when the next push lands", async () => {
    await two();
    tickAutoUpdate();
    const g = globalThis as { __maybeRebuilt?: boolean };
    g.__maybeRebuilt = true;
    hold.updateAnswer = () => {
      throw new Error("Boom.");
    };
    typeTitle("A edited");
    await until("the note", () => /look for a new one right after it/.test(noteText()), 6000);
    g.__maybeRebuilt = false;
    hold.updateAnswer = undefined;
    const before = hold.updates.length;
    typeTitle("A again");
    await until("the push", () => hold.updates.length > before, 6000);
    await sleep(500);
    expect(noteText()).toMatch(/look for a new one right after it/);
  }, 30000);

  it("takes the note away when the same chart is pushed whole", async () => {
    const deck = await two();
    tickAutoUpdate();
    hold.updateAnswer = () => {
      throw new Error("Boom.");
    };
    typeTitle("A edited");
    await until("the failure", () => /is as it was/.test(noteText()), 4000);
    hold.updateAnswer = undefined;
    typeTitle("A again");
    await until("the push", () => chartsOn(deck.slides[0]).some((c) => c.cfg.title === "A again"), 6000);
    await until("the note to go", () => !/is as it was/.test(noteText()));
  }, 30000);

  it("names the chart when a pressed Update fails, and does not send the reader to the other chart's button", async () => {
    const deck = await two();
    const half = await halfWritten();
    const g = gate();
    hold.updateGate = g.wait;
    hold.updateAnswer = () => {
      throw half();
    };
    typeTitle("A edited");
    $("insert").click();
    await until("the write", () => hold.updates.length === 1);
    await loadB(deck);
    g.open();
    await until("the failure", () => /Stalled/.test(noteText()));
    expect(noteText()).toMatch(/^About the chart you edited before: Failed: Stalled\./);
    expect(noteText()).toContain("Select it on the slide and press Edit it, then Update chart (or Undo).");
    expect(noteText()).not.toContain("Press Update chart again");
  }, 20000);

  it("a Stop of a push part-way says what a Stop of a press says", async () => {
    await two();
    const { asStopped } = await import("../src/render/powerpoint");
    const half = await halfWritten();
    tickAutoUpdate();
    const g = gate();
    hold.updateGate = g.wait;
    hold.updateAnswer = () => {
      throw asStopped(half());
    };
    typeTitle("A edited");
    await until("the write", () => hold.updates.length === 1, 4000);
    $("insert").click();
    await sleep(50);
    $("status-stop").click();
    g.open();
    await until("the Stop", () => /^Stopped/.test(noteText()));
    await idle();
    expect(noteText()).toMatch(/^Stopped part-way through the update: .*may no longer match its data/);
    expect(noteText().match(/Stopped/g)).toHaveLength(1);
  }, 20000);

  it.each(["same-scale-sel", "explode"])(
    "%s pressed on a chart that is then lost touches nothing else",
    async (button) => {
      const deck = await deckWith(
        [
          { slide: "s1", cfg: cfgOf("A1", [1, 2, 3]) },
          { slide: "s1", cfg: cfgOf("A2", [100, 2, 3]) },
          { slide: "s2", cfg: cfgOf("B1", [10, 20, 30]) },
          { slide: "s2", cfg: cfgOf("B2", [500, 2, 3]) },
        ],
        ["s1", "s2"],
      );
      await bootPane();
      userSelects(deck, "s1", [deck.ids[0]]);
      await loadSelected("A1");
      await sleep(100);
      tickAutoUpdate();
      const g = gate();
      hold.updateGate = g.wait;
      hold.updateAnswer = lost;
      typeTitle("A1 edited");
      await until("the write", () => hold.updates.length === 1, 4000);
      const one = button === "explode";
      userSelects(deck, "s1", one ? [deck.ids[0]] : [deck.ids[0], deck.ids[1]]);
      await sleep(50);
      $(button).click();
      await sleep(100);
      userSelects(deck, "s2", one ? [deck.ids[2]] : [deck.ids[2], deck.ids[3]]);
      await sleep(50);
      g.open();
      await until("the answer", () => /A chart you had selected could not be found again/.test(noteText()));
      await idle();
      expect(hold.batches).toEqual([]);
      expect(hold.updates).toHaveLength(1);
      expect(liveShapes(deck.slides[1]).map((s) => s.id)).toEqual(expect.arrayContaining([deck.ids[2], deck.ids[3]]));
    },
    30000,
  );
});
