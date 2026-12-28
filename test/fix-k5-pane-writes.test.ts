// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { readFileSync } from "fs";
import { faults, installHost, makeSlide } from "./helpers/office-host";
import type { FakeSlide } from "./helpers/office-host";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import type { EditTarget } from "../src/render/powerpoint";

/**
 * THE THIRD BUG HUNT, STREAM k5 — the pane's writes to the slide: what Auto-update
 * pushes, what a queued Update does when its chart is lost, and what Same Scale
 * does to the chart the pane holds and to a chart it cannot read.
 *
 * Built the way `fix-p1-write-races.test.ts` is, and for the same reason: each of
 * these is a question about WHICH chart a write landed on, and a double that hands
 * back whatever the test says cannot answer it. The REAL renderer runs on the fake
 * host; only the three entry points a test has to hold open or answer are wrapped.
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
  return {
    ...real,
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

function redrawnTargets(slideId: string): () => EditTargetLike {
  let n = 0;
  return () => ({ slideId, shapeId: `redrawn-${++n}`, left: 10, top: 20 });
}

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

/* ─────────────────────────────── r3-30 ───────────────────────────────────────── */

describe("opening a chart is not an edit: Auto-update does not write it back (r3-30)", () => {
  it("leaves the slide alone after 'Edit selected chart', whatever the box said before the load", async () => {
    const deck = await deckWith([{ slide: "s1", cfg: cfgOf("Opened not edited", [1, 2, 3]) }], ["s1"]);
    await bootPane();
    // Ticked BEFORE the load, which is the order that armed it: the load's own
    // debounced render was the push.
    tickAutoUpdate();
    userSelects(deck, "s1", [deck.ids[0]]);
    await loadSelected("Opened not edited");
    await sleep(1400);
    expect(hold.updates, "opening the chart wrote it back to the slide").toHaveLength(0);
    expect($("insert").textContent, "set-up: the chart is open for editing").toBe("Update chart");
  });

  it("does not recolour a chart whose stored config has no style when a browser style file exists", async () => {
    const deck = await deckWith([{ slide: "s1", cfg: cfgOf("Stored plain", [1, 2, 3]) }], ["s1"]);
    window.localStorage.setItem(
      "ssf-charts-style",
      JSON.stringify({ palette: ["#112233", "#445566"], fontFamily: "Georgia" }),
    );
    await bootPane();
    tickAutoUpdate();
    userSelects(deck, "s1", [deck.ids[0]]);
    await loadSelected("Stored plain");
    await sleep(1400);
    expect(hold.updates, "the style file was pushed onto a chart nobody edited").toHaveLength(0);
    expect(chartsOn(deck.slides[0])[0].cfg.style, "the stored config gained a style").toBeUndefined();
  });

  it("still pushes the first real edit after a load", async () => {
    const deck = await deckWith([{ slide: "s1", cfg: cfgOf("A", [1, 2, 3]) }], ["s1"]);
    await bootPane();
    tickAutoUpdate();
    userSelects(deck, "s1", [deck.ids[0]]);
    await loadSelected("A");
    await sleep(400);
    expect(hold.updates).toHaveLength(0);
    typeTitle("A edited");
    await until("the edit to reach the slide", () => hold.updates.length === 1, 4000);
    expect(JSON.parse(hold.updates[0].tagData!).title).toBe("A edited");
    await idle("the update to finish");
  });

  it("pushes an edit still waiting to the chart it was made in, never to the one loaded since", async () => {
    const deck = await deckWith(
      [
        { slide: "s1", cfg: cfgOf("A", [1, 2, 3]) },
        { slide: "s2", cfg: cfgOf("B", [10, 20, 30]) },
      ],
      ["s1", "s2"],
    );
    await bootPane();
    tickAutoUpdate();
    userSelects(deck, "s1", [deck.ids[0]]);
    await loadSelected("A");
    await sleep(100);
    typeTitle("A edited, not yet pushed");
    userSelects(deck, "s2", [deck.ids[1]]);
    await loadSelected("B");
    await sleep(1400);
    expect(hold.updates, "A's edit was lost, or pushed twice").toHaveLength(1);
    expect(JSON.parse(hold.updates[0].tagData!).title).toBe("A edited, not yet pushed");
    expect(hold.updates[0].target.shapeId, "a pending push of A's edit went out against B").toBe(deck.ids[0]);
  });
});

describe("what an update says of a chart the pane has left", () => {
  it("names that chart, not the one in the pane", async () => {
    const cfgs = [
      { slide: "s1", cfg: cfgOf("A", [1, 2, 3]) },
      { slide: "s2", cfg: cfgOf("B", [10, 20, 30]) },
    ];
    const deck = await deckWith(cfgs, ["s1", "s2"]);
    await bootPane();
    tickAutoUpdate();
    userSelects(deck, "s1", [deck.ids[0]]);
    await loadSelected("A");
    await sleep(100);
    hold.updateAnswer = () => ({ slideId: "s1", shapeId: "redrawn", left: 10, top: 20, lost: "no-config" });
    typeTitle("A edited");
    userSelects(deck, "s2", [deck.ids[1]]);
    await loadSelected("B");
    await until("the note", () => /would not save the chart's settings/.test(noteText()));
    expect(noteText()).toMatch(/^About the chart you edited before: /);
  });
});

/* ─────────────────────────────── r3-35 ───────────────────────────────────────── */

describe("a clicked Update that waited behind a write which lost the chart is not an Insert (r3-35)", () => {
  async function updateQueuedBehindAutoUpdate() {
    const deck = await deckWith([{ slide: "s1", cfg: cfgOf("A", [1, 2, 3]) }], ["s1"]);
    await bootPane();
    userSelects(deck, "s1", [deck.ids[0]]);
    await loadSelected("A");
    await sleep(150);
    tickAutoUpdate();
    const slow = gate();
    hold.updateGate = slow.wait;
    typeTitle("first edit");
    await until("the auto-update to start writing", () => hold.updates.length === 1, 4000);
    expect($<HTMLButtonElement>("insert").disabled, "set-up: the Update button is live during an auto-update").toBe(
      false,
    );
    typeTitle("second edit");
    $("insert").click();
    await sleep(200);
    return { deck, slow };
  }

  it("inserts nothing when the write ahead of it ends by losing the chart's settings", async () => {
    const { deck, slow } = await updateQueuedBehindAutoUpdate();
    hold.updateAnswer = () => ({ slideId: "s1", shapeId: "redrawn", left: 10, top: 20, lost: "no-config" });
    hold.updateGate = null;
    slow.open();
    await idle("both writes to finish");
    expect(hold.updates, "the clicked Update was written as an update after the target was lost").toHaveLength(1);
    expect(hold.inserts, "the clicked Update became a brand-new Insert").toHaveLength(0);
    expect(liveShapes(deck.slides[0]).length, "a second copy of the chart is on the slide").toBeLessThan(20);
    expect(noteText(), "the note the first write left was overwritten").toMatch(/would not save the chart's settings/);
    expect($("insert").textContent).toBe("Insert into slide");
  });

  it("inserts nothing when the write ahead of it finds the chart gone", async () => {
    const { deck, slow } = await updateQueuedBehindAutoUpdate();
    // Gone with everything it was drawn with; an ungrouped chart's shapes would be said to be still there.
    for (const s of liveShapes(deck.slides[0])) s.deleted = true;
    hold.updateAnswer = () => null;
    hold.updateGate = null;
    slow.open();
    await idle("both writes to finish");
    expect(hold.inserts).toHaveLength(0);
    expect(noteText()).toMatch(/no longer on the slide/);
  });

  it("still writes the clicked Update to the target the write ahead returned when that write went well", async () => {
    const { slow } = await updateQueuedBehindAutoUpdate();
    hold.updateAnswer = redrawnTargets("s1");
    hold.updateGate = null;
    slow.open();
    await until("the clicked update to go out", () => hold.updates.length >= 2, 4000);
    expect(hold.updates[1].target.shapeId).toBe("redrawn-1");
    expect(JSON.parse(hold.updates[1].tagData!).title).toBe("second edit");
    await idle("the clicked update to finish");
    expect(hold.inserts).toHaveLength(0);
  });

  it("is still an Insert when there was no chart to update when the button was pressed", async () => {
    await deckWith([], ["s1"]);
    await bootPane();
    expect($("insert").textContent).toBe("Insert into slide");
    $("insert").click();
    await until("the insert to reach the renderer", () => hold.inserts.length === 1, 4000);
    await idle("the insert to finish");
  });
});

/* ─────────────────────────────── r3-36 ───────────────────────────────────────── */

describe("Same Scale that reaches only some charts leaves the pane on a live target (r3-36)", () => {
  /**
   * The real batch, with the charts NOT on `keep` handed over naming a shape the
   * slide does not answer for — the host declining the rest, inside the renderer.
   * Leaving them out of the items instead hides them from it, and its per-chart
   * answer (`UpdatedTargets.perItem`) is then about fewer charts than the pane asked.
   */
  const reachOnly =
    (keep: string[]) => (items: { target: unknown }[], real: (items: unknown[]) => Promise<unknown[]>) =>
      real(
        items.map((i) =>
          keep.includes((i.target as EditTargetLike).slideId)
            ? i
            : { ...i, target: { ...(i.target as object), shapeId: "no-such-shape" } },
        ),
      );

  async function threeCharts() {
    const deck = await deckWith(
      [
        { slide: "s1", cfg: cfgOf("A", [1, 2, 3]) },
        { slide: "s2", cfg: cfgOf("B", [10, 20, 30]) },
        { slide: "s3", cfg: cfgOf("C", [5, 10, 15]) },
      ],
      ["s1", "s2", "s3"],
    );
    await bootPane();
    userSelects(deck, "s1", [deck.ids[0]]);
    await loadSelected("A");
    return deck;
  }

  it("follows the chart to its new shape when ANOTHER chart was the one the host dropped", async () => {
    const deck = await threeCharts();
    const [s1] = deck.slides;
    hold.batchAnswer = reachOnly(["s1", "s2"]);
    $("same-scale").click();
    await idle("Same Scale to finish");
    expect(noteText()).toMatch(/Same scale reached 2 of 3 charts/);
    const redrawn = chartsOn(s1);
    expect(redrawn, "set-up: this rescale is meant to redraw A under a new id").toHaveLength(1);
    expect(redrawn[0].id).not.toBe(deck.ids[0]);

    typeTitle("A edited");
    $("insert").click();
    await idle("the update to finish");
    expect(noteText(), "the pane kept the dead id of the chart Same Scale redrew").toBe("Done.");
    expect($("insert").textContent).toBe("Update chart");
    expect(chartsOn(s1).map((c) => c.cfg.title)).toEqual(["A edited"]);
    expect(hold.inserts, "a second copy of A was put on the slide").toHaveLength(0);
  });

  it("follows it when the dropped chart is the one on a slide the user deleted mid-run", async () => {
    const deck = await threeCharts();
    hold.batchAnswer = async (items, real) => {
      deck.slides[2].created.forEach((s) => ((s as { deleted?: boolean }).deleted = true));
      return real(items);
    };
    $("same-scale").click();
    await idle("Same Scale to finish");
    typeTitle("A edited");
    $("insert").click();
    await idle("the update to finish");
    expect(noteText()).toBe("Done.");
    expect(chartsOn(deck.slides[0]).map((c) => c.cfg.title)).toEqual(["A edited"]);
  });

  it("leaves the pane alone when its own chart was the one that was not reached", async () => {
    const deck = await threeCharts();
    hold.batchAnswer = reachOnly(["s2", "s3"]);
    $("same-scale").click();
    await idle("Same Scale to finish");
    expect(noteText()).toMatch(/Same scale reached 2 of 3 charts/);
    expect(noteText(), "the pane was blamed for a chart that was never touched").not.toMatch(/open in this pane/);
    expect(chartsOn(deck.slides[0])[0].id, "set-up: A was not redrawn").toBe(deck.ids[0]);
    typeTitle("A edited");
    $("insert").click();
    await idle("the update to finish");
    expect(noteText()).toBe("Done.");
    expect(chartsOn(deck.slides[0]).map((c) => c.cfg.title)).toEqual(["A edited"]);
  });

  it("tells which of two charts on the pane's slide came back, so the pane is not left guessing", async () => {
    // This was "says so when it cannot tell": the renderer's list could not say
    // which of the two it had dropped. Its per-chart answer can (fix-m3 has the
    // whole matrix), so the pane's chart is left alone without a word about it.
    const deck = await deckWith(
      [
        { slide: "s1", cfg: cfgOf("A", [1, 2, 3]) },
        { slide: "s1", cfg: cfgOf("A2", [4, 5, 6]) },
        { slide: "s2", cfg: cfgOf("B", [10, 20, 30]) },
      ],
      ["s1", "s2"],
    );
    await bootPane();
    userSelects(deck, "s1", [deck.ids[0]]);
    await loadSelected("A");
    // Of the two on s1 the host answers for one (A2), and for B.
    hold.batchAnswer = (items, real, offset) =>
      real(
        items.map((it, i) =>
          offset + i === 0 ? { ...it, target: { ...(it.target as object), shapeId: "no-such-shape" } } : it,
        ),
      );
    $("same-scale").click();
    await idle("Same Scale to finish");
    expect(noteText()).toMatch(/Same scale reached 2 of 3 charts/);
    expect(noteText(), "the pane was blamed for a chart that was never touched").not.toMatch(/open in this pane/);
    typeTitle("A edited");
    $("insert").click();
    await idle("the update to finish");
    expect(noteText()).toBe("Done.");
    expect(chartsOn(deck.slides[0]).find((c) => c.cfg.title === "A edited")?.id).toBe(deck.ids[0]);
  });
});

/* ─────────────────────────────── r3-12 ───────────────────────────────────────── */

describe("Same scale (deck) leaves out a chart whose config cannot be built and does the rest (r3-12)", () => {
  const AGENDA = JSON.stringify({ kind: "agenda", chapters: ["Context", "Findings", "Recommendation"], highlight: 1 });

  it("skips the skill's agenda slide, rescales the two charts, and names what it skipped", async () => {
    const deck = await deckWith(
      [
        { slide: "s1", cfg: cfgOf("A", [1, 2, 3]) },
        { slide: "s2", cfg: cfgOf("B", [10, 20, 30]) },
        { slide: "s3", cfg: cfgOf("agenda stand-in", [1]), tag: AGENDA },
      ],
      ["s1", "s2", "s3"],
    );
    await bootPane();
    $("same-scale").click();
    await idle("Same Scale to finish");
    // CHANGED: one chart per call, so the charts handed over are the calls' together.
    expect(hold.batches, "Same Scale stopped before it rescaled anything").toHaveLength(2);
    expect(hold.batches.flat(), "the agenda tag was handed to the renderer as a chart").toHaveLength(2);
    expect(noteText()).toMatch(/Same scale applied to 2 charts \(max 30\)/);
    expect(noteText(), "the skipped chart was not named").toMatch(
      /Skipped 1 chart it could not read — kind "agenda"\./,
    );
    expect($("host-note").className, "work that did not happen was reported in green").toContain("status-err");
    expect(chartsOn(deck.slides[0])[0].cfg.scale, "A was not rescaled").toEqual({ max: 30, autoMax: 30 });
    expect(chartsOn(deck.slides[1])[0].cfg.scale).toEqual({ max: 30, autoMax: 30 });
  });

  it("skips a tag that is not JSON and one that is null, naming them as unreadable", async () => {
    await deckWith(
      [
        { slide: "s1", cfg: cfgOf("A", [1, 2, 3]) },
        { slide: "s2", cfg: cfgOf("B", [10, 20, 30]) },
        { slide: "s3", cfg: cfgOf("x", [1]), tag: "{not json" },
        { slide: "s4", cfg: cfgOf("y", [1]), tag: "null" },
      ],
      ["s1", "s2", "s3", "s4"],
    );
    await bootPane();
    $("same-scale").click();
    await idle("Same Scale to finish");
    expect(hold.batches).toHaveLength(2);
    expect(hold.batches.flat()).toHaveLength(2);
    expect(noteText()).toMatch(/Same scale applied to 2 charts/);
    expect(noteText()).toMatch(/Skipped 2 charts it could not read — an unreadable chart ×2\./);
  });

  it("says what it skipped when too few charts are left to share a scale", async () => {
    await deckWith(
      [
        { slide: "s1", cfg: cfgOf("A", [1, 2, 3]) },
        { slide: "s2", cfg: cfgOf("agenda stand-in", [1]), tag: AGENDA },
      ],
      ["s1", "s2"],
    );
    await bootPane();
    $("same-scale").click();
    await idle("Same Scale to finish");
    expect(hold.batches).toHaveLength(0);
    expect(noteText()).toMatch(/Same scale needs at least two charts in the deck that can share an axis\./);
    expect(noteText()).toMatch(/Skipped 1 chart it could not read — kind "agenda"\./);
  });

  it("still passes over a chart with no value axis without a word", async () => {
    await deckWith(
      [
        { slide: "s1", cfg: cfgOf("A", [1, 2, 3]) },
        { slide: "s2", cfg: cfgOf("B", [10, 20, 30]) },
        { slide: "s3", cfg: cfgOf("C", [5, 5, 5], { kind: "pie" }) },
      ],
      ["s1", "s2", "s3"],
    );
    await bootPane();
    $("same-scale").click();
    await idle("Same Scale to finish");
    expect(noteText()).toBe("Same scale applied to 2 charts (max 30).");
  });
});

/* ─────────────── a chart that came back without its config ─────────────── */

/**
 * The renderer marks a chart it drew but could not tag `lost: "no-config"`, and
 * that chart is no longer an SSF chart: nothing finds it again, and clicking it
 * says so. The single-chart paths treat that as the error it is. Same Scale and
 * the JSON batch counted it as a success and said so in green, which is how the
 * 2026-08-06 round's four untagged charts would have read to a person.
 */
describe("a chart that came back without its config is not a success", () => {
  afterEach(() => {
    faults.refuseTagWrites = 0;
  });

  it("Same Scale says which charts lost their settings, in red", async () => {
    await deckWith(
      [
        { slide: "s1", cfg: cfgOf("A", [1, 2, 3]) },
        { slide: "s2", cfg: cfgOf("B", [10, 20, 30]) },
      ],
      ["s1", "s2"],
    );
    await bootPane();
    faults.refuseTagWrites = 1000;
    $("same-scale").click();
    await idle("Same Scale to finish");
    expect(noteText(), "charts that lost their settings were not mentioned").toMatch(/no longer editable/);
    expect($("host-note").className, "a rescale that left charts uneditable was reported in green").toContain(
      "status-err",
    );
  });

  it("Same Scale does not tell a person to undo a chart whose settings did land", async () => {
    // `lost: "unknown-shape"` after a settle that landed: the chart was redrawn
    // and its config written, and only its new shape id was never read back.
    // It is editable by clicking it, and the next Same Scale finds it, so
    // "Undo restores them" would revert a rescale that worked.
    const deck = await deckWith(
      [
        { slide: "s1", cfg: cfgOf("A", [1, 2, 3]) },
        { slide: "s2", cfg: cfgOf("B", [10, 20, 30]) },
      ],
      ["s1", "s2"],
    );
    await bootPane();
    hold.batchAnswer = async (items, real) => {
      const back = (await real(items)) as EditTargetLike[] & { perItem: (EditTargetLike | null)[] };
      const i = back.findIndex((t) => t.slideId === "s2");
      const k = back.perItem.findIndex((t) => t?.slideId === "s2");
      back[i] = { ...back[i], lost: "unknown-shape" };
      back.perItem[k] = back[i];
      return back;
    };
    $("same-scale").click();
    await idle("Same Scale to finish");
    expect(chartsOn(deck.slides[1])[0].cfg.title, "set-up: B should still carry its settings").toBe("B");
    expect(noteText(), "a chart whose settings landed was called uneditable").not.toMatch(/no longer editable|Undo/);
    expect($("host-note").className).not.toContain("status-err");
  });

  it("Same Scale says so when the chart open in the pane comes back where the pane cannot follow it", async () => {
    // The other half of the test above. When the unknown-shape chart is the one
    // the pane holds, followRescale lets go of it (its old id names a shape the
    // batch deleted), and the button turns into Insert. Saying nothing then
    // left the person editing B and pressing a button that put a second B on
    // the slide. Update and Explode both say this case in words.
    const deck = await deckWith(
      [
        { slide: "s1", cfg: cfgOf("A", [1, 2, 3]) },
        { slide: "s2", cfg: cfgOf("B", [10, 20, 30]) },
      ],
      ["s1", "s2"],
    );
    await bootPane();
    userSelects(deck, "s2", [deck.ids[1]]);
    await loadSelected("B");
    expect($("insert").textContent, "set-up: B is not open").toBe("Update chart");
    hold.batchAnswer = async (items, real) => {
      const back = (await real(items)) as EditTargetLike[] & { perItem: (EditTargetLike | null)[] };
      const i = back.findIndex((t) => t.slideId === "s2");
      const k = back.perItem.findIndex((t) => t?.slideId === "s2");
      back[i] = { ...back[i], lost: "unknown-shape" };
      back.perItem[k] = back[i];
      return back;
    };
    $("same-scale").click();
    await idle("Same Scale to finish");
    expect(noteText(), "the pane let go of its chart without a word").toMatch(/lost track of it.*Edit it/);
    expect(noteText(), "and it is not a chart to undo").not.toMatch(/Undo/);
  });

  it("the JSON batch says which charts went in without their settings, in red", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    faults.refuseTagWrites = 1000;
    ($("json-io") as HTMLTextAreaElement).value = JSON.stringify([cfgOf("A", [1, 2, 3]), cfgOf("B", [4, 5, 6])]);
    $("json-insert-batch").click();
    await idle("the batch to finish");
    expect(noteText(), "charts inserted without their settings were not mentioned").toMatch(/not editable/);
    expect($("host-note").className, "a batch that left charts uneditable was reported in green").toContain(
      "status-err",
    );
  });
});

/* ──────────── a size typed while an update ran is the person's edit ──────────── */

/**
 * An update that finds the chart resized on the slide redraws it at that size
 * and hands the size back (`EditTarget.size`), and the pane adopts it so its next
 * edit does not shrink the chart back. Explode learned (f707170) that a size
 * TYPED while the write ran is a pending edit like any other and must survive
 * that adoption. The ordinary Update adopted unconditionally, so a width typed
 * during it was replaced by the slide's, and with Auto-update on the typed width
 * never reached the slide at all.
 */
describe("a size typed while an Update ran survives the size the slide kept", () => {
  it("keeps the typed width rather than the kept one", async () => {
    const deck = await deckWith([{ slide: "s1", cfg: cfgOf("A", [1, 2, 3]) }], ["s1"]);
    await bootPane();
    userSelects(deck, "s1", [deck.ids[0]]);
    await loadSelected("A");
    const slow = gate();
    hold.updateGate = slow.wait;
    hold.updateAnswer = () => ({ ...hold.updates[0].target, size: { width: 520, height: 338 } });
    $("insert").click();
    await until("the Update to reach the renderer", () => hold.updates.length === 1);
    const w = $("chart-w") as HTMLInputElement;
    w.value = "700";
    w.dispatchEvent(new Event("input", { bubbles: true }));
    hold.updateGate = null;
    slow.open();
    await idle("the Update to finish");
    expect(w.value, "the slide's kept size replaced a width typed while the Update ran").toBe("700");
    expect(($("chart-h") as HTMLInputElement).value, "the height nobody typed was not taken over").toBe("338");
  });

  it("leaves a width typed half-way as it is, and shows the size when it is done with", async () => {
    const deck = await deckWith([{ slide: "s1", cfg: cfgOf("A", [1, 2, 3]) }], ["s1"]);
    await bootPane();
    userSelects(deck, "s1", [deck.ids[0]]);
    await loadSelected("A");
    const slow = gate();
    hold.updateGate = slow.wait;
    hold.updateAnswer = () => ({ ...hold.updates[0].target, size: { width: 520, height: 338 } });
    $("insert").click();
    await until("the Update to reach the renderer", () => hold.updates.length === 1);
    const w = $("chart-w") as HTMLInputElement;
    w.value = "6";
    w.dispatchEvent(new Event("input", { bubbles: true }));
    hold.updateGate = null;
    slow.open();
    await idle("the Update to finish");
    expect(w.value, "the kept width was written under the cursor").toBe("6");
    w.dispatchEvent(new Event("change", { bubbles: true }));
    expect(w.value).toBe("520");
  });

  it("still takes the kept size when nothing was typed", async () => {
    const deck = await deckWith([{ slide: "s1", cfg: cfgOf("A", [1, 2, 3]) }], ["s1"]);
    await bootPane();
    userSelects(deck, "s1", [deck.ids[0]]);
    await loadSelected("A");
    hold.updateAnswer = () => ({ ...hold.updates[0].target, size: { width: 520, height: 338 } });
    $("insert").click();
    await idle("the Update to finish");
    expect(($("chart-w") as HTMLInputElement).value).toBe("520");
    expect(($("chart-h") as HTMLInputElement).value).toBe("338");
  });
});

/**
 * The same rule at Same Scale's door. `followRescale` says only the scale is
 * taken over, because the pane may hold edits the slide has not seen, and then
 * adopted the kept size whenever the rescale redrew a resized chart, over a width
 * the person had typed and not pushed.
 */
describe("a size the pane holds and has not pushed survives Same Scale's kept size", () => {
  /** The real batch, with the pane's chart answered as kept at 520 x 338. */
  const keptAt520 = async (items: { target: unknown }[], real: (items: unknown[]) => Promise<unknown[]>) => {
    const r = (await real(items)) as unknown[] & { perItem: (Record<string, unknown> | null)[] };
    const i = r.perItem.findIndex((t) => t?.slideId === "s1");
    // Same Scale asks one chart at a time: only the call that holds the pane's chart (slide s1) is answered as kept.
    if (i >= 0) r.perItem[i] = { ...r.perItem[i], size: { width: 520, height: 338 } };
    return r;
  };

  async function twoCharts() {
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
    return deck;
  }

  it("keeps a width typed before Same Scale", async () => {
    await twoCharts();
    const w = $("chart-w") as HTMLInputElement;
    w.value = "700";
    w.dispatchEvent(new Event("input", { bubbles: true }));
    hold.batchAnswer = keptAt520;
    $("same-scale").click();
    await idle("Same Scale to finish");
    expect(noteText()).toMatch(/Same scale applied to 2 charts/);
    expect(w.value, "Same Scale replaced a width the pane had not pushed yet").toBe("700");
    expect(($("chart-h") as HTMLInputElement).value, "the height nobody typed was not taken over").toBe("338");
  });

  it("still takes the kept size when the pane held the slide's size", async () => {
    await twoCharts();
    hold.batchAnswer = keptAt520;
    $("same-scale").click();
    await idle("Same Scale to finish");
    expect(($("chart-w") as HTMLInputElement).value).toBe("520");
    expect(($("chart-h") as HTMLInputElement).value).toBe("338");
  });
});

/**
 * The end of Same Scale took keyboard focus from the box the person was in.
 *
 * `followRescale` rebuilt the whole options panel to show the pane's new scale
 * in two number boxes, and a rebuild destroys the focused control with the
 * rest. Same Scale runs for seconds on the web, which is exactly when someone
 * goes on typing a footnote; their next keystrokes went to the page body.
 */
describe("Same Scale ending while the person types elsewhere in the pane", () => {
  it("leaves focus where it was, and still shows the new scale", async () => {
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
    const footnote = document.querySelector<HTMLInputElement>('input[placeholder^="e.g. Source"]');
    expect(footnote, "set-up: the footnote box is not on the page").not.toBeNull();
    const scaleMax = () => document.querySelector<HTMLInputElement>('input[data-number-key="scaleMax"]')!;
    expect(scaleMax().value, "set-up: the pane already held a scale").toBe("");
    // Pressed from the ⋯ menu, which hands focus back to its trigger; then the
    // person clicks into the footnote and types while Same Scale runs.
    $("same-scale").click();
    footnote!.focus();
    expect(document.activeElement, "set-up: the footnote box did not take focus").toBe(footnote);
    await idle("Same Scale to finish");
    expect(noteText()).toMatch(/Same scale applied to 2 charts/);
    expect(scaleMax().value, "the pane does not show the scale Same Scale set").not.toBe("");
    expect(document.activeElement, "Same Scale took focus from the box being typed in").toBe(footnote);
  });

  /**
   * A scale typed into while Same Scale ran was written over, under the cursor:
   * `followRescale` set both boxes to the shared scale whatever they held, so the
   * next key turned the 30 being typed into 305. The sizes already keep what was
   * typed (see "a size the pane holds and has not pushed survives Same Scale's
   * kept size"); the scale is held to the same rule, against the scale the slide
   * had before the rescale.
   */
  it.each(["7", "7."])("leaves %s typed into a scale box while Same Scale ran as it was typed", async (typed) => {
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
    const scaleMax = document.querySelector<HTMLInputElement>('input[data-number-key="scaleMax"]')!;
    $("same-scale").click();
    scaleMax.focus();
    scaleMax.value = typed;
    scaleMax.dispatchEvent(new Event("input", { bubbles: true }));
    await idle("Same Scale to finish");
    expect(noteText()).toMatch(/Same scale applied to 2 charts/);
    expect(scaleMax.value, "Same Scale wrote over a scale being typed").toBe(typed);
  });

  it("keeps a scale typed before Same Scale, which the slide has not seen", async () => {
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
    const scaleMax = document.querySelector<HTMLInputElement>('input[data-number-key="scaleMax"]')!;
    scaleMax.value = "7";
    scaleMax.dispatchEvent(new Event("input", { bubbles: true }));
    $("same-scale").click();
    await idle("Same Scale to finish");
    expect(noteText()).toMatch(/Same scale applied to 2 charts/);
    expect(scaleMax.value, "Same Scale wrote over a scale the pane held and had not pushed").toBe("7");
  });

  it("leaves a number typed half-way into the Axis break box as it was typed", async () => {
    // The scale is all Same Scale changes. Writing the break boxes back from
    // state turned "5." into "5" and put the cursor at the end, so the next
    // keystroke made 55 of what was going to be 5.5.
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
    const breakFrom = document.querySelector<HTMLInputElement>('input[data-number-key="breakFrom"]')!;
    $("same-scale").click();
    breakFrom.focus();
    breakFrom.value = "5.";
    breakFrom.dispatchEvent(new Event("input", { bubbles: true }));
    await idle("Same Scale to finish");
    expect(noteText()).toMatch(/Same scale applied to 2 charts/);
    expect(breakFrom.value, "Same Scale rewrote a box it did not change").toBe("5.");
    expect(document.querySelector<HTMLInputElement>('input[data-number-key="scaleMax"]')!.value).not.toBe("");
  });
});

/* ─────────────── saving a style the pane does not hold ─────────────── */

/**
 * "Save style to deck" writes the style in force, and with none in force it
 * wrote `null`, which deletes every part of the deck's style. The pane has no
 * other way to clear a deck style, so a null write can only ever erase one it
 * could not see: the boot read failed, or had not answered yet (it is fired
 * and forgotten, and has hung for 10s and 90s on the web host). The note then
 * said "Style saved into this deck", and the deck's branding was gone for
 * everyone who opens the file.
 */
describe("Save style to deck with no style in force", () => {
  afterEach(() => {
    faults.refuseCustomXmlReads = false;
  });

  it("does not delete a deck style the pane could not read", async () => {
    installHost([makeSlide("s1")]);
    const renderer = await import("../src/render/powerpoint");
    expect(await renderer.writeDeckStyle({ palette: ["#dd1122", "#dd3344"] }), "set-up").toBe(true);
    faults.refuseCustomXmlReads = true;
    await bootPane();
    await sleep(50);
    faults.refuseCustomXmlReads = false;
    expect($<HTMLButtonElement>("style-to-deck").disabled, "set-up: the button is disabled").toBe(false);
    $("style-to-deck").click();
    await sleep(100);
    expect(await renderer.readDeckStyle(), "the deck's style was deleted").toEqual({
      palette: ["#dd1122", "#dd3344"],
    });
    expect(noteText(), "nothing was saved, and the note said it was").not.toMatch(/saved/);
  });
});

/**
 * A failed Auto-update posted its red note without marking it as where an action ended, so a call PowerPoint answered late
 * afterwards added nothing ("Check the slide before trying again"), as it does after every other failed write.
 */
describe("a late answer after a failed Auto-update", () => {
  it("is added to the note, as it is after a clicked Update", async () => {
    const deck = await deckWith([{ slide: "s1", cfg: cfgOf("A", [1, 2, 3]) }], ["s1"]);
    await bootPane();
    userSelects(deck, "s1", [deck.ids[0]]);
    await loadSelected("A");
    await sleep(150);
    tickAutoUpdate();
    // A failure the update ladder rethrows (a chart that may not match its data), so it reaches the timer's own catch.
    const { markMayNotMatch } = await import("../src/render/run-state");
    hold.updateAnswer = () => {
      throw markMayNotMatch(new Error("boom"), { slideId: "s1", state: "mixed", mayRemain: 0 });
    };
    typeTitle("edited");
    await until("the auto-update to fail", () => /Auto-update failed/.test(noteText()), 4000);
    const { noteLateAnswer } = await import("../src/taskpane/status");
    noteLateAnswer();
    expect(noteText()).toMatch(/Auto-update failed: .*PowerPoint answered late/);
  });
});

/**
 * A red note an Auto-update left ("Auto-update failed", "Nothing to update ...") stayed on screen after the next push put the
 * chart on the slide, and the refusal stayed after the pane had drawn marks again, though the chart was no longer empty.
 */
describe("the note an Auto-update left behind", () => {
  const typeCell = (value: string) => {
    for (const c of document.querySelectorAll<HTMLInputElement>("#datasheet input, table input")) {
      if (!/^[0-9.]+$/.test(c.value)) continue;
      c.value = value;
      c.dispatchEvent(new Event("input", { bubbles: true }));
      c.dispatchEvent(new Event("change", { bubbles: true }));
    }
  };

  it("is taken away by the next push that lands, and a note about something else is not", async () => {
    const deck = await deckWith([{ slide: "s1", cfg: cfgOf("A", [1, 2, 3]) }], ["s1"]);
    await bootPane();
    userSelects(deck, "s1", [deck.ids[0]]);
    await loadSelected("A");
    await sleep(150);
    tickAutoUpdate();
    hold.updateAnswer = () => {
      throw new Error("boom");
    };
    typeTitle("one");
    await until("the auto-update to be refused", () => /^Nothing was changed/.test(noteText()), 4000);
    hold.updateAnswer = undefined;
    const before = hold.updates.length;
    typeTitle("two");
    await until("the next push to reach the host", () => hold.updates.length > before, 4000);
    await idle();
    await until("the failure note to go", () => noteText() === "", 2000);
  }, 30000);

  it("a note about something else, put up after the failure, stays through a push that lands", async () => {
    const deck = await deckWith([{ slide: "s1", cfg: cfgOf("A", [1, 2, 3]) }], ["s1"]);
    await bootPane();
    userSelects(deck, "s1", [deck.ids[0]]);
    await loadSelected("A");
    await sleep(150);
    tickAutoUpdate();
    hold.updateAnswer = () => {
      throw new Error("boom");
    };
    typeTitle("one");
    await until("the auto-update to be refused", () => /^Nothing was changed/.test(noteText()), 4000);
    const { note } = await import("../src/taskpane/status");
    note("Something else went wrong.", "err");
    hold.updateAnswer = undefined;
    const before = hold.updates.length;
    typeTitle("two");
    await until("the next push to reach the host", () => hold.updates.length > before, 4000);
    await idle();
    await sleep(100);
    expect(noteText()).toBe("Something else went wrong.");
  }, 30000);

  it("a refusal of an empty pie goes as soon as a value is typed, before the push", async () => {
    const deck = await deckWith([{ slide: "s1", cfg: cfgOf("P", [1, 2], { kind: "pie" }) }], ["s1"]);
    await bootPane();
    userSelects(deck, "s1", [deck.ids[0]]);
    await loadSelected("P");
    await sleep(150);
    tickAutoUpdate();
    typeCell("0");
    await until("the refusal", () => /^Nothing to update/.test(noteText()), 4000);
    await idle();
    const before = hold.updates.length;
    typeCell("5");
    await until("the note to go", () => noteText() === "", 600);
    expect(hold.updates.length, "the push had already gone").toBe(before);
  }, 30000);
});

/**
 * A note that tells of shapes still on the slide ("Redrawn, but the old chart could not be removed") was remembered like a refusal, so
 * the next clean push took it away with the shapes still standing.
 */
describe("the note of an Auto-update that left shapes on the slide", () => {
  it("a note about HOW the chart was drawn goes with the next clean push", async () => {
    // A browser that cannot load the picture says so at once.
    vi.stubGlobal(
      "Image",
      class {
        onerror?: () => void;
        set src(_: string) {
          queueMicrotask(() => this.onerror?.());
        }
      },
    );
    const deck = await deckWith([{ slide: "s1", cfg: { ...cfgOf("A", [1, 2, 3]), render: "image" } as never }], ["s1"]);
    await bootPane();
    userSelects(deck, "s1", [deck.ids[0]]);
    await loadSelected("A");
    await sleep(150);
    tickAutoUpdate();
    typeTitle("first edit");
    await until("the push that could not make a picture", () => /inserted native shapes/.test(noteText()), 6000);
    await idle();
    const before = hold.updates.length;
    const box = $<HTMLInputElement>("render-image");
    box.checked = false;
    box.dispatchEvent(new Event("change", { bubbles: true }));
    typeTitle("second edit");
    await until("the next push to reach the host", () => hold.updates.length > before, 4000);
    await idle();
    await sleep(100);
    expect(noteText(), "the chart was drawn as asked and the red note still stands").not.toMatch(/native shapes/);
  }, 30000);

  const addColumn = () => {
    const b = [...document.querySelectorAll<HTMLButtonElement>("button")].find((x) => x.textContent === "+ Column");
    if (!b) throw new Error("no + Column button");
    b.click();
  };
  it("stays through the next clean push", async () => {
    const deck = await deckWith([{ slide: "s1", cfg: cfgOf("A", [1, 2, 3]) }], ["s1"]);
    await bootPane();
    userSelects(deck, "s1", [deck.ids[0]]);
    await loadSelected("A");
    await sleep(150);
    tickAutoUpdate();
    faults.refuseShapeDelete = true;
    addColumn();
    await until("the push that left shapes", () => /could not be removed/.test(noteText()), 6000);
    await idle();
    const said = noteText();
    faults.refuseShapeDelete = false;
    const before = hold.updates.length;
    addColumn();
    await until("the next push to reach the host", () => hold.updates.length > before, 4000);
    await idle();
    await sleep(100);
    expect(noteText(), "the clean push took away a note about shapes that are still there").toBe(said);
  }, 30000);
});
