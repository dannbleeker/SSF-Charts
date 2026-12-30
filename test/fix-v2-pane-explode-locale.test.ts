// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { readdirSync, readFileSync } from "fs";
import { installHost, makeSlide } from "./helpers/office-host";
import type { FakeSlide } from "./helpers/office-host";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import type { EditTarget } from "../src/render/powerpoint";
import { EN } from "../src/taskpane/i18n";

/**
 * THE THIRD BUG HUNT, SECOND FIX RUN, STREAM v2: three small pane faults the
 * last runs saw and did not fix (docs/BACKLOG.md, "The third bug hunt").
 *
 *  - V2a: Explode ended by replacing the whole pane with the chart it had re-read
 *    off the slide, so a change typed while it ran was thrown away.
 *  - V2b: the locale control showed a blank for a locale it does not list.
 *  - V2c: an i18n string no caller reaches.
 *
 * Like `fix-p1-write-races.test.ts` this runs the REAL renderer on the fake host
 * and wraps only the one entry point a test has to hold open: an Explode is
 * `updateChartInSlide` without a picture, and the window the fault lives in is
 * the seconds that call takes on the real host, with the user free to keep typing.
 */
type EditTargetLike = { slideId: string; shapeId: string; left: number; top: number; lost?: string };

const hold = vi.hoisted(() => ({
  /** Awaited before `updateChartInSlide` reaches the renderer. */
  updateGate: null as null | Promise<void>,
  /** When set, replaces the renderer's answer to `updateChartInSlide`. */
  updateAnswer: undefined as undefined | (() => unknown),
  /** Every `updateChartInSlide` call, in the order the pane made it. */
  updates: [] as { target: EditTargetLike; tagData?: string; picture: boolean }[],
  /**
   * When set, the NEXT `loadChartFromSelection` made without a budget (Explode's,
   * or Edit selected chart's) takes the real answer at once and then waits on
   * this before handing it back. Later calls pass straight through.
   */
  selectionGate: null as null | Promise<void>,
  /** Set once the gated read has taken its answer. */
  selectionHeld: false,
  /** The same for the NEXT read made WITH a budget: the selection banner's. */
  bannerGate: null as null | Promise<void>,
  /** Set once the gated banner read has taken its answer. */
  bannerHeld: false,
}));

vi.mock("../src/render/powerpoint", async (importOriginal) => {
  const real = await importOriginal<typeof import("../src/render/powerpoint")>();
  return {
    ...real,
    updateChartInSlide: async (
      scene: unknown,
      target: EditTargetLike,
      opts: { tagData?: string; pictureBase64?: string } = {},
    ) => {
      hold.updates.push({ target, tagData: opts.tagData, picture: !!opts.pictureBase64 });
      if (hold.updateGate) await hold.updateGate;
      if (hold.updateAnswer) return hold.updateAnswer();
      return (real.updateChartInSlide as (...a: unknown[]) => unknown)(scene, target, opts);
    },
    loadChartFromSelection: async (...args: unknown[]) => {
      const answer = await (real.loadChartFromSelection as (...a: unknown[]) => Promise<unknown>)(...args);
      // Not the selection banner's read, which passes its own budget and runs
      // whenever the selection moves: only a read made with none (Explode, Edit).
      const held = args[0] === undefined ? hold.selectionGate : null;
      if (held) {
        hold.selectionGate = null;
        hold.selectionHeld = true;
        await held;
      }
      const bannerHeld = args[0] !== undefined ? hold.bannerGate : null;
      if (bannerHeld) {
        hold.bannerGate = null;
        hold.bannerHeld = true;
        await bannerHeld;
      }
      return answer;
    },
  };
});

const $ = <T extends HTMLElement>(id: string) => document.getElementById(id) as T;
const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms));

/** A gate a test opens by hand. */
function gate(): { wait: Promise<void>; open: () => void } {
  let open!: () => void;
  const wait = new Promise<void>((r) => (open = r));
  return { wait, open };
}

/** Poll until `cond` holds, or fail naming what never happened. */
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

/** The pane has nothing running: no locked button, no busy note, no Stop. */
const paneIdle = (): boolean =>
  !$<HTMLButtonElement>("insert").disabled &&
  $("host-note").className.indexOf("status-busy") < 0 &&
  $("status-stop").hasAttribute("hidden");

const idle = async (what = "the pane to go idle") => {
  await sleep(10);
  await until(what, paneIdle);
};

const noteText = (): string => $("host-note").textContent ?? "";

/** A stacked-column chart config, as an inserted chart carries it. */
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

interface Deck {
  slides: FakeSlide[];
  ctx: ReturnType<typeof installHost>;
  /** The shape id each set-up chart landed as, in the order they were given. */
  ids: string[];
}

/**
 * A fake deck with a chart drawn onto each named slide by the REAL renderer. A
 * chart with `picture` goes in the way the pane's "Insert as picture" puts one:
 * a tagged picture, whose config says `render: "image"`.
 */
async function deckWith(
  charts: { slide: string; cfg: ChartConfig; picture?: boolean }[],
  slideIds: string[],
): Promise<Deck> {
  const slides = slideIds.map((id) => makeSlide(id));
  const ctx = installHost(slides);
  const renderer = await import("../src/render/powerpoint");
  const ids: string[] = [];
  for (const c of charts) {
    const cfg = c.picture ? { ...c.cfg, render: "image" as const } : c.cfg;
    const target = await renderer.insertSceneIntoSlide(buildChart(cfg), {
      tagData: JSON.stringify(cfg),
      slideId: c.slide,
      ...(c.picture ? { pictureBase64: "AAAA" } : {}),
    });
    expect(target, `the set-up chart "${c.cfg.title}" did not land`).toBeTruthy();
    ids.push((target as EditTarget).shapeId);
  }
  hold.updates.length = 0;
  return { slides, ctx, ids };
}

/** The pane's selection listener, once `bootPane` has captured it. */
let selectionListener: (() => unknown) | null = null;

/** Boot the real pane against the host `deckWith` installed. */
async function bootPane(): Promise<void> {
  // The Office bits app.ts needs at boot that the fake host does not carry.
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
  try {
    window.localStorage.clear();
  } catch {
    /* a jsdom without storage */
  }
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

/**
 * The user clicks a shape on a slide, the way PowerPoint reports it: through the
 * slide's OWN collection, because shape ids repeat from slide to slide.
 */
function userSelects(deck: Deck, slide: string, shapeId: string | null): void {
  (deck.ctx as unknown as { presentation: { setSelectedSlides(ids: string[]): void } }).presentation.setSelectedSlides([
    slide,
  ]);
  const on = deck.slides.find((s) => s.id === slide)!;
  if (shapeId) on.setSelectedShapes([shapeId]);
  void selectionListener?.();
}

/** Type into the title box, as a user does. */
function typeTitle(text: string): void {
  const title = $("chart-title") as HTMLInputElement;
  title.value = text;
  title.dispatchEvent(new Event("input", { bubbles: true }));
}

const titleBox = (): string => ($("chart-title") as HTMLInputElement).value;
const pictureBox = (): HTMLInputElement => $("render-image") as HTMLInputElement;

/** "Edit selected chart" for whatever is selected, then wait for the pane to show it. */
async function loadSelected(title: string): Promise<void> {
  $("load-selection").click();
  await until(`"${title}" to load into the pane`, () => titleBox() === title);
  await sleep(5);
}

/** Tick Auto-update chart once the load's own debounced preview render has passed. */
async function tickAutoUpdate(): Promise<void> {
  await sleep(150);
  ($("auto-update") as HTMLInputElement).checked = true;
}

const exportConfig = (): ChartConfig => {
  $("json-export").click();
  return JSON.parse(($("json-io") as HTMLTextAreaElement).value);
};
const importConfig = (cfg: Partial<ChartConfig>) => {
  ($("json-io") as HTMLTextAreaElement).value = JSON.stringify(cfg);
  $("json-import").click();
};

beforeEach(() => {
  hold.selectionGate = null;
  hold.selectionHeld = false;
  hold.bannerGate = null;
  hold.bannerHeld = false;
  hold.updateGate = null;
  hold.updateAnswer = undefined;
  hold.updates.length = 0;
});

afterEach(() => {
  // A pane from this test must not go on pushing into the next one.
  const box = document.getElementById("auto-update") as HTMLInputElement | null;
  if (box) {
    box.checked = false;
    box.dispatchEvent(new Event("change"));
  }
  vi.unstubAllGlobals();
  vi.useRealTimers();
});

/* -------------------------------------------------------------------------- */

describe("V2a: Explode keeps what was typed while it ran", () => {
  /**
   * A picture chart, open in the pane, with Explode started and held inside the
   * renderer: the seconds a real host takes, with the person free to keep typing.
   */
  async function explodeHeld() {
    const deck = await deckWith([{ slide: "s1", cfg: cfgOf("A", [1, 2, 3]), picture: true }], ["s1"]);
    await bootPane();
    userSelects(deck, "s1", deck.ids[0]);
    await loadSelected("A");
    expect(pictureBox().checked, "set-up: the pane should hold a picture chart").toBe(true);
    const slow = gate();
    hold.updateGate = slow.wait;
    $("explode").click();
    await until("Explode's update to reach the renderer", () => hold.updates.length === 1);
    return {
      deck,
      /** Let the renderer finish and wait for the pane to settle. */
      finish: async () => {
        hold.updateGate = null;
        slow.open();
        await idle("Explode to finish");
      },
    };
  }

  it("keeps a title typed while Explode ran, and carries it to the exploded chart on the next Update", async () => {
    const { deck, finish } = await explodeHeld();
    typeTitle("typed during Explode");
    await finish();

    // The pane still holds what was typed, not the chart Explode re-read ("A").
    expect(titleBox(), "Explode replaced the pane with the chart it re-read off the slide").toBe(
      "typed during Explode",
    );
    expect(exportConfig().title).toBe("typed during Explode");
    // The slide shows the pre-edit chart, and the pane says it has not caught up.
    const exploded = chartsOn(deck.slides[0]);
    expect(exploded, "Explode left one chart on the slide").toHaveLength(1);
    expect(exploded[0].cfg.title).toBe("A");
    expect(noteText()).toMatch(/has not been applied yet/);
    // And what the pane pushes next is a chart again, not the picture it began as.
    expect(pictureBox().checked, "the pane still says it holds a picture").toBe(false);
    expect(exportConfig().render, "the pane would redraw the exploded chart as a picture").toBeUndefined();

    // Update: the pane's target is the exploded chart's, and the typed title lands.
    $("insert").click();
    await idle("Update to finish");
    expect(hold.updates, "Explode's own update and the one the person pressed").toHaveLength(2);
    expect(hold.updates[1].target.shapeId, "the pane kept the picture's dead id").toBe(exploded[0].id);
    expect(hold.updates[1].picture, "the typed edit went back to the slide as a picture").toBe(false);
    const after = chartsOn(deck.slides[0]);
    expect(after).toHaveLength(1);
    expect(after[0].cfg.title).toBe("typed during Explode");
    expect(after[0].cfg.render).toBeUndefined();
  });

  it("sends the edit itself when Auto-update is ticked, to the exploded chart and as shapes", async () => {
    const { deck, finish } = await explodeHeld();
    await tickAutoUpdate();
    typeTitle("typed during Explode");
    // Long enough for the timer the edit armed to fire at least once INSIDE the
    // write, find it in flight and re-arm itself (`maybeAutoUpdate`). Explode's end
    // used to cancel that timer along with the rest of the pane; it must not now.
    await sleep(1200);
    expect(hold.updates, "an auto-update wrote the chart while Explode was rewriting it").toHaveLength(1);
    await finish();
    const exploded = chartsOn(deck.slides[0]);
    await until("the held edit to go out once Explode was done", () => hold.updates.length === 2, 4000);
    await idle("the auto-update to finish");
    expect(hold.updates[1].target.shapeId).toBe(exploded[0].id);
    expect(hold.updates[1].picture).toBe(false);
    expect(JSON.parse(hold.updates[1].tagData!).title).toBe("typed during Explode");
    expect(chartsOn(deck.slides[0])[0].cfg.title).toBe("typed during Explode");
    expect(noteText(), "the edit is on the slide, so nothing is being applied").toBe(
      "Exploded to native shapes — edits now update them in place.",
    );
  });

  it("says that the edit waits for the button when Auto-update is unticked before it went out", async () => {
    const { finish } = await explodeHeld();
    await tickAutoUpdate();
    typeTitle("typed during Explode");
    await finish();
    expect(noteText()).toMatch(/is being applied by Auto-update/);
    const box = $("auto-update") as HTMLInputElement;
    box.checked = false;
    box.dispatchEvent(new Event("change", { bubbles: true }));
    expect(noteText()).toMatch(/has not been applied yet/);
  });

  it("changes nothing and pushes nothing when nothing was typed: the note stays the ordinary one", async () => {
    const { deck, finish } = await explodeHeld();
    await tickAutoUpdate();
    await finish();
    expect(noteText()).toBe("Exploded to native shapes — edits now update them in place.");
    expect(titleBox()).toBe("A");
    expect(pictureBox().checked).toBe(false);
    expect($("insert").textContent).toBe("Update chart");
    // A chart the pane has just been handed back must not be written over with the
    // pane's own reconstruction of it (see `applyConfig`).
    await sleep(1400);
    expect(hold.updates, "a chart nothing had edited was written back").toHaveLength(1);
    expect(chartsOn(deck.slides[0])).toHaveLength(1);
  });

  it("takes the size the chart was kept at, as an ordinary update does", async () => {
    const deck = await deckWith([{ slide: "s1", cfg: cfgOf("A", [1, 2, 3]), picture: true }], ["s1"]);
    await bootPane();
    userSelects(deck, "s1", deck.ids[0]);
    await loadSelected("A");
    // The person had stretched the picture on the slide; the update drew the shapes
    // at that size and says so through `EditTarget.size`.
    hold.updateAnswer = () => ({
      slideId: "s1",
      shapeId: "kept-1",
      left: 10,
      top: 20,
      size: { width: 520, height: 300 },
    });
    $("explode").click();
    await idle("Explode to finish");
    expect(($("chart-w") as HTMLInputElement).value).toBe("520");
    expect(($("chart-h") as HTMLInputElement).value).toBe("300");
    expect(exportConfig()).toMatchObject({ width: 520, height: 300 });
    expect(noteText()).toBe("Exploded to native shapes — press Update chart to change them on the slide.");
  });

  it("does not tell the person to press Update when Auto-update is applying the edit itself", async () => {
    // The note said "Press Update chart" and stayed on screen after the timer the
    // typed edit armed had already pushed it; following it redrew a right chart.
    const { deck, finish } = await explodeHeld();
    await tickAutoUpdate();
    typeTitle("typed during Explode");
    await finish();
    await until("the held edit to go out once Explode was done", () => hold.updates.length === 2, 4000);
    await idle("the auto-update to finish");
    expect(chartsOn(deck.slides[0])[0].cfg.title).toBe("typed during Explode");
    expect(noteText()).toBe("Exploded to native shapes — edits now update them in place.");
    expect(noteText(), "told the person to press Update for an edit Auto-update had sent").not.toMatch(
      /Press Update chart/,
    );
  });

  it("does not promise Auto-update will apply an edit typed before the box was ticked", async () => {
    // Ticking Auto-update arms nothing (`ticking on its own shouldn't push anything
    // until the next edit`), so an edit typed with the box clear is still waiting
    // for the Update button. The note was chosen by the box alone and said
    // Auto-update was applying it, and nothing ever did.
    const { deck, finish } = await explodeHeld();
    typeTitle("typed before ticking");
    await tickAutoUpdate();
    await finish();
    await sleep(1400);
    expect(hold.updates, "set-up: ticking the box pushed the edit after all").toHaveLength(1);
    expect(chartsOn(deck.slides[0])[0].cfg.title).toBe("A");
    expect(noteText(), "promised an Auto-update that was never armed").not.toMatch(/being applied by Auto-update/);
    expect(noteText()).toMatch(/has not been applied yet/);
  });

  it("claims no edit when the pane only picked the exploded chart up while Explode ran", async () => {
    // The pane held B when Explode of A began; the person pressed Edit selected chart on
    // A mid-run. The pane then differs from how it STARTED (it held B), and nothing was
    // typed: the note must not say an edit is waiting.
    const deck = await deckWith(
      [
        { slide: "s1", cfg: cfgOf("A", [1, 2, 3]), picture: true },
        { slide: "s2", cfg: cfgOf("B", [4, 5, 6]) },
      ],
      ["s1", "s2"],
    );
    await bootPane();
    userSelects(deck, "s2", deck.ids[1]);
    await loadSelected("B");
    userSelects(deck, "s1", deck.ids[0]);
    const slow = gate();
    hold.updateGate = slow.wait;
    $("explode").click();
    await until("Explode's update to reach the renderer", () => hold.updates.length === 1);
    await loadSelected("A");
    hold.updateGate = null;
    slow.open();
    await idle("Explode to finish");
    expect(titleBox()).toBe("A");
    expect(noteText(), "claimed an edit nobody made").toBe(
      "Exploded to native shapes — press Update chart to change them on the slide.",
    );
  });

  it("claims no edit when the pane picked the chart up while Explode was still reading the selection", async () => {
    // The same mistake one await earlier. Whether the pane held the chart was
    // decided AFTER Explode's own selection read, so an Edit selected chart that
    // landed during that read counted as holding it from the start, the closing
    // step compared the pane against how it was (holding B), and the note said
    // an edit was waiting.
    const deck = await deckWith(
      [
        { slide: "s1", cfg: cfgOf("A", [1, 2, 3]), picture: true },
        { slide: "s2", cfg: cfgOf("B", [4, 5, 6]) },
      ],
      ["s1", "s2"],
    );
    await bootPane();
    userSelects(deck, "s2", deck.ids[1]);
    await loadSelected("B");
    userSelects(deck, "s1", deck.ids[0]);
    const slow = gate();
    hold.selectionGate = slow.wait;
    $("explode").click();
    await until("Explode's selection read to take its answer", () => hold.selectionHeld);
    await loadSelected("A");
    slow.open();
    // The load's own note makes the pane look idle for a moment; wait for the write.
    await until("Explode's update to reach the renderer", () => hold.updates.length === 1);
    await idle("Explode to finish");
    expect(titleBox()).toBe("A");
    expect(noteText(), "claimed an edit nobody made").toBe(
      "Exploded to native shapes — press Update chart to change them on the slide.",
    );
  });

  it("keeps a size typed while Explode ran, instead of the size the slide was kept at", async () => {
    const deck = await deckWith([{ slide: "s1", cfg: cfgOf("A", [1, 2, 3]), picture: true }], ["s1"]);
    await bootPane();
    userSelects(deck, "s1", deck.ids[0]);
    await loadSelected("A");
    hold.updateAnswer = () => ({
      slideId: "s1",
      shapeId: "kept-1",
      left: 10,
      top: 20,
      size: { width: 520, height: 300 },
    });
    const slow = gate();
    hold.updateGate = slow.wait;
    $("explode").click();
    await until("Explode's update to reach the renderer", () => hold.updates.length === 1);
    const width = $("chart-w") as HTMLInputElement;
    width.value = "700";
    width.dispatchEvent(new Event("input", { bubbles: true }));
    hold.updateGate = null;
    slow.open();
    await idle("Explode to finish");
    expect(width.value, "the typed size was replaced by the kept size").toBe("700");
    expect(exportConfig().width).toBe(700);
    expect(noteText()).toMatch(/has not been applied yet/);
  });

  it("still loads the exploded chart into a pane that held a different one", async () => {
    const deck = await deckWith(
      [
        { slide: "s1", cfg: cfgOf("A", [1, 2, 3]), picture: true },
        { slide: "s2", cfg: cfgOf("B", [4, 5, 6]) },
      ],
      ["s1", "s2"],
    );
    await bootPane();
    userSelects(deck, "s2", deck.ids[1]);
    await loadSelected("B");
    typeTitle("B edited");
    // Explode works on the SELECTION, which is not the chart open in the pane.
    userSelects(deck, "s1", deck.ids[0]);
    $("explode").click();
    await idle("Explode to finish");
    const exploded = chartsOn(deck.slides[0]);
    expect(titleBox(), "Explode of another chart should show that chart").toBe("A");
    expect(noteText()).toBe("Exploded to native shapes — press Update chart to change them on the slide.");
    $("insert").click();
    await idle("Update to finish");
    expect(hold.updates[1].target.slideId).toBe("s1");
    expect(hold.updates[1].target.shapeId).toBe(exploded[0].id);
    // The chart it took the pane from is Ctrl+Z back.
    for (let k = 0; k < 4 && titleBox() !== "B edited"; k++) {
      document.body.dispatchEvent(new KeyboardEvent("keydown", { key: "z", ctrlKey: true, bubbles: true }));
      await idle("the undo to finish");
    }
    expect(titleBox()).toBe("B edited");
  });

  it("still loads the exploded chart into a pane that held none", async () => {
    const deck = await deckWith([{ slide: "s1", cfg: cfgOf("A", [1, 2, 3]), picture: true }], ["s1"]);
    await bootPane();
    userSelects(deck, "s1", deck.ids[0]);
    expect($("insert").textContent).toBe("Insert into slide");
    $("explode").click();
    await idle("Explode to finish");
    expect(titleBox()).toBe("A");
    expect($("insert").textContent).toBe("Update chart");
    expect(noteText()).toBe("Exploded to native shapes — press Update chart to change them on the slide.");
  });

  /**
   * A pane the person changed WHILE Explode ran is theirs. The two tests above hand
   * the exploded chart to a pane that held another chart, or none, when Explode was
   * pressed, and nothing changed it meanwhile. A pane the person moved on to another
   * chart mid-run, or started a new chart in, was replaced the same way: the edit
   * typed into it was thrown away and the Auto-update push it armed was cancelled.
   */
  it("leaves a pane the person moved on to another chart while Explode ran", async () => {
    const deck = await deckWith(
      [
        { slide: "s1", cfg: cfgOf("A", [1, 2, 3]), picture: true },
        { slide: "s2", cfg: cfgOf("B", [4, 5, 6]) },
      ],
      ["s1", "s2"],
    );
    await bootPane();
    userSelects(deck, "s1", deck.ids[0]);
    await loadSelected("A");
    const slow = gate();
    hold.updateGate = slow.wait;
    $("explode").click();
    await until("Explode's update to reach the renderer", () => hold.updates.length === 1);
    userSelects(deck, "s2", deck.ids[1]);
    await loadSelected("B");
    await tickAutoUpdate();
    typeTitle("B edited");
    hold.updateGate = null;
    slow.open();
    await idle("Explode to finish");
    expect(titleBox(), "Explode took the pane back from the chart being edited").toBe("B edited");
    expect(noteText()).toBe("Exploded to native shapes.");
    await until("the edit to B to go out", () => hold.updates.length === 2, 4000);
    await idle("the auto-update to finish");
    expect(hold.updates[1].target.slideId).toBe("s2");
    expect(chartsOn(deck.slides[1])[0].cfg.title).toBe("B edited");
  });

  it("leaves a pane edited after Explode was pressed, while Explode waited for its turn", async () => {
    // Explode takes a write turn, so it can wait behind an Update. The pane it
    // may replace is the one it was pressed over: comparing against the pane as
    // it was when its turn BEGAN counted an edit typed in the wait as
    // "unchanged", and handed the pane the exploded chart over it.
    const deck = await deckWith(
      [
        { slide: "s1", cfg: cfgOf("A", [1, 2, 3]), picture: true },
        { slide: "s2", cfg: cfgOf("B", [4, 5, 6]) },
      ],
      ["s1", "s2"],
    );
    await bootPane();
    userSelects(deck, "s2", deck.ids[1]);
    await loadSelected("B");
    const slow = gate();
    hold.updateGate = slow.wait;
    typeTitle("B1");
    $("insert").click();
    await until("the Update of B1 to reach the renderer", () => hold.updates.length === 1);
    userSelects(deck, "s1", deck.ids[0]);
    $("explode").click(); // waits behind the Update
    typeTitle("B2");
    hold.updateGate = null;
    slow.open();
    await until("Explode's update to reach the renderer", () => hold.updates.length === 2, 4000);
    await idle("Explode to finish");
    expect(titleBox(), "Explode replaced an edit typed after it was pressed").toBe("B2");
  });

  it("does not call a chart picked up while Explode ran, and then edited, up to date", async () => {
    // A pane that did not hold the chart when Explode began was taken to be
    // unable to differ from it, so the plain "edits now update them in place"
    // note was posted over a title typed after Edit selected chart picked the
    // chart up mid-run, which the slide did not have.
    const deck = await deckWith(
      [
        { slide: "s1", cfg: cfgOf("A", [1, 2, 3]), picture: true },
        { slide: "s2", cfg: cfgOf("B", [4, 5, 6]) },
      ],
      ["s1", "s2"],
    );
    await bootPane();
    userSelects(deck, "s2", deck.ids[1]);
    await loadSelected("B");
    userSelects(deck, "s1", deck.ids[0]);
    const slow = gate();
    hold.updateGate = slow.wait;
    $("explode").click();
    await until("Explode's update to reach the renderer", () => hold.updates.length === 1);
    await loadSelected("A");
    typeTitle("A edited after pick-up");
    hold.updateGate = null;
    slow.open();
    await idle("Explode to finish");
    expect(titleBox()).toBe("A edited after pick-up");
    expect(chartsOn(deck.slides[0])[0].cfg.title, "set-up: the slide has the pre-edit chart").toBe("A");
    expect(noteText(), "the note does not say the pane's edit is not on the slide").toMatch(/not been applied/);
  });

  it("calls a chart picked up while Explode ran, and left alone, up to date", async () => {
    const deck = await deckWith(
      [
        { slide: "s1", cfg: cfgOf("A", [1, 2, 3]), picture: true },
        { slide: "s2", cfg: cfgOf("B", [4, 5, 6]) },
      ],
      ["s1", "s2"],
    );
    await bootPane();
    userSelects(deck, "s2", deck.ids[1]);
    await loadSelected("B");
    userSelects(deck, "s1", deck.ids[0]);
    const slow = gate();
    hold.updateGate = slow.wait;
    $("explode").click();
    await until("Explode's update to reach the renderer", () => hold.updates.length === 1);
    await loadSelected("A");
    hold.updateGate = null;
    slow.open();
    await idle("Explode to finish");
    expect(noteText()).not.toMatch(/not been applied/);
  });

  it("leaves a pane whose picture/shapes choice changed while Explode ran", async () => {
    // The fingerprint leaves `render` out (Explode sets it itself on the chart
    // it explodes), so ticking "Insert as picture" for the pane's OWN chart
    // meanwhile looked like no change, and the hand-over replaced it.
    const deck = await deckWith(
      [
        { slide: "s1", cfg: cfgOf("A", [1, 2, 3]), picture: true },
        { slide: "s2", cfg: cfgOf("B", [4, 5, 6]) },
      ],
      ["s1", "s2"],
    );
    await bootPane();
    userSelects(deck, "s2", deck.ids[1]);
    await loadSelected("B");
    userSelects(deck, "s1", deck.ids[0]);
    const slow = gate();
    hold.updateGate = slow.wait;
    $("explode").click();
    await until("Explode's update to reach the renderer", () => hold.updates.length === 1);
    $("render-image").click();
    hold.updateGate = null;
    slow.open();
    await idle("Explode to finish");
    expect(titleBox(), "Explode replaced the pane's own chart").toBe("B");
    expect(($("render-image") as HTMLInputElement).checked).toBe(true);
  });

  it("leaves a new chart the person started in an empty pane while Explode ran", async () => {
    const deck = await deckWith([{ slide: "s1", cfg: cfgOf("A", [1, 2, 3]), picture: true }], ["s1"]);
    await bootPane();
    userSelects(deck, "s1", deck.ids[0]);
    const slow = gate();
    hold.updateGate = slow.wait;
    $("explode").click();
    await until("Explode's update to reach the renderer", () => hold.updates.length === 1);
    typeTitle("my new chart");
    hold.updateGate = null;
    slow.open();
    await idle("Explode to finish");
    expect(titleBox(), "Explode replaced the chart being started").toBe("my new chart");
    expect($("insert").textContent).toBe("Insert into slide");
    expect(noteText()).toBe("Exploded to native shapes.");
    // The exploded chart is still selected and not the pane's: the banner offers it.
    await until("the banner to offer the exploded chart", () => $("selection-banner").style.display === "", 3000);
  });

  it("does not take a chart on another slide with the pane's shape id for the chart the pane holds", async () => {
    // Shape ids are per slide on a real host (round 497's deck holds "26" as a
    // PowerChart on five slides); the fake numbers them deck-wide, so make it so.
    const deck = await deckWith(
      [
        { slide: "s1", cfg: cfgOf("A", [1, 2, 3]) },
        { slide: "s2", cfg: cfgOf("P", [4, 5, 6]), picture: true },
      ],
      ["s1", "s2"],
    );
    const [aId, pId] = deck.ids;
    deck.slides[1].created.find((s) => !s.deleted && s.id === pId)!.id = aId;
    await bootPane();
    userSelects(deck, "s1", aId);
    await loadSelected("A");
    typeTitle("unsaved on A");

    userSelects(deck, "s2", aId);
    $("explode").click();
    await idle("Explode to finish");
    // The chart Explode worked on is P, on s2: the pane must show P, with its target.
    expect(titleBox(), "a chart on another slide was taken for the one the pane holds").toBe("P");
    $("insert").click();
    await idle("Update to finish");
    expect(hold.updates[1].target.slideId).toBe("s2");
  });
});

/**
 * An Explode that stops after the picture is gone.
 *
 * Explode is the one write that called `updateChartInSlide` bare. The update
 * deletes the picture and commits that before it draws, so a stall or a Stop
 * after that point carries wreckage: the shapes the committed batches drew. The
 * Update path sweeps them and lets go of the dead target; Same Scale does too.
 * Explode did neither, so the half-drawn shapes stayed on the slide, untagged
 * (nothing could find them again), the note said the chart was "removed", and
 * the button kept offering to Update a picture that no longer existed.
 */
describe("Explode that stops after the picture is gone", () => {
  const big = (title: string) =>
    cfgOf(
      title,
      Array.from({ length: 30 }, (_, i) => (i % 7) + 1),
    );
  const live = (s: FakeSlide) => s.created.filter((x) => !x.deleted);

  // CHANGED (draw first, delete after): Explode now draws the native shapes BESIDE the picture and deletes the picture last, so there is
  // no "after the picture is gone, before the draw" moment and a Stop during the draw finds the picture still there. The Stop is pressed
  // once the first shapes of the new chart are on the slide beside it.
  async function stoppedExplode(when: "after-first-batch") {
    const deck = await deckWith([{ slide: "s1", cfg: big("A"), picture: true }], ["s1", "s2"]);
    const [s1] = deck.slides;
    const picture = s1.created.find((s) => s.id === deck.ids[0])!;
    await bootPane();
    userSelects(deck, "s1", deck.ids[0]);
    await loadSelected("A");

    const ctx = deck.ctx as unknown as { sync: (...a: unknown[]) => Promise<unknown> };
    const origSync = ctx.sync.bind(ctx);
    let pressedWith: number | null = null;
    const baseline = live(s1).length;
    ctx.sync = async (...args: unknown[]) => {
      const r = await origSync(...args);
      if (pressedWith === null && !picture.deleted) {
        const n = live(s1).length;
        if (when === "after-first-batch" && n > baseline) {
          pressedWith = n;
          ($("status-stop") as HTMLButtonElement).click();
        }
      }
      return r;
    };
    $("explode").click();
    await idle("the stopped Explode to settle");
    ctx.sync = origSync;
    expect(pressedWith, "set-up: Stop was never pressed mid-explode").not.toBeNull();
    return { s1, picture, baseline };
  }

  for (const when of ["after-first-batch"] as const) {
    it(`clears what it drew and keeps the picture and its target (${when})`, async () => {
      const { s1, picture, baseline } = await stoppedExplode(when);
      expect(picture.deleted, "the stopped Explode took the picture").toBe(false);
      expect(live(s1).length, "the stopped Explode left its half-drawn shapes on the slide").toBe(baseline);
      // CHANGED from "removed ... Ctrl+Z" and "Insert into slide": nothing was removed, so nothing is said to be, and the pane
      // keeps the picture as its chart.
      expect(noteText()).toMatch(/nothing was changed/i);
      expect(noteText()).not.toMatch(/removed/i);
      expect($("insert").textContent, "the pane let go of the picture it still holds").toBe("Update chart");
    });
  }
});

/* -------------------------------------------------------------------------- */

describe("V2b: the locale control shows the locale in force", () => {
  const localeSelect = (): HTMLSelectElement =>
    document.querySelector<HTMLSelectElement>('select[aria-label="Label locale"]')!;
  const optionTexts = (sel: HTMLSelectElement): string[] => [...sel.options].map((o) => o.textContent ?? "");
  const shown = (sel: HTMLSelectElement): string => sel.selectedOptions[0]?.textContent ?? "";
  const chartWith = (locale?: string): Partial<ChartConfig> => ({
    kind: "clustered",
    data: { categories: ["A", "B"], series: [{ name: "S", values: [1234.5, 2] }] },
    ...(locale === undefined ? {} : { numberFormat: { locale } }),
  });

  async function boot() {
    installHost([makeSlide("s1")]);
    await bootPane();
  }

  it("offers the four locales and selects en-US for a chart that says nothing", async () => {
    await boot();
    importConfig(chartWith());
    expect(optionTexts(localeSelect())).toEqual(["en-US", "de-DE", "fr-FR", "da-DK"]);
    expect(localeSelect().value).toBe("en-US");
    expect(exportConfig().numberFormat).toBeUndefined();
  });

  it("selects de-DE for a loaded de_DE, and exports it as it was written", async () => {
    await boot();
    importConfig(chartWith("de_DE"));
    expect(localeSelect().value, "the select is blank for a locale in force").toBe("de-DE");
    expect(shown(localeSelect())).toBe("de-DE");
    expect(localeSelect().options, "a listed locale needs no extra option").toHaveLength(4);
    expect(exportConfig().numberFormat?.locale, "an untouched control rewrote the locale").toBe("de_DE");
  });

  it.each(["en-GB", "sv-SE"])("adds a temporary option for %s, selected, and exports it unchanged", async (tag) => {
    await boot();
    importConfig(chartWith(tag));
    expect(localeSelect().value, "the select is blank for a locale in force").toBe(tag);
    expect(shown(localeSelect())).toBe(tag);
    expect(optionTexts(localeSelect())).toEqual(["en-US", "de-DE", "fr-FR", "da-DK", tag]);
    expect(exportConfig().numberFormat?.locale).toBe(tag);
  });

  it("spells the temporary option as a BCP-47 tag for a POSIX locale, and still exports what was written", async () => {
    await boot();
    importConfig(chartWith("en_GB"));
    expect(shown(localeSelect())).toBe("en-GB");
    expect(localeSelect().value).toBe("en-GB");
    expect(exportConfig().numberFormat?.locale).toBe("en_GB");
  });

  it("matches a listed locale whatever its case", async () => {
    await boot();
    importConfig(chartWith("da-dk"));
    expect(shown(localeSelect())).toBe("da-DK");
    expect(localeSelect().options).toHaveLength(4);
    expect(exportConfig().numberFormat?.locale).toBe("da-dk");
  });

  it.each(["", "not a locale", "de-DEE"])(
    "shows en-US for %j, which Intl rejects and the engine therefore prints as en-US",
    async (bad) => {
      await boot();
      importConfig(chartWith(bad));
      expect(shown(localeSelect())).toBe("en-US");
      expect(localeSelect().options).toHaveLength(4);
      // Untouched, the control rewrites nothing: a hand-written value is the person's.
      // Exactly what was written, '' included: `?? ""` here made the row pass for a
      // control that wrote en-US back into state too (an export of undefined).
      expect(exportConfig().numberFormat?.locale).toBe(bad);
    },
  );

  it("writes the new locale once the person changes the control, from a temporary option or a listed one", async () => {
    await boot();
    importConfig(chartWith("en-GB"));
    const sel = localeSelect();
    sel.value = "da-DK";
    sel.dispatchEvent(new Event("change", { bubbles: true }));
    expect(exportConfig().numberFormat?.locale).toBe("da-DK");
    // Loading another chart rebuilds the options from what the pane holds: the temporary one is gone.
    importConfig(chartWith("de_DE"));
    const again = localeSelect();
    again.value = "fr-FR";
    again.dispatchEvent(new Event("change", { bubbles: true }));
    expect(exportConfig().numberFormat?.locale).toBe("fr-FR");
    expect(localeSelect().options).toHaveLength(4);
  });
});

/* -------------------------------------------------------------------------- */

describe("V2c: an i18n string nothing reads", () => {
  const STALE = "The chart open in this pane may have been redrawn";

  it("has no catalogue entry for the Same Scale note that lost its only caller", () => {
    expect(Object.keys(EN).filter((k) => k.startsWith(STALE))).toEqual([]);
  });

  it("is read by nothing: no source file names it", () => {
    const files = readdirSync("src/taskpane").map((f) => `src/taskpane/${f}`);
    const readers = files.filter((f) => readFileSync(f, "utf8").includes(STALE));
    expect(readers).toEqual([]);
  });

  it("keeps the Explode strings the closing step now chooses between", () => {
    expect(Object.keys(EN)).toContain("Exploded to native shapes — press Update chart to change them on the slide.");
    expect(Object.keys(EN)).toContain(
      "Exploded to native shapes — the edit you made while it ran has not been applied yet. Press Update chart to apply it.",
    );
  });
});

/**
 * The selection banner honours the LAST selection, also one made while its own
 * read was out.
 *
 * `refreshSelectionBanner` returned at once while a read was in flight and kept
 * nothing, and only a change made while the pane was busy writing was ever caught
 * up on. A click on another chart during a slow banner read was dropped, and the
 * read's answer, about the chart clicked before, decided the banner.
 */
describe("a selection change during the banner's own read", () => {
  it("is read again once that read is done, so the banner offers the chart now selected", async () => {
    const deck = await deckWith(
      [
        { slide: "s1", cfg: cfgOf("A", [1, 2, 3]) },
        { slide: "s2", cfg: cfgOf("B", [4, 5, 6]) },
      ],
      ["s1", "s2"],
    );
    await bootPane();
    userSelects(deck, "s1", deck.ids[0]);
    await loadSelected("A");
    const banner = () => $("selection-banner").style.display;
    await until("the banner to settle on the loaded chart", () => banner() === "none");
    // A again: this read answers A and is held.
    const slow = gate();
    hold.bannerGate = slow.wait;
    userSelects(deck, "s1", deck.ids[0]);
    await until("the banner's read to take its answer", () => hold.bannerHeld);
    // Then B, while that read is still out.
    userSelects(deck, "s2", deck.ids[1]);
    slow.open();
    await sleep(1500);
    expect(banner(), "the banner went by the chart selected before, not the one selected now").toBe("");
  });
});
