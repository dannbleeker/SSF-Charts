// @vitest-environment jsdom
/**
 * The deck's listing lags an add. The wait for it was applied at one add and not at the next, a Stop ended it, and the count of the
 * slides left behind came from how many could be handed out, not from how many were added.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { faults, installHost, makeSlide, trips } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";
import { addSlideForChartOutcome, insertAgendaSlides } from "../src/render/powerpoint";
import { buildAgendaScene } from "../src/core/agenda";

const own = Object.getOwnPropertyDescriptor(trips, "syncs");
afterEach(() => {
  vi.unstubAllGlobals();
  faults.slideListOmits = [];
  faults.slideCountCeiling = null;
  faults.slideCountCeilingBinds = 0;
  if (own) Object.defineProperty(trips, "syncs", own);
});

/** The listing leaves out every slide the deck did not have, until `ms` after the first one lands. */
function listingLags(slides: { id: string }[], ms: number, onAdd: () => void = () => {}): void {
  const had = new Set(slides.map((s) => s.id));
  const push = slides.push.bind(slides);
  slides.push = (...added) => {
    const first = !faults.slideListOmits.length;
    faults.slideListOmits = [...faults.slideListOmits, ...added.map((s) => s.id).filter((id) => !had.has(id))];
    if (first) {
      setTimeout(() => (faults.slideListOmits = []), ms);
      onAdd();
    }
    return push(...added);
  };
}

const chapters = ["One", "Two", "Three"];
const scenes = () => chapters.map((_, highlight) => buildAgendaScene(chapters, { highlight }));

describe("a slide the listing does not hold yet", () => {
  it("is waited for when it was added for a chart", async () => {
    const slides = [makeSlide("s1")];
    installHost(slides, []);
    listingLags(slides, 700);
    const out = await addSlideForChartOutcome();
    expect(slides.length).toBe(2);
    expect(out).toEqual({ slideId: slides[1].id, mayHaveAdded: false });
  });

  it("is waited for and taken back when Stop is pressed during the wait for an agenda's slides", async () => {
    const slides = [makeSlide("s1")];
    const ctx = installHost(slides, []) as unknown as {
      presentation: { setSelectedSlides(ids: string[]): void };
    };
    ctx.presentation.setSelectedSlides(["s1"]);
    await bootPane();
    const R = await import("../src/render/powerpoint");
    ($("agenda-chapters") as HTMLTextAreaElement).value = chapters.join("\n");
    $("agenda-chapters").dispatchEvent(new Event("input"));
    listingLags(slides, 900, () => setTimeout(() => R.requestStop(), 200));
    $("agenda-insert").click();
    const note = () => $("host-note").textContent ?? "";
    for (let i = 0; i < 200 && !/Stopped|Failed/.test(note()); i++) await sleep(20);
    expect(note()).toMatch(/Stopped/);
    expect(note()).not.toMatch(/another editor/);
    expect(slides.length, "the run's slides stayed").toBe(1);
  });
});

it("an agenda whose slides are counted short at any point is drawn, or says how many slides may be left", async () => {
  const silent: string[] = [];
  let short = 0;
  for (let at = 1; at <= 14; at++)
    for (const binds of [1, 2, 9]) {
      const slides = [makeSlide("s1"), makeSlide("s2")];
      installHost(slides, []);
      let n = trips.syncs;
      const base = n;
      Object.defineProperty(trips, "syncs", {
        configurable: true,
        get: () => n,
        set: (v: number) => {
          n = v;
          if (v === base + at) {
            faults.slideCountCeiling = 2;
            faults.slideCountCeilingBinds = binds;
          }
        },
      });
      let said = "";
      await insertAgendaSlides(scenes()).catch((e: Error) => (said = e.message));
      Object.defineProperty(trips, "syncs", own!);
      faults.slideCountCeiling = null;
      faults.slideCountCeilingBinds = 0;
      const blank = slides.slice(2).filter((s) => !s.created.length).length;
      if (!blank) continue;
      short++;
      const owned = Math.max(0, ...(said.match(/\d+(?= (?:agenda )?slides? )/g) ?? []).map(Number));
      if (owned < blank) silent.push(`sync ${at} x${binds}: ${blank} blank, "${said}"`);
    }
  expect(short, "no run left a slide").toBeGreaterThan(0);
  expect(silent).toEqual([]);
});
