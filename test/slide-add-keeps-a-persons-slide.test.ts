// @vitest-environment jsdom
/**
 * A slide a person or a co-author adds while a slide is being added for a chart or an agenda is theirs, whatever the deck's layout.
 *
 * On a deck whose master has no Blank layout the add inherits the last slide's placeholders and `addSlides` cleared them from the
 * slides at the positions (count + i). A populated slide that landed in the second between the count and the add is what a position
 * names: its typed title and body were deleted, and the chart's slide claim then took the LAST new slide, which was theirs when they
 * appended just after ours. Now a placeholder that holds text is never deleted, nothing is cleared when the deck grew by other than
 * the slides added, and the claim is the first blank new slide.
 */
import { afterEach, describe, expect, it } from "vitest";
import {
  failSyncsOn,
  faults,
  installHost,
  makePlaceholder,
  makeSlide,
  trips,
  type FakeSlide,
} from "./helpers/office-host";
import { addSlideForChartOutcome, insertAgendaSlides } from "../src/render/powerpoint";
import { buildAgendaScene } from "../src/core/agenda";

afterEach(() => {
  failSyncsOn.clear();
  delete (failSyncsOn as { has?: unknown }).has;
  faults.deckMasterHasNoBlank = false;
  faults.inheritedPlaceholders = false;
});

const box = { left: 0, top: 0, width: 100, height: 50 };
const theirs = () => {
  const s = makeSlide("theirs");
  s.created.push(makePlaceholder("Title", box, "Their title"), makePlaceholder("Body", box, "Their body"));
  return s;
};
const liveTexts = (s: FakeSlide) =>
  s.created.filter((sh) => !(sh as { deleted?: boolean }).deleted).map((sh) => String((sh as { text?: string }).text));

/** Run `go` on a fresh deck with the person's populated slide appearing at sync number `at` of the run. */
async function withInjection(
  at: number,
  go: () => Promise<unknown>,
): Promise<{ slides: FakeSlide[]; injected: boolean }> {
  const slides = [makeSlide("s1")];
  installHost(slides, []);
  faults.deckMasterHasNoBlank = true;
  faults.inheritedPlaceholders = true;
  const base = trips.syncs;
  let injected = false;
  (failSyncsOn as { has: (n: number) => boolean }).has = (n: number) => {
    if (n >= base + at && !injected) {
      injected = true;
      slides.push(theirs());
    }
    return false;
  };
  try {
    await go();
  } catch {
    /* the outcome under test is the deck */
  }
  return { slides, injected };
}

describe("a populated slide of the person's survives an add on a deck with no Blank layout", () => {
  it("a chart's own slide: at every sync of the add", async () => {
    const hurt: string[] = [];
    let cases = 0;
    for (let at = 1; at <= 16; at++) {
      const { slides, injected } = await withInjection(at, () => addSlideForChartOutcome());
      if (!injected) continue;
      cases++;
      const mine = slides.find((s) => s.id === "theirs");
      if (!mine) hurt.push(`sync ${at}: the slide was deleted`);
      else if (liveTexts(mine).join("|") !== "Their title|Their body") hurt.push(`sync ${at}: ${liveTexts(mine)}`);
    }
    expect(cases).toBeGreaterThan(4);
    expect(hurt).toEqual([]);
  });

  it("an agenda: at every sync of the add", async () => {
    const hurt: string[] = [];
    let cases = 0;
    const chapters = ["One", "Two"];
    const scenes = chapters.map((_, i) => buildAgendaScene(chapters, { highlight: i }));
    for (let at = 1; at <= 16; at++) {
      const { slides, injected } = await withInjection(at, () => insertAgendaSlides(scenes));
      if (!injected) continue;
      cases++;
      const mine = slides.find((s) => s.id === "theirs");
      if (!mine) hurt.push(`sync ${at}: the slide was deleted`);
      else if (liveTexts(mine).join("|") !== "Their title|Their body") hurt.push(`sync ${at}: ${liveTexts(mine)}`);
    }
    expect(cases).toBeGreaterThan(4);
    expect(hurt).toEqual([]);
  });

  it("the chart's slide is not theirs when they append just after ours, and theirs is not deleted", async () => {
    const slides = [makeSlide("s1")];
    installHost(slides, []);
    faults.deckMasterHasNoBlank = true;
    faults.inheritedPlaceholders = true;
    const chosen: (string | null)[] = [];
    for (let at = 5; at <= 12; at++) {
      const deck = [makeSlide("s1")];
      installHost(deck, []);
      faults.deckMasterHasNoBlank = true;
      faults.inheritedPlaceholders = true;
      const base = trips.syncs;
      let injected = false;
      (failSyncsOn as { has: (n: number) => boolean }).has = (n: number) => {
        if (n >= base + at && !injected && deck.length === 2) {
          injected = true;
          deck.push(theirs());
        }
        return false;
      };
      const out = await addSlideForChartOutcome();
      if (!injected) continue;
      expect(
        deck.some((s) => s.id === "theirs"),
        `sync ${at}: their slide was deleted`,
      ).toBe(true);
      chosen.push(out.slideId);
      const ids = deck.map((s) => s.id);
      expect(out.slideId, `sync ${at}`).not.toBe(ids[ids.indexOf("theirs")]);
    }
    expect(chosen.length, "their slide was never appended after ours").toBeGreaterThan(0);
  });
});
