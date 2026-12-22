// @vitest-environment jsdom
/**
 * A slide a co-author appends while the agenda slides are being added is never drawn on or deleted.
 *
 * The add hands out slides by POSITION (the deck's count before the add, plus the index), so a slide
 * appended between that count and the add is what the position names. It was drawn on, recorded as
 * the run's own, and deleted by the rollback when a later sync was refused. Now only an add whose new
 * ids are exactly as many as landed is attributed; otherwise nothing is drawn, nothing is taken back,
 * and the error says the slides could not be told apart.
 */
import { afterEach, describe, expect, it } from "vitest";
import { failSyncsOn, installHost, makeSlide, trips } from "./helpers/office-host";
import { insertAgendaSlides } from "../src/render/powerpoint";
import { buildAgendaScene } from "../src/core/agenda";

afterEach(() => {
  failSyncsOn.clear();
  delete (failSyncsOn as { has?: unknown }).has;
});

describe("agenda add attribution", () => {
  it("a co-author's appended slide survives every refusal point of the run", async () => {
    const lost: string[] = [];
    let cases = 0;
    for (let inject = 1; inject <= 16; inject++) {
      for (let fail = inject + 1; fail <= 30; fail++) {
        const slides = [makeSlide("s1"), makeSlide("s2")];
        installHost(slides, []);
        const chapters = ["One", "Two", "Three"];
        const scenes = chapters.map((_, i) => buildAgendaScene(chapters, { highlight: i }));
        const base = trips.syncs;
        let injected = false;
        (failSyncsOn as { has: (n: number) => boolean }).has = (n: number) => {
          if (n === base + inject && !injected) {
            injected = true;
            slides.push(makeSlide("userSlide"));
          }
          return n === base + fail;
        };
        let threw = false;
        try {
          await insertAgendaSlides(scenes);
        } catch {
          threw = true;
        }
        if (threw && injected) {
          cases++;
          if (!slides.some((s) => s.id === "userSlide")) lost.push(`inject@${inject} fail@${fail}`);
        }
      }
    }
    expect(cases, "no refused run had a slide injected").toBeGreaterThan(0);
    expect(lost, `${lost.length} of ${cases} refused runs deleted the co-author's slide: ${lost.slice(0, 6)}`).toEqual(
      [],
    );
  }, 240000);

  it("an unattributable add is not drawn on and the error says the slides were left", async () => {
    const slides = [makeSlide("s1")];
    installHost(slides, []);
    const chapters = ["One", "Two"];
    const scenes = chapters.map((_, i) => buildAgendaScene(chapters, { highlight: i }));
    const base = trips.syncs;
    let injected = false;
    // The sync after the add's own: the user's slide lands between the add and the listing that follows it.
    (failSyncsOn as { has: (n: number) => boolean }).has = (n: number) => {
      if (n >= base + 6 && !injected && slides.length === 3) {
        injected = true;
        slides.push(makeSlide("userSlide"));
      }
      return false;
    };
    let message = "";
    try {
      await insertAgendaSlides(scenes);
    } catch (e) {
      message = (e as Error).message;
    }
    expect(injected, "the user's slide was never injected").toBe(true);
    expect(message).toMatch(/could not be told apart/);
    expect(slides.map((s) => s.id)).toContain("userSlide");
    expect(slides.length, "none of the run's slides was deleted").toBe(4);
    for (const s of slides.slice(1)) expect(s.created.length, `${s.id} was drawn on`).toBe(0);
  });
});
