// @vitest-environment jsdom
/**
 * "Insert agenda slides" on a deck of TWO slide masters failed with the host's raw words: "InvalidParam passed to Add(options): layoutId
 * must belong to the slide master used for the new slide". Real PowerPoint for the web, 2026-12-23: the deck's last slide sat on a master
 * with one layout, "DEFAULT", and no Blank; the first master had a Blank, and the add-in took it and sent it with its own master. Measured
 * on that deck: a layout of a master other than the last slide's is refused with its own master named, without it, and with the last
 * slide's master named; a master alone, the last slide's own layout (with or without its master) and an add with nothing are taken.
 *
 * A Blank layout now comes only from the deck's own master (the last slide's); with none, the add is made with nothing and the slide
 * inherits, and the empty placeholders that brings are cleared. A host that refuses the options altogether gets one more try with nothing,
 * counted against what the refused batch left, so nothing is added twice.
 */
import { afterEach, describe, expect, it } from "vitest";
import {
  addedWithLayout,
  addedWithMaster,
  faults,
  installHost,
  makeSlide,
  SLIDE_OPTIONS_REFUSED,
  type FakeSlide,
} from "./helpers/office-host";
import { addSlideForChart, insertAgendaSlides } from "../src/render/powerpoint";
import { countSlideShapesOnce } from "../src/render/deck-slides";
import { buildAgendaScene } from "../src/core/agenda";

afterEach(() => {
  faults.twoMasterDeck = false;
  faults.deckMasterHasNoBlank = false;
  faults.refusesSlideOptions = false;
  faults.inheritedPlaceholders = false;
  faults.refusedBatchLands = 0;
});

const CHAPTERS = ["Intro", "Plan", "Close"];
const scenes = () => CHAPTERS.map((_, i) => buildAgendaScene(CHAPTERS, { highlight: i }));

/** The outcome of an agenda insert as text: "ok", or what it threw. */
async function agenda(): Promise<string> {
  try {
    await insertAgendaSlides(scenes());
    return "ok";
  } catch (err) {
    return (err as Error).message;
  }
}

/** A deck of one slide; the host is installed FIRST because installHost resets every fault. */
function deck(arm: () => void): FakeSlide[] {
  const slides = [makeSlide("s1")];
  installHost(slides);
  arm();
  return slides;
}

const live = (s: FakeSlide) => s.created.filter((sh) => !(sh as { deleted?: boolean }).deleted);
const shapeTypes = (s: FakeSlide) => live(s).map((sh) => String((sh as { type?: string }).type));

describe("the fake host refuses a layout of another master as the real one does", () => {
  it("refuses the first master's Blank with its own master named, alone, and with the deck's master named", async () => {
    for (const options of [
      { layoutId: "layout-blank", slideMasterId: "master-1" },
      { layoutId: "layout-blank" },
      { layoutId: "layout-blank", slideMasterId: "master-2" },
    ]) {
      deck(() => (faults.twoMasterDeck = true));
      const run = PowerPoint.run(async (c) => {
        c.presentation.slides.add(options);
        await c.sync();
      });
      await expect(run, JSON.stringify(options)).rejects.toThrow(/layoutId must belong to the slide master/);
    }
  });

  it("takes a master alone, the deck's own layout with or without its master, and nothing", async () => {
    for (const options of [
      { slideMasterId: "master-1" },
      { layoutId: "m2-layout-blank", slideMasterId: "master-2" },
      { layoutId: "m2-layout-blank" },
      undefined,
    ]) {
      const slides = deck(() => (faults.twoMasterDeck = true));
      await PowerPoint.run(async (c) => {
        c.presentation.slides.add(options);
        await c.sync();
      });
      expect(slides.length, JSON.stringify(options)).toBe(2);
    }
  });
});

describe("controls: a deck whose own master has a Blank layout", () => {
  it("one master with a Blank: that layout and that master", async () => {
    deck(() => {});
    expect(await agenda()).toBe("ok");
    expect(addedWithLayout).toEqual(["layout-blank", "layout-blank", "layout-blank"]);
    expect(addedWithMaster).toEqual(["master-1", "master-1", "master-1"]);
  });

  it("two masters, the last slide's has the Blank: the deck's own master, not the first", async () => {
    deck(() => (faults.twoMasterDeck = true));
    expect(await agenda()).toBe("ok");
    expect(addedWithLayout).toEqual(["m2-layout-blank", "m2-layout-blank", "m2-layout-blank"]);
    expect(addedWithMaster).toEqual(["master-2", "master-2", "master-2"]);
  });
});

describe("two masters, and the last slide's has no Blank layout", () => {
  it("adds the agenda with nothing, on the deck's master, and says nothing of the host", async () => {
    const slides = deck(() => {
      faults.twoMasterDeck = true;
      faults.deckMasterHasNoBlank = true;
    });
    expect(await agenda()).toBe("ok");
    expect(addedWithLayout, "a layout of another master was sent").toEqual([undefined, undefined, undefined]);
    expect(addedWithMaster).toEqual([undefined, undefined, undefined]);
    expect(slides.length).toBe(4);
  });

  it("puts a chart's own slide there too, and leaves it blank", async () => {
    const slides = deck(() => {
      faults.twoMasterDeck = true;
      faults.deckMasterHasNoBlank = true;
      faults.inheritedPlaceholders = true;
    });
    const id = await addSlideForChart();
    expect(id, "no slide was added for the chart").toBeTruthy();
    expect(slides.length).toBe(2);
    expect((await countSlideShapesOnce([id as string])).get(id as string), "placeholders stayed on the slide").toBe(0);
  });

  it("clears the empty title and body an inherited layout brings, under every agenda slide", async () => {
    const slides = deck(() => {
      faults.twoMasterDeck = true;
      faults.deckMasterHasNoBlank = true;
      faults.inheritedPlaceholders = true;
    });
    expect(await agenda()).toBe("ok");
    const added = slides.slice(1);
    expect(added.length).toBe(3);
    for (const s of added) {
      expect(shapeTypes(s), "an empty placeholder is still on an agenda slide").not.toContain("Placeholder");
      expect(live(s).length, "the agenda was not drawn").toBeGreaterThan(0);
    }
  });

  it("a one-master deck without a Blank adds with nothing too", async () => {
    deck(() => (faults.deckMasterHasNoBlank = true));
    expect(await agenda()).toBe("ok");
    expect(addedWithLayout).toEqual([undefined, undefined, undefined]);
  });
});

describe("a host that refuses the slide options altogether", () => {
  it("tries once more with nothing, and the agenda lands", async () => {
    const slides = deck(() => (faults.refusesSlideOptions = true));
    expect(await agenda()).toBe("ok");
    expect(addedWithLayout.slice(0, 1), "the first add did not carry the layout").toEqual(["layout-blank"]);
    expect(addedWithLayout.slice(-3)).toEqual([undefined, undefined, undefined]);
    expect(slides.length).toBe(4);
  });

  it("adds only what the refused batch had not, never twice", async () => {
    const slides = deck(() => {
      faults.refusesSlideOptions = true;
      faults.refusedBatchLands = 1;
    });
    expect(await agenda()).toBe("ok");
    expect(slides.length, "a slide was added twice").toBe(4);
  });

  it("says in words what happened when the add with nothing is refused too", async () => {
    const slides = deck(() => {});
    const real = (globalThis as unknown as { PowerPoint: { run: typeof PowerPoint.run } }).PowerPoint;
    const original = real.run;
    real.run = ((fn: (c: PowerPoint.RequestContext) => Promise<unknown>) =>
      original((c) => {
        const slidesOf = c.presentation.slides;
        slidesOf.add = () => {
          throw new Error(SLIDE_OPTIONS_REFUSED);
        };
        return fn(c);
      })) as typeof PowerPoint.run;
    let message: string;
    try {
      message = await agenda();
    } finally {
      real.run = original;
    }
    expect(message).toMatch(/^PowerPoint refused to add a slide to this deck/);
    expect(message).not.toMatch(/InvalidParam|Add\(options\)|5010|layoutId/);
    expect(slides.length, "the failed insert left slides in the deck").toBe(1);
  });
});
