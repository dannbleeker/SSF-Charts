// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { sampleConfig } from "../src/core/samples";
import { addSlideForChartOutcome } from "../src/render/powerpoint";
import { batchClauses } from "../src/taskpane/batch-insert";
import { faults, failSyncsOn, installHost, makeSlide, trips, type FakeSlide } from "./helpers/office-host";
import { bootPane } from "./helpers/pane-boot";

/**
 * A SLIDE ADDED, THEN NOT FOUND, WAS SAID AS "POWERPOINT WOULD NOT ADD A SLIDE".
 *
 * When the add landed and both listings after it failed, `addSlideForChart` answered null, and the batch and the single insert said no slide
 * could be added over a deck that has a new blank slide. `addSlideForChartOutcome` tells "nothing was added" from "a slide may have been
 * added and could not be found", and the notes say the second as it is. Nothing is taken back: the slide is not known to be ours.
 */
const deckOf = (n: number): FakeSlide[] => Array.from({ length: n }, (_, i) => makeSlide(`s${i + 1}`));

afterEach(() => {
  failSyncsOn.clear();
  faults.syncCostMs = undefined as never;
  faults.addsAtFront = false;
  faults.renumbersOnAdd = false;
  vi.restoreAllMocks();
});

/** The syncs one call of the function makes on a deck of two, for pointing a fault at its last ones. */
async function syncsInACall(): Promise<number> {
  installHost(deckOf(2));
  const start = trips.syncs;
  await addSlideForChartOutcome();
  return trips.syncs - start;
}

describe("addSlideForChartOutcome", () => {
  it("a deck that lists neither time after the add may hold a slide nobody named", async () => {
    const n = await syncsInACall();
    const deck = deckOf(2);
    installHost(deck);
    // The listing after the add, and its one retry.
    failSyncsOn.add(trips.syncs + n);
    failSyncsOn.add(trips.syncs + n + 1);
    const out = await addSlideForChartOutcome();
    expect(deck.length, "precondition: the add landed").toBe(3);
    expect(out).toEqual({ slideId: null, mayHaveAdded: true });
  });

  it("a deck that would not list before the add had nothing added", async () => {
    const deck = deckOf(2);
    installHost(deck);
    failSyncsOn.add(trips.syncs + 1);
    failSyncsOn.add(trips.syncs + 2);
    const out = await addSlideForChartOutcome();
    expect(deck.length).toBe(2);
    expect(out).toEqual({ slideId: null, mayHaveAdded: false });
  });

  it("a newest slide that cannot be proved new is a slide that may have been added, and none is taken back", async () => {
    const deck = deckOf(3);
    installHost(deck);
    faults.addsAtFront = true;
    faults.renumbersOnAdd = true;
    const out = await addSlideForChartOutcome();
    expect(out).toEqual({ slideId: null, mayHaveAdded: true });
    expect(deck.length, "a slide was removed that is not known to be ours").toBe(4);
  });

  it("a count that fails after the add landed leaves a slide that may be in the deck", async () => {
    // The first sync that sees the grown deck is the count after the add: found on a deck of its own, then refused on this one.
    let countSync = 0;
    const probe = deckOf(2);
    installHost(probe);
    faults.syncCostMs = ({ syncsTotal }: { syncsTotal: number }) => {
      if (probe.length === 3 && !countSync) countSync = syncsTotal;
      return 0;
    };
    await addSlideForChartOutcome();
    faults.syncCostMs = undefined as never;
    expect(countSync, "the probe did not find the count after the add").toBeGreaterThan(0);
    const deck = deckOf(2);
    installHost(deck);
    failSyncsOn.add(countSync);
    const out = await addSlideForChartOutcome();
    expect(deck.length, "precondition: the add landed").toBe(3);
    expect(out).toEqual({ slideId: null, mayHaveAdded: true });
  });

  it("an add the host refused leaves no slide to say", async () => {
    // The sync that carries the add itself is the one before the first that sees the grown deck.
    let addSync = 0;
    const probe = deckOf(2);
    installHost(probe);
    faults.syncCostMs = ({ syncsTotal }: { syncsTotal: number }) => {
      if (probe.length === 3 && !addSync) addSync = syncsTotal - 1;
      return 0;
    };
    await addSlideForChartOutcome();
    faults.syncCostMs = undefined as never;
    const fresh = deckOf(2);
    installHost(fresh);
    failSyncsOn.add(addSync);
    const out = await addSlideForChartOutcome();
    expect(fresh.length, "precondition: the add did not land").toBe(2);
    expect(out).toEqual({ slideId: null, mayHaveAdded: false });
  });

  it("a slide that is named says nothing of a slide left", async () => {
    installHost(deckOf(2));
    const out = await addSlideForChartOutcome();
    expect(out.slideId).toBeTruthy();
    expect(out.mayHaveAdded).toBe(false);
  });
});

describe("the batch note", () => {
  const base = {
    landed: 2,
    uneditable: 0,
    crowded: 0,
    skipped: [],
    stranded: 0,
    rescued: 0,
    degraded: 0,
    stopped: false,
  };

  it("says an empty slide may have been left, apart from the charts PowerPoint would not add a slide for", () => {
    const one = batchClauses({ ...base, unfoundSlide: 1 }, 2).setback;
    expect(one).toMatch(
      /1 chart went on the current slide because the slide PowerPoint may have added for it could not be found/,
    );
    expect(one).toMatch(/an empty slide may have been left in the deck/);
    expect(one).not.toMatch(/would not add a slide/);
    const two = batchClauses({ ...base, unfoundSlide: 2, crowded: 1 }, 3).setback;
    expect(two).toMatch(/2 charts went on the current slide because the slides PowerPoint may have added/);
    expect(two).toMatch(/1 chart went on the current slide because PowerPoint would not add a slide for it/);
  });

  it("does not headline 'one per slide' when a chart went on the current slide because its added slide was not found", () => {
    const said = batchClauses({ ...base, landed: 3, unfoundSlide: 1 }, 3);
    expect(said.base).toBe("Inserted 3 of 3 charts.");
    expect(said.base).not.toMatch(/one per slide/);
    expect(batchClauses({ ...base, landed: 2 }, 2).base).toBe("Inserted 2 charts, one per slide.");
  });
});

describe("insertChartBatch", () => {
  it("counts a chart whose added slide could not be found apart from one no slide could be added for", async () => {
    vi.resetModules();
    vi.doMock("../src/render/powerpoint", async (importOriginal) => {
      const real = await importOriginal<typeof import("../src/render/powerpoint")>();
      return { ...real, addSlideForChartOutcome: async () => ({ slideId: null, mayHaveAdded: true }) };
    });
    const { insertChartBatch: batch } = await import("../src/taskpane/batch-insert");
    installHost([makeSlide("s1")]);
    await bootPane();
    const out = await batch([sampleConfig("clustered") as never]);
    vi.doUnmock("../src/render/powerpoint");
    expect(out.landed).toBe(1);
    expect(out.unfoundSlide).toBe(1);
    expect(out.crowded).toBe(0);
  }, 30000);
});
